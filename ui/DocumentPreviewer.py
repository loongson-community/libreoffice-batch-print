# This Source Code Form is subject to the terms of the Mozilla Public
# License, v. 2.0. If a copy of the MPL was not distributed with this
# file, You can obtain one at https://mozilla.org/MPL/2.0/.

# DocumentPreviewer.py
import os
import time
import copy
from dataclasses import fields
from pathlib import Path
from typing import Optional, List, Dict, Tuple

import fitz  # PyMuPDF
from PySide6.QtCore import Signal, QThread, Qt, QTimer
from PySide6.QtGui import QPixmap, QImage
from PySide6.QtWidgets import (
    QLabel, QWidget, QVBoxLayout, QHBoxLayout, QPushButton,
    QProgressBar, QFrame
)
from services.uno_connect_service import lo_service
from config.settings import SUPPORTED_EXTENSIONS
from utils.paper_utils import PaperSizeHelper

from ui.preview_layout import (
    PreviewLayoutBase,
    get_standard_preview_size,
)
from utils.cache_utils import LRUCache
from utils.utils import _safe_unlink
from services.excel_layout_engine import ExcelLayoutEngine
from services.excel_paged_preview import ExcelPagedPreview
from services.ppt_layout_engine import PPTLayoutEngine
from services.stats_service import StatsService
from models.file_model import (
    PaperOrientations, LayoutMode, LayoutDirection,PrintParams
)

from log.logger import get_logger
logger = get_logger("DocumentPreviewer")
from utils.i18n import _

# ====== 常量 ======
RENDER_DPI = 150
PREVIEW_CACHE_CAPACITY = 8
#: 单个渲染批次最多合并的页数。
RENDER_BATCH_SIZE = 4


# ====== 预览视口 ======
class PaperViewport(QFrame):
    def __init__(self, parent=None):
        super().__init__(parent)
        self._ = _
        self._pixmap: Optional[QPixmap] = None
        self._paper_size = PaperSizeHelper.get_display_name("A4")
        self._orientation = PaperOrientations.PORTRAIT
        self._update_size()
        self.setStyleSheet("background-color: white;")

    def set_paper(self, paper_size: str, orientation: str):
        self._paper_size = paper_size
        self._orientation = orientation
        self._update_size()
        self.update()

    def set_page_pixmap(self, pixmap: Optional[QPixmap]):
        self._pixmap = pixmap
        self.update()

    def _update_size(self):
        # 统一走 preview_layout 的换算（含 MAX 上限），与排版基类完全一致
        qsize = get_standard_preview_size(
            self._paper_size,
            self._orientation == PaperOrientations.LANDSCAPE,
        )
        self.setFixedSize(qsize)

    def has_pixmap(self) -> bool:
        """当前是否已有像素。"""
        return self._pixmap is not None

    def paintEvent(self, event):
        super().paintEvent(event)
        if not self._pixmap:
            return

        from PySide6.QtGui import QPainter
        painter = QPainter(self)
        painter.setRenderHint(QPainter.SmoothPixmapTransform)
        painter.setRenderHint(QPainter.Antialiasing)
        x = (self.width() - self._pixmap.width()) // 2
        y = (self.height() - self._pixmap.height()) // 2
        painter.drawPixmap(x, y, self._pixmap.width(), self._pixmap.height(), self._pixmap)
        painter.end()


# ====== 预览文档（PDF 数据源） ======
class PreviewDocument(PreviewLayoutBase):
    """
    已准备好、可按索引渲染任意"输出页"的 PDF 文档。

    排版逻辑（单页 / N-up / 小册子 / 自动旋转 / 边框绘制）全部继承自
    :class:`~ui.preview_layout.PreviewLayoutBase`，本类只负责：
      - 打开 PDF（fitz.Document）
      - 实现 `_load_page_image()` / `_page_size_mm()`
      - 提供 `update_page_range()` 增量更新预览范围
      - 生命周期清理（关闭 doc、删除临时文件）

    两层 page_range 语义（不要混淆）：
      1. params.document_options.PageRange  → storeToURL 侧（打印范围），决定 PDF 实际页数
      2. params.page_range                   → 本类的 _source_index（预览范围），决定看哪几页
    本类只消费第 2 层。第 1 层的变化必须重建整个 PreviewDocument。
    """

    def __init__(self, pdf_path: str, params: PrintParams,
                 temp_files_to_cleanup: Optional[List[str]] = None):
        super().__init__(params)

        self.pdf_path = pdf_path
        self._temp_files = list(temp_files_to_cleanup or [])
        self._doc = fitz.open(pdf_path)
        self._mat = fitz.Matrix(RENDER_DPI / 72.0, RENDER_DPI / 72.0)
        self._source_index = StatsService.get_page_indices(
            self.params.page_range, self._doc.page_count
        )
        # 基类完成几何布局（single / n-up / booklet、自动旋转判定）
        self._setup_layout(len(self._source_index))

    # ---------- 数据源接口 ----------
    def _load_page_image(self, filtered_index: int) -> Tuple[QImage, float, float]:
        if filtered_index < 0 or filtered_index >= len(self._source_index):
            raise IndexError(
                f"filtered_index {filtered_index} out of range "
                f"[0, {len(self._source_index)})"
            )
        real_src = self._source_index[filtered_index]
        page = self._doc.load_page(real_src)
        rect = page.rect
        w_mm = rect.width * 25.4 / 72
        h_mm = rect.height * 25.4 / 72
        pix = page.get_pixmap(matrix=self._mat, alpha=False)
        img = QImage(pix.samples, pix.width, pix.height,
                     pix.stride, QImage.Format_RGB888).copy()
        return img, w_mm, h_mm

    def _page_size_mm(self, index: int) -> Tuple[float, float]:
        """只取物理尺寸，避免为自动旋转判定渲染整页。"""
        real_src = self._source_index[index]
        rect = self._doc.load_page(real_src).rect
        return rect.width * 25.4 / 72, rect.height * 25.4 / 72

    # ---------- 增量更新预览页范围 ----------
    def update_page_range(self, page_range):
        """只更新预览范围（第 2 层 page_range），不重新打开/导出 PDF。

        在已加载的 fitz.Document 上重算 _source_index，毫秒级完成。
        """
        t0 = time.perf_counter()
        total = self._doc.page_count
        idx = StatsService.get_page_indices(page_range, total)
        # 防御：极端实现可能返回越界索引
        idx = [i for i in idx if 0 <= i < total]
        self.params.page_range = page_range
        self._source_index = idx
        self._setup_layout(len(idx))
        logger.debug(
            f"[PreviewDocument.update_page_range] "
            f"range={page_range!r}, source_pages={len(idx)}, "
            f"output_pages={self.output_count}, cost={time.perf_counter()-t0:.3f}s"
        )

    # ---------- 生命周期 ----------
    def close(self):
        super().close()
        if self._doc is not None:
            self._doc.close()
            self._doc = None
        for f in self._temp_files:
            _safe_unlink(f)
        self._temp_files = []

    def __del__(self):
        try:
            self.close()
        except Exception:
            pass


# ====== 预览文档（Excel 按需导出数据源） ======
class ExcelPagedPreviewDocument(PreviewLayoutBase):
    """基于「按需导出」的 Excel 预览文档（大文件快路径）。

    与 PreviewDocument 的区别：数据源不是一份事先导好的整本 PDF，
    而是按需向 Calc 申请**当前需要的页**。

    排版逻辑（单页 / N-up / 小册子 / 自动旋转 / 边框绘制 /
    source_pages_for_output）全部继承自 :class:`PreviewLayoutBase`，
    本类只负责：
      - 持有引擎
      - 实现 `_load_page_image()` / `_page_size_mm()`
      - 页缓存与批量预取（`prefetch` / `has_rendered_page`）
      - 快路径收尾（缩放只作用于首个 Sheet，其余 Sheet 保持正常排版）
      - 引擎移交（`detach_engine`）与清理
    """

    def __init__(self, engine, params: PrintParams):
        super().__init__(params)

        self._engine = engine
        self._page_cache: Dict[int, Tuple[QImage, float, float]] = {}
        self._total_input = engine.total_pages
        self._setup_layout(self._total_input)

    # ---------- 数据源接口 ----------
    def _load_page_image(self, filtered_index: int) -> Tuple[QImage, float, float]:
        if filtered_index < 0 or filtered_index >= self._total_input:
            raise IndexError(
                f"filtered_index {filtered_index} out of range "
                f"[0, {self._total_input})"
            )
        cached = self._page_cache.get(filtered_index)
        if cached is not None:
            return cached

        result = self._engine.render_page(filtered_index)
        if result is None:
            raise RuntimeError(f"Excel 分页预览渲染第 {filtered_index} 页失败")
        self._page_cache[filtered_index] = result
        return result

    def _page_size_mm(self, index: int) -> Tuple[float, float]:
        """直接返回页面样式尺寸，无需渲染任何一页。"""
        return self._engine.page_size_mm

    # ---------- 批量预取 / 快路径辅助 ----------
    def prefetch(self, indices: List[int]):
        """预取若干输入页（后台调用，避免翻页时等待）。

        连续页会被合并成一次导出，比逐页导出少很多次 UNO 往返。
        """
        todo = [i for i in indices
                if i not in self._page_cache and 0 <= i < self._total_input]
        if not todo:
            return
        try:
            results = self._engine.render_pages(todo)
            for idx, item in results.items():
                self._page_cache[idx] = item
        except Exception:
            pass

    def warmup(self):
        """预热 PDF 导出器（消除首次导出的 4~5s 冷启动）。

        若后台正在预热各缩放模式，先短暂等待目标模式首屏缓存就绪——
        FIT_ROWS/FIT_SHEET 的冷导出约 1s，等缓存能把切换压到 0.2s 内。
        """
        try:
            eng = self._engine
            if hasattr(eng, "is_prewarming") and eng.is_prewarming():
                eng.wait_for_first_page(timeout=1.5)
            eng.warmup_export()
        except Exception:
            pass

    def start_prewarm(self):
        """首屏显示后启动后台预热各缩放模式（幂等）。"""
        try:
            eng = self._engine
            if hasattr(eng, "start_prewarm_async"):
                eng.start_prewarm_async()
        except Exception:
            pass

    def is_page_in_scaled_sheet(self, output_index: int) -> bool:
        """输出页是否落在「被缩放的 Sheet」范围内。"""
        try:
            return self._engine.is_page_in_scaled_sheet(output_index)
        except Exception:
            return True

    @property
    def scaling_type(self):
        try:
            return self._engine.options.scaling_type
        except Exception:
            return None

    def has_rendered_page(self, index: int) -> bool:
        """该页是否已经渲染过（避免重复导出同一页）。"""
        return index in self._page_cache

    # ---------- 生命周期 ----------
    def detach_engine(self):
        """把底层引擎移交给调用方（用于参数变化时的原地重配）。"""
        engine, self._engine = self._engine, None
        self._page_cache.clear()
        return engine

    def close(self):
        super().close()
        self._page_cache.clear()
        if self._engine is not None:
            try:
                self._engine.close()
            except Exception:
                pass
        self._engine = None

    def __del__(self):
        try:
            self.close()
        except Exception:
            pass


# ====== 准备 Worker ======
class PreviewPrepareWorker(QThread):
    progress = Signal(int, str)
    prepared = Signal(object)  # PreviewDocument | ExcelPagedPreviewDocument
    error = Signal(str)

    def __init__(self, file_path: str, preview_params: PrintParams,
                 recyclable_engine=None):
        super().__init__()
        self.file_path = file_path
        # 深拷贝快照：避免 UI 线程后续改参数影响后台准备线程
        self.params = copy.deepcopy(preview_params)
        self._stop_requested = False
        self._recyclable = recyclable_engine

    def run(self):
        temp_files: List[str] = []
        try:
            if self._stop_requested:
                return
            logger.debug(f"开始准备预览: {os.path.basename(self.file_path)}")
            self.progress.emit(10, "准备中...")
            ext = Path(self.file_path).suffix.lower()

            if ext == ".pdf":
                source_pdf = self.file_path
            elif ext in SUPPORTED_EXTENSIONS.get("PPT", []):
                engine = PPTLayoutEngine(lo_service)
                source_pdf = engine.generate_layout_pdf(self.file_path, self.params)
                if source_pdf and source_pdf != self.file_path:
                    temp_files.append(source_pdf)
            elif ext in SUPPORTED_EXTENSIONS.get("Excel", []):
                t1 = time.perf_counter()
                excel_doc = self._try_paged_excel(self.params)
                if excel_doc is not None:
                    if not excel_doc.has_rendered_page(0):
                        self.progress.emit(60, "预热中...")
                        excel_doc.warmup()
                    self.progress.emit(90, "完成")
                    self.prepared.emit(excel_doc)
                    logger.info(
                        f"Excel 预览使用按需分页路径，"
                        f"耗时 {time.perf_counter() - t1:.3f}s"
                    )
                    return

                # 分页引擎不可用：回退到「整本导出 PDF」路径
                logger.warning("Excel 分页预览不可用，回退 PDF 路径")
                self.progress.emit(40, "转换为 PDF...")
                if self._stop_requested:
                    return
                source_pdf = lo_service.get_or_create_pdf(self.file_path)
            else:
                self.progress.emit(40, "转换为 PDF...")
                if self._stop_requested:
                    return
                source_pdf = lo_service.get_or_create_pdf(self.file_path)

            if self._stop_requested:
                return
            if not source_pdf or not os.path.exists(source_pdf):
                self.error.emit("无法生成预览 PDF")
                return

            self.progress.emit(60, "准备布局...")
            preview_doc = PreviewDocument(source_pdf, self.params, temp_files)
            if self._stop_requested:
                preview_doc.close()
                return

            self.progress.emit(90, "完成")
            self.prepared.emit(preview_doc)

        except Exception as e:
            logger.error(f"预览准备异常: {e}", exc_info=True)
            if not self._stop_requested:
                self.error.emit(f"预览失败: {str(e)}")
            for f in temp_files:
                _safe_unlink(f)
        finally:
            self._release_recyclable()

    def _release_recyclable(self):
        """关闭未被消费的可复用引擎（防止 doc 泄漏在 pin 状态）。"""
        eng, self._recyclable = self._recyclable, None
        if eng is not None:
            try:
                eng.close()
            except Exception:
                pass

    # ---------- Excel 按需分页预览 ----------
    def _try_paged_excel(self, params: PrintParams):
        """尝试用按需分页引擎构建 Excel 预览文档（统一传 PrintParams）。"""
        engine = None
        try:
            recyclable = self._recyclable
            if recyclable is not None:
                self._recyclable = None
                if recyclable.reconfigure(params):
                    engine = recyclable
                else:
                    recyclable.close()

            if engine is None:
                engine = ExcelPagedPreview(lo_service, self.file_path, params)
                if not engine.open():
                    engine.close()
                    return None

            preview_doc = ExcelPagedPreviewDocument(engine, self.params)
            return preview_doc
        except Exception as e:
            logger.warning(f"[分页预览] 不可用，回退 PDF 路径: {e}")
            if engine is not None:
                try:
                    engine.close()
                except Exception:
                    pass
            return None


# ====== 单页渲染 Worker ======
class PageRenderWorker(QThread):
    """后台渲染单个（或一批）输出页；结果用 QImage 返回。"""

    page_ready = Signal(int, QImage)
    render_failed = Signal(int, str)

    def __init__(self, preview_doc, indices):
        super().__init__()
        self._doc = preview_doc
        if isinstance(indices, int):
            self._indices = [indices]
        else:
            self._indices = list(indices)
        self._cancelled = False

    def cancel(self):
        self._cancelled = True

    def run(self):
        for index in self._indices:
            if self._cancelled:
                return
            try:
                self._prefetch_sources(index)
                img = self._doc.render_output_page(index)
                if not self._cancelled:
                    self.page_ready.emit(index, img)
            except Exception as e:
                logger.error(f"渲染输出页 {index} 失败: {e}", exc_info=True)
                if not self._cancelled:
                    self.render_failed.emit(index, str(e))

    def _prefetch_sources(self, output_index: int):
        """预取该输出页所需的源页（仅分页型数据源支持）。"""
        prefetch = getattr(self._doc, "prefetch", None)
        if not callable(prefetch):
            return
        try:
            sources = self._doc.source_pages_for_output(output_index)
            if sources:
                prefetch(sources)
        except Exception:
            pass


# ====== 主预览控件 ======
class DocumentPreviewer(QWidget):
    preview_updated = Signal()
    current_page_changed = Signal(int)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._first_render_pending: bool = False
        self._load_start_time: float = 0.0

        self._current_file: Optional[str] = None
        self._preview_doc = None  # PreviewDocument | ExcelPagedPreviewDocument
        self._total_pages: int = 0
        self._current_index: int = -1
        self._cache = LRUCache(PREVIEW_CACHE_CAPACITY)

        self._prepare_worker: Optional[PreviewPrepareWorker] = None
        self._render_worker: Optional[PageRenderWorker] = None
        self._render_queue: List[int] = []
        self._rendering_index: Optional[int] = None

        self._preview_params: Optional[PrintParams] = None
        self._debounce_timer: Optional[QTimer] = None
        self._setup_ui()

    # ==================== UI ====================
    def _setup_ui(self):
        preview_frame = QFrame()
        preview_frame.setObjectName("preview_frame")
        frame_layout = QVBoxLayout(preview_frame)
        layout = QVBoxLayout(self)

        nav_layout = QHBoxLayout()
        self.btn_first = QPushButton(_("DocumentPreviewer", "btn_first"))
        self.btn_first.setObjectName("btnFirst")
        self.btn_prev = QPushButton(_("DocumentPreviewer", "btn_prev"))
        self.btn_prev.setObjectName("btnPrev")
        self.btn_next = QPushButton(_("DocumentPreviewer", "btn_next"))
        self.btn_next.setObjectName("btnNext")
        self.btn_last = QPushButton(_("DocumentPreviewer", "btn_last"))
        self.btn_last.setObjectName("btnLast")
        self.label_page_info = QLabel("0 / 0")
        self.label_page_info.setMinimumWidth(60)
        self.label_page_info.setAlignment(Qt.AlignmentFlag.AlignCenter)

        self.btn_first.clicked.connect(lambda: self.go_to_page(0))
        self.btn_prev.clicked.connect(
            lambda: self.go_to_page(max(0, self._current_index - 1))
        )
        self.btn_next.clicked.connect(
            lambda: self.go_to_page(min(self._total_pages - 1, self._current_index + 1))
        )
        self.btn_last.clicked.connect(
            lambda: self.go_to_page(self._total_pages - 1)
        )

        nav_layout.addStretch()
        nav_layout.addWidget(self.btn_first)
        nav_layout.addWidget(self.btn_prev)
        nav_layout.addWidget(self.label_page_info)
        nav_layout.addWidget(self.btn_next)
        nav_layout.addWidget(self.btn_last)
        nav_layout.addStretch()

        self.paper_viewport = PaperViewport()
        self.paper_viewport.setMinimumSize(200, 200)

        self.progress_bar = QProgressBar()
        self.progress_bar.setMaximumHeight(4)
        self.progress_bar.setObjectName("previewProgress")
        self.progress_bar.setTextVisible(False)
        self.progress_bar.setVisible(False)

        frame_layout.addWidget(self.paper_viewport, 1, Qt.AlignmentFlag.AlignCenter)
        frame_layout.addWidget(self.progress_bar)
        layout.addWidget(preview_frame)
        layout.addLayout(nav_layout)
        self.setLayout(layout)
        self._update_nav_enabled()

    # ==================== 导航 ====================
    def go_to_page(self, index: int):
        t1 = time.perf_counter()
        if not self._preview_doc or index < 0 or index >= self._total_pages:
            return
        self._current_index = index
        self.label_page_info.setText(f"{index + 1} / {self._total_pages}")
        self._update_nav_enabled()
        self.current_page_changed.emit(index)

        cached = self._cache.get(index)
        if cached is not None:
            self.paper_viewport.set_page_pixmap(cached)
        else:
            self.paper_viewport.set_page_pixmap(None)
            self._enqueue_render(index, priority=True)

        self._prefetch_neighbors(index)
        logger.debug(
            f"[翻页耗时] {os.path.basename(self._current_file or '')}："
            f"{time.perf_counter()-t1:.4f}s"
        )

    def _update_nav_enabled(self):
        total = self._total_pages
        has_prev = self._current_index > 0
        has_next = 0 <= self._current_index < total - 1
        self.btn_first.setEnabled(has_prev)
        self.btn_prev.setEnabled(has_prev)
        self.btn_next.setEnabled(has_next)
        self.btn_last.setEnabled(has_next)

    # ==================== 渲染管线 ====================
    def _enqueue_render(self, index: int, priority: bool = False):
        if self._cache.has(index) or index == self._rendering_index:
            return
        if index in self._render_queue:
            self._render_queue.remove(index)
        if priority:
            self._render_queue.insert(0, index)
        else:
            self._render_queue.append(index)
        self._pump_render_queue()

    def _pump_render_queue(self):
        if self._render_worker and self._render_worker.isRunning():
            return
        if not self._render_queue or not self._preview_doc:
            return

        batch = self._take_render_batch()
        if not batch:
            return

        self._rendering_index = batch[0]
        self._render_worker = PageRenderWorker(self._preview_doc, batch)
        self._render_worker.page_ready.connect(self._on_page_ready)
        self._render_worker.render_failed.connect(self._on_page_failed)
        self._render_worker.finished.connect(self._on_render_worker_done)
        self._render_worker.start()

    def _take_render_batch(self) -> List[int]:
        head = self._render_queue[0]
        batch = [head]
        expected = head + 1
        for idx in list(self._render_queue[1:]):
            if len(batch) >= RENDER_BATCH_SIZE:
                break
            if idx == expected:
                batch.append(idx)
                expected = idx + 1
        for idx in batch:
            if idx in self._render_queue:
                self._render_queue.remove(idx)
        return batch

    def _on_page_ready(self, index: int, image: QImage):
        pixmap = QPixmap.fromImage(image)
        self._cache.put(index, pixmap)
        if index == self._current_index:
            self.paper_viewport.set_page_pixmap(pixmap)
            self.preview_updated.emit()

            if self._first_render_pending:
                self._finish_first_render_progress()

    def _on_page_failed(self, index: int, msg: str):
        logger.warning(f"渲染输出页 {index} 失败: {msg}")
        # 首屏渲染失败时进度条不能一直挂着
        if self._first_render_pending and index == self._current_index:
            self._first_render_pending = False
            self._load_start_time = 0.0
            self._show_progress(False)

    def _on_render_worker_done(self):
        self._rendering_index = None
        QTimer.singleShot(0, self._pump_render_queue)

    def _prefetch_neighbors(self, index: int):
        for offset in (1, -1):
            n = index + offset
            if 0 <= n < self._total_pages and not self._cache.has(n):
                self._enqueue_render(n, priority=False)

    def _cancel_render_pipeline(self):
        self._render_queue.clear()
        worker = self._render_worker
        self._render_worker = None
        self._rendering_index = None
        if worker and worker.isRunning():
            worker.cancel()
            if not worker.wait(3000):
                logger.warning("渲染线程 3s 内未退出（已放弃等待）")

    # ==================== Public API ====================
    def load_document(self, file_path: str):
        if not os.path.exists(file_path):
            raise FileNotFoundError(
                _("DocumentPreviewer", "file_not_found", path=file_path)
            )

        if self._prepare_worker and self._prepare_worker.isRunning():
            self._prepare_worker._stop_requested = True
            try:
                self._prepare_worker.progress.disconnect()
                self._prepare_worker.prepared.disconnect()
                self._prepare_worker.error.disconnect()
            except Exception:
                pass
            if not self._prepare_worker.wait(10000):
                self._prepare_worker.terminate()
                self._prepare_worker.wait()

        self._cancel_render_pipeline()

        recyclable = None
        if self._preview_doc:
            if (self._current_file == file_path and isinstance(self._preview_doc, ExcelPagedPreviewDocument)):
                recyclable = self._preview_doc.detach_engine()
            else:
                self._preview_doc.close()
            self._preview_doc = None
        self._cache.clear()

        self._current_file = file_path
        self._total_pages = 0
        self._current_index = -1
        self.label_page_info.setText("0 / 0")
        self._update_nav_enabled()
        self.paper_viewport.set_page_pixmap(None)
        self._show_progress(True)

        self._first_render_pending = True
        self._load_start_time = time.perf_counter()

        self._prepare_worker = PreviewPrepareWorker(
            file_path, self._preview_params,
            recyclable_engine=recyclable,
        )
        self._prepare_worker.progress.connect(self._on_progress)
        self._prepare_worker.prepared.connect(self._on_prepared)
        self._prepare_worker.error.connect(self._on_error)
        self._prepare_worker.start()

    def update_preview_params(self,file_path:str, new_params: PrintParams):
        old_params = copy.deepcopy(self._preview_params)
        self._preview_params = new_params
        self._current_file = file_path
        self.paper_viewport.set_paper(new_params.paper_size,new_params.orientation)

        if (self._preview_doc is not None and self._only_preview_range_changed(old_params, new_params)):
            if self._debounce_timer and self._debounce_timer.isActive():
                self._debounce_timer.stop()
            self._apply_page_range_inplace(new_params.page_range)
            return
        if self._debounce_timer is None:
            self._debounce_timer = QTimer(self)
            self._debounce_timer.setSingleShot(True)
            self._debounce_timer.timeout.connect(self._debounced_load)
        self._debounce_timer.start(300)

    def _only_preview_range_changed(self, old_params: PrintParams,
                                    new_params: PrintParams) -> bool:
        # 遍历 dataclass 的每个字段
        for f in fields(new_params):         
            if f.name == "page_range":
                continue    
            if getattr(old_params, f.name) != getattr(new_params, f.name):
                return False                   

        return True

    def _apply_page_range_inplace(self, page_range):
        t0 = time.perf_counter()
        self._cancel_render_pipeline()
        try:
            self._preview_doc.update_page_range(page_range)
        except Exception as e:
            logger.error(f"[PageRange 就地更新] 失败，回退到重新加载: {e}")
            if self._current_file:
                self.load_document(self._current_file)
            return

        self._cache.clear()
        self._total_pages = self._preview_doc.output_count

        if self._total_pages > 0:
            self.go_to_page(0)
        else:
            self._current_index = -1
            self.paper_viewport.set_page_pixmap(None)
            self.label_page_info.setText(_("DocumentPreviewer", "no_pages"))
            self._update_nav_enabled()
        self.preview_updated.emit()
        logger.debug(
            f"[PageRange 就地更新] range={page_range!r}, "
            f"output={self._total_pages}, "
            f"cost={(time.perf_counter()-t0)*1000:.1f}ms"
        )

    def _debounced_load(self):
        if self._current_file:
            self.load_document(self._current_file)

    def get_current_page_scaling_type(self):
        """当前预览页「实际生效」的 Excel 缩放模式。
        """
        doc = self._preview_doc
        if not isinstance(doc, ExcelPagedPreviewDocument):
            return None
        try:
            sources = doc.source_pages_for_output(self._current_index)
            src = sources[0] if sources else self._current_index
        except Exception:
            src = self._current_index
        in_scaled = doc.is_page_in_scaled_sheet(src)
        if in_scaled:
            return doc.scaling_type
        from models.file_model import ExcelScalingType
        return ExcelScalingType.NORMAL_SIZE

    def get_current_page_index(self) -> int:
        return self._current_index

    def get_total_pages(self) -> int:
        return self._total_pages

    def get_current_preview_pixmap(self) -> Optional[QPixmap]:
        if 0 <= self._current_index < self._total_pages:
            return self._cache.get(self._current_index)
        return None

    def clear_preview(self):
        self._cancel_render_pipeline()
        if self._preview_doc:
            self._preview_doc.close()
            self._preview_doc = None
        self._cache.clear()
        self._total_pages = 0
        self._current_index = -1
        self.paper_viewport.set_page_pixmap(None)
        self.label_page_info.setText("0 / 0")
        self._update_nav_enabled()
        self._show_progress(False)
        self._first_render_pending = False
        self._load_start_time = 0.0

    # ==================== 内部回调 ====================
    def _on_progress(self, percent: int, message: str):
        if self._first_render_pending:
            percent = min(percent, 90)
        self.progress_bar.setValue(percent)

    def _on_prepared(self, preview_doc):
        self._preview_doc = preview_doc
        self._total_pages = preview_doc.output_count

        if self._total_pages > 0:
            self.paper_viewport.set_paper(
                self._preview_params.paper_size,
                self._preview_params.orientation,
            )
            self.progress_bar.setValue(90)
            self.go_to_page(0)
            if self.paper_viewport.has_pixmap():
                self._finish_first_render_progress()
            # 首屏已就绪：后台预热其余缩放模式的首屏，之后切换模式秒出
            if isinstance(preview_doc, ExcelPagedPreviewDocument):
                preview_doc.start_prewarm()
        else:
            self.paper_viewport.set_page_pixmap(None)
            self.label_page_info.setText(_("DocumentPreviewer", "no_pages"))
            self._update_nav_enabled()
            self._show_progress(False)
            self._first_render_pending = False
        self.preview_updated.emit()

    def _finish_first_render_progress(self):
        """首屏像素就绪：进度条推到 100% 后延迟隐藏。

        延迟 50ms 是为了让用户看到「100%」这一帧，
        避免进度条从 90% 直接消失、画面随后才出现的错觉。
        """
        if not self._first_render_pending:
            return
        self._first_render_pending = False
        if self._load_start_time > 0:
            logger.info(
                f"[预览首屏耗时] {os.path.basename(self._current_file or '')}: "
                f"{(time.perf_counter() - self._load_start_time) * 1000:.0f}ms"
            )
            self._load_start_time = 0.0
        self.progress_bar.setValue(100)
        QTimer.singleShot(50, lambda: self._show_progress(False))

    def _on_error(self, msg: str):
        self._show_progress(False)
        self._first_render_pending = False
        self._load_start_time = 0.0
        self.paper_viewport.set_page_pixmap(None)
        self.label_page_info.setText(_("Common", "error"))
        logger.error(f"预览错误: {msg}")

    def _show_progress(self, show: bool):
        self.progress_bar.setValue(0)
        self.progress_bar.setVisible(show)

    # ==================== 清理 ====================
    def closeEvent(self, event):
        self._cancel_render_pipeline()
        pw = self._prepare_worker
        self._prepare_worker = None
        if pw and pw.isRunning():
            pw._stop_requested = True
            if not pw.wait(3000):
                pw.terminate()
                pw.wait()
        if self._preview_doc:
            self._preview_doc.close()
            self._preview_doc = None
        self._show_progress(False)
        self._first_render_pending = False
        self._load_start_time = 0.0
        super().closeEvent(event)