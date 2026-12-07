# This Source Code Form is subject to the terms of the Mozilla Public
# License, v. 2.0. If a copy of the MPL was not distributed with this
# file, You can obtain one at https://mozilla.org/MPL/2.0/.
"""Excel(Calc) 的按需分页预览引擎。
"""

import os
import time
import shutil
import tempfile
import threading
from typing import Any, Dict, List, Optional, Tuple

import fitz  # PyMuPDF

from utils.lo_env import uno, UnoProp
from utils.utils import _safe_unlink
from models.file_model import ExcelPrintMode, PrintParams
from ui.preview_layout import PREVIEW_TARGET_WIDTH_PX
from log.logger import get_logger
from services.excel_layout_engine import ExcelLayoutEngine

logger = get_logger("ExcelPagedPreview")

class ExcelPagedPreview:
    """Excel 分页预览引擎（按需导出 + 栅格化）。
    """

    def __init__(self, lo_service, file_path: str, params: PrintParams):
        self.lo_service = lo_service
        self.file_path = file_path
        # 统一参数源；Calc 专属选项从其中派生（含 is_landscape），与打印/页数统计一致
        self.params = params

        self._doc = None            # 只读缓存文档（整本预览用）
        self._owned_doc = False     # 标记 doc 是否为临时加载
        self._work_doc = None       # 可写副本（单 Sheet 预览用）
        self._work_copy_path = None # 副本在磁盘上的路径
        self._sheet_index = -1      # >=0 表示单 Sheet 模式
        self._total_pages = 0
        self._page_size_mm = (210.0, 297.0)
        self._closed = False
        self._pinned = False       # 是否已 pin 住 lo_service 里的缓存 doc
        self._lock = threading.Lock()
        # 导出产物缓存：页范围 → PDF 路径。
        self._export_cache: Dict[str, str] = {}
        # 首屏图像缓存：缩放模式 → (QImage, 宽mm, 高mm)。
        self._first_page_cache: Dict[str, Tuple[Any, float, float]] = {}
        # 快路径标记：首屏导出走了 Selection 单表快路径（绕开全本分页）
        self._fast_first_page = False
        # 后台预热过的模式指纹集合：判断某模式首屏是否已就绪
        self._prewarmed_keys: set = set()
        # 后台预热线程 / 停止标记（首屏就绪后启动，不阻塞 UI）
        self._prewarm_thread: Optional[threading.Thread] = None
        self._prewarm_stop = threading.Event()
        # 被缩放 Sheet 的页数
        self._scaled_sheet_pages: int = 0
        # 目标 Sheet 在 _work_doc 内的下标
        self._work_sheet_idx_in_doc: int = 0
        # 整本模式下首个可见 Sheet 的名字
        self._first_visible_sheet_name: str = ""

    # ==================== 打开 / 关闭 ====================

    def open(self) -> bool:
        """打开文档并算出页数。失败返回 False。

        整本预览复用只读缓存文档；单 Sheet 预览创建可写临时副本。
        """
        try:
            self._sheet_index = self._resolve_sheet_index()
            if self._sheet_index >= 0:
                ok = self._open_single_sheet()
            else:
                ok = self._open_whole_workbook()
            if ok:
                logger.info(
                    f"[分页预览] 打开成功: {os.path.basename(self.file_path)} "
                    f"模式={'单Sheet#%d' % self._sheet_index if self._sheet_index >= 0 else '整本'} "
                    f"总页数={self._total_pages}"
                )
            return ok
        except Exception as e:
            logger.error(f"[分页预览] 打开失败: {e}", exc_info=True)
            self.close()
            return False

    def warmup_export(self) -> bool:
        """预热 PDF 导出器，并**保留**产物供首屏复用。

        Args:
            无

        Returns:
            是否预热成功（失败不影响后续渲染）
        """
        if self._closed:
            return False
        try:
            # ---- 命中「模式 → 首屏图」缓存：直接复用 ----
            cached_img = self._take_first_page_cache()
            if cached_img is not None:
                logger.info("[分页预览] 首屏命中缩放模式缓存，跳过导出")
                return True

            # 后台正在预热：先等目标模式的首屏缓存就绪。
            if self.is_prewarming():
                if self.wait_for_first_page(timeout=2.0):
                    logger.info("[分页预览] 等待后台预热命中首屏缓存，跳过导出")
                    return True

            t0 = time.perf_counter()
            self.lo_service.uno_lock.lock()
            try:
                doc = self._work_doc if self._work_doc is not None else self._doc
                if doc is None:
                    return False
                sheet = self._first_page_sheet(doc)
                pdf_path = self._export_page_range(doc, "1", sheet=sheet)
                self._fast_first_page = sheet is not None
            finally:
                self.lo_service.uno_lock.unlock()

            if pdf_path:
                # 存下来给首屏复用（render_page / render_pages 都会命中它）
                self._keep_export("1", pdf_path)
                logger.info(
                    f"[分页预览] 预热导出第1页耗时 {time.perf_counter()-t0:.3f}s "
                    f"({'Selection 单表快路径' if self._fast_first_page else '整本导出'})"
                )
                return True
            return False
        except Exception as e:
            logger.debug(f"[分页预览] 导出器预热失败（可忽略）: {e}")
            return False

    def _first_visible_sheet(self, doc):
        """取整本工作簿中第一个**可见**的 Sheet。

        Returns:
            UNO Sheet 对象；找不到时返回 None
        """
        try:
            sheets = doc.getSheets()
            for i in range(sheets.getCount()):
                sheet = sheets.getByIndex(i)
                if not bool(sheet.getPropertyValue("IsVisible")):
                    continue
                return sheet
        except Exception:
            pass
        return None

    def _first_page_sheet(self, doc):
        """取「整本物理第 1 页所属的 Sheet」，用于首屏快路径。
        """
        if self._work_doc is not None:
            return None
        try:
            return self._first_visible_sheet(doc)
        except Exception:
            return None

    # ---------- 导出产物缓存（页范围 → PDF 路径） ----------

    def _keep_export(self, page_range: str, pdf_path: str):
        """记住一次导出，供同范围渲染直接复用。"""
        with self._lock:
            old = self._export_cache.get(page_range)
            self._export_cache[page_range] = pdf_path
        if old and old != pdf_path:
            _safe_unlink(old)

    def _peek_cached_export(self, page_range: str) -> Optional[str]:
        """查看缓存中的导出产物，但**不移出**"""
        with self._lock:
            return self._export_cache.get(page_range)

    def _drop_cached_export(self):
        """清空全部导出产物缓存（参数变化时调用）。"""
        with self._lock:
            old = list(self._export_cache.values())
            self._export_cache.clear()
        for path in old:
            _safe_unlink(path)

    # ---------- 首屏图像缓存（缩放模式 → 首屏图） ----------

    def _first_page_key(self, params=None) -> str:
        """当前缩放设置的指纹，用作首屏缓存的键。

        单 Sheet 模式：settings_fingerprint 已包含 sheet_index，key 天然区分；
        整本模式：手工拼接首个可见 Sheet 名——否则切 Sheet 可见性后
        首个可见 Sheet 变了，指纹不变会导致命中错误的旧首屏。
        """
        opts = self.params if params is None else params
        try:
            base = ExcelLayoutEngine.settings_fingerprint(opts)
        except Exception:
            base = str(getattr(opts.document_options, "scaling_type", ""))
        if self._work_doc is None and self._first_visible_sheet_name:
            return f"{base}|first_sheet={self._first_visible_sheet_name}"
        return base

    def _take_first_page_cache(self):
        """按当前缩放指纹取首屏图；没有则返回 None。"""
        key = self._first_page_key()
        with self._lock:
            return self._first_page_cache.get(key)

    def _put_first_page_cache(self, item: Tuple[Any, float, float],params=None):
        """按缩放指纹存首屏图。"""
        key = self._first_page_key(params)
        with self._lock:
            # 只保留有限个模式，避免内存无限增长
            if len(self._first_page_cache) >= 8:
                self._first_page_cache.pop(next(iter(self._first_page_cache)))
            self._first_page_cache[key] = item

    def _clear_first_page_cache(self):
        with self._lock:
            self._first_page_cache.clear()

    def _drop_first_page_cache(self, params=None) -> bool:
        """只丢弃某个缩放模式的首屏缓存（不动其它模式）。

        Returns:
            是否确实丢弃了条目
        """
        key = self._first_page_key(params)
        with self._lock:
            return self._first_page_cache.pop(key, None) is not None

    # ==================== 后台预热各缩放模式 ====================

    def start_prewarm_async(self):
        """后台异步预热各缩放模式首屏（幂等，只启动一次）。

        在「首屏已显示」后调用：预热约需 3s，放在后台不阻塞 UI；
        用户在这段时间里切换模式时，warmup_export 会等待对应模式
        的缓存就绪，避免触发 1s 的冷导出。
        """
        if self._closed or self._sheet_index >= 0:
            return
        with self._lock:
            if self._prewarm_thread is not None:
                return
            self._prewarm_stop.clear()
            t = threading.Thread(
                target=self._prewarm_worker, name="excel-prewarm", daemon=True)
            self._prewarm_thread = t
        t.start()

    def _prewarm_worker(self):
        try:
            self.prewarm_scaling_modes()
        except Exception as e:
            logger.debug(f"[分页预览] 后台预热线程异常: {e}")

    def is_prewarming(self) -> bool:
        t = self._prewarm_thread
        return t is not None and t.is_alive()

    def wait_for_first_page(self, timeout: float = 2.0, params=None) -> bool:
        """等待指定缩放模式的首屏缓存就绪（由后台预热填充）。

        Returns:
            True=缓存已就绪；False=超时仍未就绪（调用方应回退到导出）。
        """
        key = self._first_page_key(params)
        deadline = time.perf_counter() + timeout
        while time.perf_counter() < deadline:
            with self._lock:
                if key in self._first_page_cache:
                    return True
            if self._closed or not self.is_prewarming():
                # 预热线程已结束：再查一次即可
                with self._lock:
                    return key in self._first_page_cache
            time.sleep(0.02)
        with self._lock:
            return key in self._first_page_cache

    def prewarm_scaling_modes(self) -> int:
        """后台预热「各缩放模式的首屏」，让用户切到任何模式都瞬时。

        Returns:
            成功预热的模式数
        """
        if self._closed:
            return 0
        # 只对「整本预览」有意义（单 Sheet 模式的裁剪副本已是单表）
        if self._work_doc is not None:
            return 0
        if self._sheet_index >= 0:
            return 0

        from services.excel_sheet_crop import (
            crop_to_single_sheet, first_visible_sheet_index,
        )
        from models.file_model import ExcelScalingType

        try:
            vis = first_visible_sheet_index(self.file_path)
            if vis < 0:
                return 0
        except Exception:
            return 0

        # 待预热的模式：与设置对话框里的选项一一对应。
        modes = [
            (ExcelScalingType.FIT_ALL_ROWS_ON_ONE_PAGE, 100),
            (ExcelScalingType.FIT_SHEET_ON_ONE_PAGE, 100),
            (ExcelScalingType.FIT_ALL_COLUMNS_ON_ONE_PAGE, 100),
            (ExcelScalingType.CUSTOM_SCALING, 50),
            (ExcelScalingType.NORMAL_SIZE, 100),
        ]

        crop_path = None
        crop_doc = None
        warmed = 0
        try:
            crop_path = crop_to_single_sheet(self.file_path, vis)
            if not crop_path:
                return 0
            lo_service = self.lo_service
            lo_service.uno_lock.lock()
            try:
                crop_doc = lo_service.desktop.loadComponentFromURL(
                    uno.systemPathToFileUrl(crop_path), "_blank", 0,
                    (UnoProp(Name="Hidden", Value=True),))
            finally:
                lo_service.uno_lock.unlock()
            if crop_doc is None:
                return 0

            sheet = crop_doc.getSheets().getByIndex(0)
            try:
                style_name = sheet.getPropertyValue("PageStyle")
            except Exception:
                style_name = "Default"
            page_styles = crop_doc.getStyleFamilies().getByName("PageStyles")
            if not page_styles.hasByName(style_name):
                style_name = "Default"
            style = page_styles.getByName(style_name)

            for scaling_type, pct in modes:
                if self._closed or self._prewarm_stop.is_set():
                    break
                # 已缓存的模式跳过
                probe_opts = self._options_with(scaling_type, pct)
                probe_key = self._first_page_key(probe_opts)
                if probe_key in self._first_page_cache:
                    warmed += 1
                    continue

                lo_service.uno_lock.lock()
                try:
                    eng = ExcelLayoutEngine(lo_service)
                    eng._apply_page_style(style, probe_opts)
                    pdf_path = eng.export_page_range(crop_doc, "1")
                finally:
                    lo_service.uno_lock.unlock()
                if not pdf_path:
                    continue
                try:
                    item = self._rasterize(pdf_path)
                finally:
                    _safe_unlink(pdf_path)
                if item is not None:
                    self._put_first_page_cache(item, probe_opts)
                    with self._lock:
                        self._prewarmed_keys.add(probe_key)
                    warmed += 1
        except Exception as e:
            logger.debug(f"[分页预览] 预热缩放模式失败: {e}")
        finally:
            if crop_doc is not None:
                try:
                    lo_service.uno_lock.lock()
                    crop_doc.close(True)
                except Exception:
                    pass
                finally:
                    lo_service.uno_lock.unlock()
            if crop_path:
                _safe_unlink(crop_path)

        if warmed:
            logger.info(f"[分页预览] 已预热 {warmed} 个缩放模式的首屏")
        return warmed

    def _options_with(self, scaling_type, custom_percent: int):
        """构造「当前选项 + 指定缩放」的副本，用于预热与指纹计算。"""
        import copy as _copy
        opts = _copy.deepcopy(self.params)
        try:
            opts.document_options.scaling_type = scaling_type
            opts.document_options.custom_scale_percent = custom_percent
        except Exception:
            pass
        return opts

    def reconfigure(self, params: PrintParams) -> bool:
        """参数变化时原地重配（入参为统一 PrintParams）。"""
        if self._closed:
            return False

        # 与构造/打印/页数统计共用同一派生点，保证 is_landscape 等一致

        new_sheet_index = self._resolve_sheet_index(params)
        if new_sheet_index != self._sheet_index:
            return False

        lo_service = self.lo_service
        t0 = time.perf_counter()
        self._drop_cached_export()

        lo_service.uno_lock.lock()
        try:
            if self._work_doc is not None:
                # ★ 单 Sheet：用 _work_sheet_idx_in_doc，crop=0、hide=原 _sheet_index
                idx = self._work_sheet_idx_in_doc
                sheets = self._work_doc.getSheets()
                if idx < 0 or idx >= sheets.getCount():
                    idx = 0
                target = sheets.getByIndex(idx)
                ExcelLayoutEngine(lo_service).configure_excel_print_settings(
                    self._work_doc, params, target_sheet=target
                )
                self._total_pages = ExcelLayoutEngine.count_pages(self._work_doc, idx)
                self._scaled_sheet_pages = self._total_pages
                self._page_size_mm = self._probe_page_size(self._work_doc)
            else:
                if self._doc is None:
                    return False
                # 整本预览：缩放只作用于「首个可见 Sheet」
                eng = ExcelLayoutEngine(lo_service)
                eng.configure_excel_print_settings(self._doc, params)
                first_idx = eng._first_visible_sheet_index(self._doc)
                if first_idx < 0:
                    self._first_visible_sheet_name = ""
                    self._total_pages = ExcelLayoutEngine.count_pages(self._doc, -1)
                    self._scaled_sheet_pages = self._total_pages
                else:
                    try:
                        self._first_visible_sheet_name = (
                            self._doc.getSheets().getByIndex(first_idx).getName())
                    except Exception:
                        self._first_visible_sheet_name = ""
                    first_pages = ExcelLayoutEngine.count_pages(self._doc, first_idx)
                    other_pages = self._total_pages - self._scaled_sheet_pages
                    if other_pages < 0:
                        self._total_pages = ExcelLayoutEngine.count_pages(self._doc, -1)
                    else:
                        self._total_pages = other_pages + first_pages
                    self._scaled_sheet_pages = first_pages
                self._page_size_mm = self._probe_page_size(self._doc)

            self.params = params
            self._sheet_index = new_sheet_index
        finally:
            lo_service.uno_lock.unlock()

        logger.info(
            f"[分页预览] 原地重配(仅首个Sheet): {os.path.basename(self.file_path)} "
            f"总页数={self._total_pages} 耗时 {time.perf_counter() - t0:.3f}s"
        )
        return self._total_pages > 0

    def _resolve_sheet_index(self, params=None) -> int:
        """从选项解析目标 Sheet 下标；整本模式返回 -1。

        Args:
            params: 待解析的选项；None 时用 self.params
                     （reconfigure 需要在覆盖 self.params 之前先解析）。
        """
        opts = params if params is not None else self.params
        mode = getattr(opts.document_options, "print_mode", ExcelPrintMode.ENTIRE_WORKBOOK)
        if mode != ExcelPrintMode.ACTIVE_SHEET:
            return -1
        idx = getattr(opts.document_options, "sheet_index", 0)
        if idx is None or idx < 0:
            return -1
        return int(idx)

    def _open_whole_workbook(self) -> bool:
        """整本：复用只读缓存文档。"""
        t0 = time.perf_counter()
        self.lo_service.uno_lock.lock()
        t_lock = time.perf_counter()
        try:
            cache_hit = True
            self._doc = self.lo_service.get_cached_doc(self.file_path)
            if self._doc is None:
                cache_hit = False
                self._doc = self.lo_service._load_document_safely(self.file_path, cache=False)
                self._owned_doc = True
            t_doc = time.perf_counter()

            if not self._owned_doc:
                self.lo_service.pin_doc(self.file_path)
                self._pinned = True

            eng = ExcelLayoutEngine(self.lo_service)
            eng.configure_excel_print_settings(self._doc, self.params)
            t_conf = time.perf_counter()
            self._total_pages = ExcelLayoutEngine.count_pages(self._doc, -1)
            first_idx = ExcelLayoutEngine._first_visible_sheet_index(self._doc)
            if first_idx >= 0:
                try:
                    self._first_visible_sheet_name = (
                        self._doc.getSheets().getByIndex(first_idx).getName())
                except Exception:
                    self._first_visible_sheet_name = ""
                self._scaled_sheet_pages = ExcelLayoutEngine.count_pages(
                    self._doc, first_idx)
            else:
                self._first_visible_sheet_name = ""
                self._scaled_sheet_pages = self._total_pages
            t_count = time.perf_counter()
            self._page_size_mm = self._probe_page_size(self._doc)
        finally:
            self.lo_service.uno_lock.unlock()

        logger.info(
            "[分页预览] 打开耗时分解: 等锁 %.3fs | doc%s %.3fs | "
            "配置 %.3fs | 重算页数 %.3fs | 合计 %.3fs",
            t_lock - t0,
            "命中" if cache_hit else "加载",
            t_doc - t_lock, t_conf - t_doc, t_count - t_conf,
            time.perf_counter() - t0,
        )
        return self._total_pages > 0

    def _open_single_sheet(self) -> bool:
        """单 Sheet：优先用 **zip 级裁剪**，失败才回退到「副本 + 隐藏其它 Sheet」.
        """
        lo_service = self.lo_service
        lo_service.uno_lock.lock()
        try:
            # ---- 快路径：zip 级裁剪 ----
            if self._open_single_sheet_by_crop():
                self._total_pages = ExcelLayoutEngine.count_pages(
                    self._work_doc, 0
                )
                self._page_size_mm = self._probe_page_size(self._work_doc)
                if self._total_pages > 0:
                    return True
                # 裁剪产物不可用（页数为 0）→ 丢弃，走回退路径
                self._dispose_work_doc()

            # ---- 回退路径：临时副本 + 隐藏其它 Sheet ----
            return self._open_single_sheet_by_hide()
        finally:
            lo_service.uno_lock.unlock()

    # ---------- 单 Sheet：zip 级裁剪 ----------

    def _open_single_sheet_by_crop(self) -> bool:
        """把工作簿裁成只含目标 Sheet 的临时 xlsx 并加载（内部已持有 UNO 锁）。"""
        from services.excel_sheet_crop import crop_to_single_sheet, list_sheets

        ext = os.path.splitext(self.file_path)[1].lower()
        if ext not in (".xlsx", ".xlsm"):
            return False

        try:
            sheets = list_sheets(self.file_path)
        except Exception as e:
            logger.debug(f"[分页预览] 读取 Sheet 列表失败，改用隐藏法: {e}")
            return False
        if not sheets:
            return False

        if self._sheet_index >= len(sheets):
            logger.warning(
                f"[分页预览] sheet_index {self._sheet_index} 越界（共 {len(sheets)}），回退到 0"
            )
            self._sheet_index = 0

        cropped_path = crop_to_single_sheet(self.file_path, self._sheet_index)
        if not cropped_path:
            return False

        doc = self._load_work_doc(cropped_path)
        if not doc:
            _safe_unlink(cropped_path)
            return False

        self._work_copy_path = cropped_path
        self._work_doc = doc
        # ★ 裁剪后只剩 1 个 Sheet，目标 Sheet 在 doc 内的下标恒为 0
        self._work_sheet_idx_in_doc = 0

        target = doc.getSheets().getByIndex(0)
        ExcelLayoutEngine(self.lo_service).configure_excel_print_settings(
            doc, self.params, target_sheet=target
        )
        logger.info(
            f"[分页预览] 单 Sheet 走 zip 裁剪路径: {self._sheet_index} "
            f"({os.path.getsize(self.file_path)/1024:.0f}KB → "
            f"{os.path.getsize(cropped_path)/1024:.0f}KB)"
        )
        return True

    # ---------- 单 Sheet：临时副本 + 隐藏其它 Sheet（回退） ----------

    def _open_single_sheet_by_hide(self) -> bool:
        """回退方案：复制整本为临时副本，加载后隐藏其它 Sheet。"""
        self._work_copy_path = self._make_work_copy(self.file_path)
        if not self._work_copy_path:
            return False

        self._work_doc = self._load_writable(self._work_copy_path)
        if not self._work_doc:
            return False

        sheets = self._work_doc.getSheets()
        count = sheets.getCount()
        if self._sheet_index >= count:
            logger.warning(
                f"[分页预览] sheet_index {self._sheet_index} 越界（共 {count}），回退到 0"
            )
            self._sheet_index = 0

        for i in range(count):
            if i == self._sheet_index:
                continue
            try:
                sheets.getByIndex(i).IsVisible = False
            except Exception:
                continue

        target = sheets.getByIndex(self._sheet_index)
        self._work_sheet_idx_in_doc = self._sheet_index

        ExcelLayoutEngine(self.lo_service).configure_excel_print_settings(
            self._work_doc, self.params, target_sheet=target
        )
        self._total_pages = ExcelLayoutEngine.count_pages(
            self._work_doc, self._work_sheet_idx_in_doc
        )
        self._page_size_mm = self._probe_page_size(self._work_doc)
        return self._total_pages > 0

    @staticmethod
    def _make_work_copy(file_path: str) -> Optional[str]:
        try:
            ext = os.path.splitext(file_path)[1] or ".xlsx"
            fd, copy_path = tempfile.mkstemp(prefix="lo_prev_", suffix=ext)
            os.close(fd)
            shutil.copyfile(file_path, copy_path)
            return copy_path
        except Exception as e:
            logger.error(f"[分页预览] 创建临时副本失败: {e}")
            return None

    def _load_writable(self, path: str):
        try:
            url = uno.systemPathToFileUrl(os.path.abspath(path))
            props = (UnoProp(Name="Hidden", Value=True),)
            return self.lo_service.desktop.loadComponentFromURL(url, "_blank", 0, props)
        except Exception as e:
            logger.error(f"[分页预览] 以可写方式加载副本失败: {e}")
            return None

    def _load_work_doc(self, path: str):
        """加载裁剪产物（临时 xlsx）。

        裁剪产物是**我们自己生成的干净文件**，不需要「可写」语义，
        但要用 Hidden 方式加载，避免弹出界面。
        """
        try:
            url = uno.systemPathToFileUrl(os.path.abspath(path))
            props = (UnoProp(Name="Hidden", Value=True),)
            return self.lo_service.desktop.loadComponentFromURL(url, "_blank", 0, props)
        except Exception as e:
            logger.error(f"[分页预览] 加载裁剪产物失败: {e}")
            return None

    def _dispose_work_doc(self):
        """关闭并清理当前的工作文档与临时文件（用于失败回退）。"""
        if self._work_doc is not None:
            try:
                self._work_doc.close(True)
            except Exception:
                pass
            self._work_doc = None
        if self._work_copy_path:
            _safe_unlink(self._work_copy_path)
            self._work_copy_path = None
        self._work_sheet_idx_in_doc = 0

    def _probe_page_size(self, doc) -> Tuple[float, float]:
        """取页面物理尺寸（毫米）。取不到则用 A4。"""
        try:
            xr = doc.queryInterface(
                uno.getTypeByName("com.sun.star.view.XRenderable")
            )
            if xr is None:
                return (210.0, 297.0)
            device = doc.getPropertyValue("ReferenceDevice")
            opts = (UnoProp(Name="RenderDevice", Value=device),)
            for p in xr.getRenderer(0, doc, opts):
                if p.Name == "PageSize":
                    return (p.Value.Width / 100.0, p.Value.Height / 100.0)
        except Exception:
            pass
        return (210.0, 297.0)

    # ==================== 属性 ====================

    @property
    def total_pages(self) -> int:
        """当前模式下的总页数（整本 / 单 Sheet）。"""
        return self._total_pages

    @property
    def page_size_mm(self) -> Tuple[float, float]:
        """页面物理尺寸（毫米）。"""
        return self._page_size_mm

    @property
    def scaled_sheet_pages(self) -> int:
        """被应用缩放的 Sheet 所占的页数。"""
        return self._scaled_sheet_pages

    def is_page_in_scaled_sheet(self, page_index: int) -> bool:
        """页 index（0-based）是否落在「被缩放的 Sheet」范围内。

        单 Sheet 模式：所有页都在缩放 Sheet 内，恒为 True。
        整本模式：只有前 scaled_sheet_pages 页属于被缩放的首个 Sheet；
                  超出后是其余 Sheet 的正常排版，返回 False。
        """
        if self._work_doc is not None or self._scaled_sheet_pages <= 0:
            return True
        return 0 <= page_index < self._scaled_sheet_pages

    def first_page_is_ready(self, params=None) -> bool:
        """当前（或指定）缩放模式的首屏是否已缓存/预热好。

        UI 在切换缩放模式时据此判断：若已就绪可立即渲染；否则应等待
        后台预热完成，避免触发 1s 的冷导出（FIT_ROWS/FIT_SHEET 尤其慢）。
        """
        key = self._first_page_key(params)
        with self._lock:
            return key in self._first_page_cache

    # ==================== 渲染 ====================

    def render_page(self, page_index: int) -> Optional[Tuple[Any, float, float]]:
        """渲染第 page_index 页（0-based），返回 (QImage, 宽mm, 高mm)。

        Args:
            page_index: 0-based 页号

        Returns:
            (QImage, 宽mm, 高mm)；失败返回 None
        """
        if self._closed or self._total_pages <= 0:
            return None
        if not (0 <= page_index < self._total_pages):
            return None

        # 第 1 页：先查「缩放模式 → 首屏图」缓存。
        if page_index == 0:
            cached_img = self._take_first_page_cache()
            if cached_img is not None:
                return cached_img

        # PageRange 用 1-based
        range_str = str(page_index + 1)

        # 命中预热产物（warmup 刚导出的第 1 页）时直接复用：
        cached = self._peek_cached_export(range_str)
        if cached and os.path.exists(cached):
            item = self._rasterize(cached)
            if item is not None:
                if page_index == 0:
                    self._put_first_page_cache(item)
                return item

        try:
            lo_service = self.lo_service
            lo_service.uno_lock.lock()
            try:
                doc = self._work_doc if self._work_doc is not None else self._doc
                if doc is None:
                    return None
                # 二次检查：等待锁期间可能已被别的线程导出并缓存
                cached = self._peek_cached_export(range_str)
                if cached and os.path.exists(cached):
                    item = self._rasterize(cached)
                    if item is not None:
                        if page_index == 0:
                            self._put_first_page_cache(item)
                        return item
                pdf_path = self._export_page_range(doc, range_str)
            finally:
                lo_service.uno_lock.unlock()

            if not pdf_path or not os.path.exists(pdf_path):
                return None
            try:
                item = self._rasterize(pdf_path)
                if item is not None and page_index == 0:
                    self._put_first_page_cache(item)
                return item
            finally:
                _safe_unlink(pdf_path)
        except Exception as e:
            logger.error(f"[分页预览] 渲染第 {page_index} 页失败: {e}",
                         exc_info=True)
            return None

    def render_pages(self, page_indices: List[int]) -> Dict[int, Tuple[Any, float, float]]:
        """批量渲染多页（一次 UNO 导出带多个页，省往返）。

        【与 render_page 共用导出缓存】
        旧实现这里完全不看缓存，导致首屏那一页被导出两遍
        （warmup 导一次、prefetch 又导一次）。整本导一次要 0.5~2.8s，
        这个重复是「切缩放后首屏 5.6s」的主要来源之一。

        Args:
            page_indices: 0-based 页号列表

        Returns:
            {页号: (QImage, 宽mm, 高mm)}；失败的页不会出现在结果里
        """
        out: Dict[int, Tuple[Any, float, float]] = {}
        if self._closed or self._total_pages <= 0:
            return out

        valid = [i for i in page_indices
                 if 0 <= i < self._total_pages and i not in out]
        if not valid:
            return out

        # 先处理缓存命中的页（不加锁、不导出）
        #
        # 【两级缓存】
        # 1) 首屏图像缓存（按缩放模式）：用户切回看过的模式时命中，
        #    0 成本。
        # 2) 导出产物缓存（按页范围）：同一页刚导过就复用，不重复导出。
        # 两者都命中不了才真的导出。
        pending: List[int] = []
        for idx in valid:
            if idx == 0:
                cached_img = self._take_first_page_cache()
                if cached_img is not None:
                    out[idx] = cached_img
                    continue
            cached = self._peek_cached_export(str(idx + 1))
            if cached and os.path.exists(cached):
                item = self._rasterize(cached)
                if item is not None:
                    out[idx] = item
                    # 顺手把首屏存进「模式缓存」：
                    # 实际流程里首屏图往往由 prefetch 先渲染出来
                    # （render_page 走的是文档级缓存，会被它挡住），
                    # 若只在这里不存，模式缓存就永远填不上。
                    if idx == 0:
                        self._put_first_page_cache(item)
            else:
                pending.append(idx)
        if not pending:
            return out

        # 只支持**连续**区间一次导出；不连续则逐页处理
        groups: List[List[int]] = []
        for idx in sorted(set(pending)):
            if groups and idx == groups[-1][-1] + 1:
                groups[-1].append(idx)
            else:
                groups.append([idx])

        for group in groups:
            pdf_path = None
            try:
                lo_service = self.lo_service
                lo_service.uno_lock.lock()
                try:
                    doc = self._work_doc if self._work_doc is not None else self._doc
                    if doc is None:
                        continue
                    if len(group) == 1:
                        page_range = str(group[0] + 1)
                    else:
                        page_range = f"{group[0] + 1}-{group[-1] + 1}"
                    pdf_path = self._export_page_range(doc, page_range)
                finally:
                    lo_service.uno_lock.unlock()

                if not pdf_path or not os.path.exists(pdf_path):
                    continue

                for offset, idx in enumerate(group):
                    item = self._rasterize(pdf_path, page_offset=offset)
                    if item is not None:
                        out[idx] = item
                        if idx == 0:
                            self._put_first_page_cache(item)
            except Exception as e:
                logger.error(f"[分页预览] 批量渲染失败: {e}", exc_info=True)
            finally:
                if pdf_path:
                    _safe_unlink(pdf_path)

        return out

    def _export_page_range(self, doc, page_range: str,
                           sheet=None) -> Optional[str]:
        """导出页范围 PDF（内部已持有 UNO 锁）。"""
        return ExcelLayoutEngine(self.lo_service).export_page_range(
            doc, page_range, sheet=sheet
        )

    def _rasterize(self, pdf_path: str, page_offset: int = 0) -> Optional[Tuple[Any, float, float]]:
        """把 PDF 的某一页栅格化成 QImage（内部不持有 UNO 锁）。

        Args:
            pdf_path: PDF 路径
            page_offset: PDF 内的页序号（批量导出时用）
        """
        try:
            doc = fitz.open(pdf_path)
            try:
                if doc.page_count <= page_offset:
                    return None
                page = doc.load_page(page_offset)
                rect = page.rect
                w_mm = rect.width * 25.4 / 72
                h_mm = rect.height * 25.4 / 72

                # 按目标宽度反推缩放系数：预览画布约 300px 宽，
                # 渲染到 2 倍宽即可兼顾清晰度与速度。
                zoom = PREVIEW_TARGET_WIDTH_PX / max(1.0, rect.width)
                matrix = fitz.Matrix(zoom, zoom)
                pix = page.get_pixmap(matrix=matrix, alpha=False)
                from PySide6.QtGui import QImage
                img = QImage(
                    pix.samples, pix.width, pix.height,
                    pix.stride, QImage.Format_RGB888
                ).copy()
                return img, w_mm, h_mm
            finally:
                doc.close()
        except Exception as e:
            logger.error(f"[分页预览] 栅格化失败: {e}", exc_info=True)
            return None

    # ==================== 清理 ====================

    def close(self):
        """释放文档与临时副本。"""
        with self._lock:
            if self._closed:
                return
            self._closed = True
        # 通知后台预热尽快停止；预热内部持有独立的裁剪 doc，
        # 这里不 join（避免关闭时卡住），其 _closed 检查会兜底。
        self._prewarm_stop.set()

        lo_service = self.lo_service
        try:
            lo_service.uno_lock.lock()
        except Exception:
            pass
        try:
            if self._work_doc is not None:
                self._work_doc.close(True)
                self._work_doc = None
            # 临时加载的，必须在这里关掉释放内存
            if self._owned_doc and self._doc is not None:
                self._doc.close(True)
            # self._doc 归 lo_service 的缓存所有，这里不能关；
            # 但要解除 pin，否则这个 doc 永远不会被 LRU 回收。
            if self._pinned:
                lo_service.unpin_doc(self.file_path)
                self._pinned = False
            self._doc = None
        finally:
            lo_service.uno_lock.unlock()

        _safe_unlink(self._work_copy_path)
        self._work_copy_path = None
        # 清理被保留待复用的导出产物
        self._drop_cached_export()
        # 清理首屏图像缓存（内含 QImage，占内存）
        self._clear_first_page_cache()

    def __del__(self):
        try:
            self.close()
        except Exception:
            pass
