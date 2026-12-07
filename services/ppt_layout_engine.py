# This Source Code Form is subject to the terms of the Mozilla Public
# License, v. 2.0. If a copy of the MPL was not distributed with this
# file, You can obtain one at https://mozilla.org/MPL/2.0/.

# ppt_layout_engine.py
import os
import io
import time
import hashlib
import tempfile
import fitz
from typing import Dict, Any
from models.file_model import (
    PresentationContentType, PaperOrientations, ScalingMode,
    LayoutDirection, PrintParams
)
from config.settings import UNO_CONST
from utils.paper_utils import PaperSizeHelper, DocumentHelper
from log.logger import get_logger
from PySide6.QtCore import QMutex
from utils.cache_utils import ppt_metadata_cache

logger = get_logger("PPTLayoutEngine")


class PPTLayoutEngine:
    """
    PPT 布局引擎：统一处理幻灯片、讲义、备注、大纲的 PDF 生成。
    预览和打印均调用此引擎获得布局后的 PDF 文件。

    字体子集化策略：
      - 上传阶段调用 _warmup_subset_cache，把 0.6s 的字体子集化前置，
        用户无感。
      - 生成阶段用同样的字符集查磁盘缓存，命中后 ~5ms。
      - 缓存 key = MD5(字体路径 | 字体 mtime | 排序后的字符集)，
        字体替换或备注内容变化都会自动失效。
    """

    # -------------------- 静态布局映射 --------------------
    LAYOUT_MAP_PORTRAIT = {
        1: (1, 1),
        2: (2, 1),
        3: (3, 2), 
        4: (2, 2),
        6: (3, 2),
        9: (3, 3)
    }
    LAYOUT_MAP_LANDSCAPE = {
        1: (1, 1),
        2: (1, 2),
        3: (2, 3), 
        4: (2, 2),
        6: (2, 3),
        9: (3, 3)
    }

    # 进程内字体字节缓存：同一字体只从磁盘读一次
    _FONT_BYTES_CACHE = {}

    def __init__(self, lo_service):
        """
        Args:
            lo_service: UnoConnectorService 实例，提供 UNO 文档操作能力。
        """
        self.lo_service = lo_service
        self._lock = QMutex()

    # ===================== 公共接口 =====================
    def generate_layout_pdf(self, file_path: str, params: PrintParams) -> str:
        """
        根据参数生成布局后的 PDF 临时文件路径。

        Args:
            file_path: 原始 PPT 文件路径
            params: 统一打印参数（PrintParams）
        Returns:
            临时 PDF 文件路径
        """
        self._lock.lock()
        ppt_options = params.document_options
        try:
            # 解析纸张尺寸
            if isinstance(params.paper_size, str):
                paper_info = PaperSizeHelper.get_raw_data_by_display_name(params.paper_size)
                paper_w_mm = float(paper_info["width"])
                paper_h_mm = float(paper_info["height"])
            else:
                paper_w_mm, paper_h_mm = params.paper_size

            is_landscape = (params.orientation == PaperOrientations.LANDSCAPE)

            # 分发
            if ppt_options.content_type == PresentationContentType.SLIDES:
                return self._generate_slides_pdf(
                    file_path, paper_w_mm, paper_h_mm,
                    is_landscape,
                    params.scaling_mode,
                    ppt_options.draw_slide_border
                )
            elif ppt_options.content_type == PresentationContentType.HANDOUTS:
                return self._generate_handouts_pdf(
                    file_path, paper_w_mm, paper_h_mm,
                    is_landscape,
                    ppt_options.handout_slides_per_page,
                    ppt_options.handout_layout_order,
                    ppt_options.draw_slide_border
                )
            elif ppt_options.content_type == PresentationContentType.NOTES:
                return self._generate_notes_pdf(
                    file_path, paper_w_mm, paper_h_mm,
                    is_landscape,
                    ppt_options.draw_slide_border
                )
            elif ppt_options.content_type == PresentationContentType.OUTLINE:
                return self._generate_outline_pdf(
                    file_path, paper_w_mm, paper_h_mm,
                    is_landscape
                )
            else:
                raise ValueError(f"Unsupported content_type: {ppt_options.content_type}")
        finally:
            self._lock.unlock()

    # ===================== 幻灯片模式 =====================
    def _generate_slides_pdf(self, file_path, paper_w_mm, paper_h_mm,
                             is_landscape, scaling_mode, draw_border) -> str:
        """幻灯片模式：居中/缩放/旋转每一页"""
        raw_pdf = self._export_ppt_to_pdf(file_path)
        rotate_angle = 90 if is_landscape else 0
        scale_to_fit = (scaling_mode == ScalingMode.FIT_TO_PRINTABLE)

        processed_pdf = self.lo_service.transform_pdf(
            input_pdf=raw_pdf,
            target_width_mm=paper_w_mm,
            target_height_mm=paper_h_mm,
            rotate_angle=rotate_angle,
            scale_to_fit=scale_to_fit,
            keep_aspect_ratio=True,
            show_border=draw_border
        )
        return processed_pdf

    # ===================== 讲义模式=====================
    def _generate_handouts_pdf(self, file_path, paper_w_mm, paper_h_mm,
                               is_landscape, slides_per_page, layout_order,
                               draw_border) -> str:
        """讲义模式：调用内部讲义合成方法"""
        raw_pdf = self._export_ppt_to_pdf(file_path)
        handout_pdf = self._create_handout_pdf(
            input_pdf_path=raw_pdf,
            slides_per_page=slides_per_page,
            paper_size_mm=(paper_w_mm, paper_h_mm),
            is_landscape=is_landscape,
            draw_border=draw_border,
            draw_direction=layout_order
        )
        return handout_pdf


    def _create_handout_pdf(self, input_pdf_path, slides_per_page,
                            paper_size_mm, is_landscape,
                            draw_border, draw_direction) -> str:
        """
        内部讲义合成方法
        """
        if slides_per_page.page_count not in self.LAYOUT_MAP_PORTRAIT:
            raise ValueError(f"不支持的排版数量: {slides_per_page}")

        # 确定行列
        if is_landscape:
            rows, cols = self.LAYOUT_MAP_LANDSCAPE[slides_per_page.page_count]
            paper_w_mm, paper_h_mm = max(paper_size_mm), min(paper_size_mm)
        else:
            rows, cols = self.LAYOUT_MAP_PORTRAIT[slides_per_page.page_count]
            paper_w_mm, paper_h_mm = min(paper_size_mm), max(paper_size_mm)

        # 单位转换
        paper_w_pt = paper_w_mm * UNO_CONST["MM_TO_PT"]
        paper_h_pt = paper_h_mm * UNO_CONST["MM_TO_PT"]

        margin_h_pt = 10.0 * UNO_CONST["MM_TO_PT"]
        gap_h_pt = 10.0 * UNO_CONST["MM_TO_PT"]
        margin_v_pt = 20 * UNO_CONST["MM_TO_PT"]

        available_width = paper_w_pt - 2 * margin_h_pt - (cols - 1) * gap_h_pt
        cell_width = available_width / cols
        available_height = paper_h_pt - 2 * margin_v_pt
        cell_height = available_height / rows

        slide_width = cell_width
        slide_height = slide_width * (9 / 16)

        src_doc = fitz.open(input_pdf_path)
        dst_doc = fitz.open()
        slide_index = 0
        total_slides = len(src_doc)

        # 生成网格坐标顺序
        grid_coords = [(r, c) for r in range(rows) for c in range(cols)]
        if draw_direction == LayoutDirection.TOP_BOTTOM_THEN_RIGHT:
            grid_coords.sort(key=lambda x: (x[1], x[0]))

        while slide_index < total_slides:
            new_page = dst_doc.new_page(width=paper_w_pt, height=paper_h_pt)
            for r, c in grid_coords:
                grid_x = margin_h_pt + c * (cell_width + gap_h_pt)
                grid_y = margin_v_pt + r * cell_height
                offset_y = (cell_height - slide_height) / 2
                content_rect = fitz.Rect(
                    grid_x, grid_y + offset_y,
                    grid_x + slide_width, grid_y + offset_y + slide_height
                )

                # 判断笔记区（仅针对 3 张/页）
                is_notes_area = False
                if slides_per_page.page_count == 3:
                    if is_landscape and r == 1:
                        is_notes_area = True
                    elif not is_landscape and c == 1:
                        is_notes_area = True

                if is_notes_area:
                    self._draw_notes_placeholder(new_page, content_rect)
                else:
                    if slide_index >= total_slides:
                        break
                    new_page.show_pdf_page(content_rect, src_doc, slide_index,
                                           keep_proportion=False)
                    if draw_border:
                        inner_rect = content_rect + (-1, -1, 1, 1)
                        new_page.draw_rect(inner_rect, color=(0, 0, 0), width=1)
                    slide_index += 1

        out_path = tempfile.mktemp(suffix="_handout.pdf")
        dst_doc.save(out_path, garbage=4, deflate=False)
        src_doc.close()
        dst_doc.close()
        return out_path

    @staticmethod
    def _draw_notes_placeholder(page, rect):
        """绘制笔记占位横线"""
        x, y, x1, y1 = rect.x0, rect.y0, rect.x1, rect.y1
        w, h = rect.width, rect.height
        page.draw_line(fitz.Point(x, y1), fitz.Point(x1, y1),
                       color=(0, 0, 0), width=0.5)
        line_spacing = h / 7
        for i in range(7):
            current_y = y1 - (i * line_spacing)
            if i == 7:continue
            page.draw_line(fitz.Point(x, current_y),fitz.Point(x + w, current_y),color=(0, 0, 0), width=0.5)

    # ===================== 备注模式 =====================
    def _generate_notes_pdf(self, file_path, paper_w_mm, paper_h_mm,
                            is_landscape, draw_border) -> str:
        """备注模式：生成含幻灯片和备注的 PDF。
        raw PDF 走缓存；"""
        
        raw_pdf = self.lo_service.get_or_create_pdf(file_path)
        
        if not raw_pdf:
            raise RuntimeError("无法导出幻灯片 PDF")
        notes_list = self._get_notes_list(file_path)
        if notes_list is None:
            raise RuntimeError("无法提取备注")

        notes_pdf = self._build_notes_pdf_from_raw(
            raw_pdf, notes_list, paper_w_mm, paper_h_mm,
            is_landscape, draw_border
        )
        return notes_pdf

    def _get_notes_list(self, file_path=None,use_cache=True):
        """提取备注列表。doc 走小容量缓存（cache=True），反复调整参数时免重复加载。"""

        # 尝试读取缓存
        if use_cache:
            meta = ppt_metadata_cache.read(file_path)
            if meta is not None:
                return meta.notes

        self._ensure_metadata_cached(file_path, doc=None)
        meta = ppt_metadata_cache.read(file_path)
        return meta.notes

    def _extract_notes_paras(self, doc):
        """提取所有备注页的结构化段落。
        返回: [{ 'slide_number': int, 'paras': [ {text,size,bold,italic,color}, ... ] }, ...]
        """
        notes_list = []
        draw_pages = doc.getDrawPages()
        for i in range(draw_pages.getCount()):
            slide = draw_pages.getByIndex(i)
            notes_page = slide.getNotesPage()
            paras = []
            if notes_page:
                for j in range(notes_page.getCount()):
                    shape = notes_page.getByIndex(j)
                    if shape.supportsService("com.sun.star.drawing.TextShape"):
                        text = shape.getText()
                        if hasattr(text, "createEnumeration"):
                            para_enum = text.createEnumeration()
                            while para_enum.hasMoreElements():
                                para = para_enum.nextElement()
                                if not para.supportsService("com.sun.star.text.Paragraph"):
                                    continue

                                para_text = para.getString()

                                if not para_text.strip():
                                    paras.append({
                                        "text": "",
                                        "size": 12.0,
                                        "bold": False,
                                        "italic": False,
                                        "color": [0.0, 0.0, 0.0],
                                    })
                                    continue

                                try:
                                    font_height = para.getPropertyValue("CharHeight") or 12.0
                                except Exception:
                                    font_height = 12.0

                                try:
                                    is_bold = para.getPropertyValue("CharWeight") > 100
                                except Exception:
                                    is_bold = False

                                try:
                                    is_italic = para.getPropertyValue("CharPosture") == 2
                                except Exception:
                                    is_italic = False

                                try:
                                    color_val = para.getPropertyValue("CharColor")
                                except Exception:
                                    color_val = None

                                if color_val is None or color_val == -1:
                                    color_val = 0x000000

                                r = ((color_val >> 16) & 0xFF) / 255.0
                                g = ((color_val >> 8) & 0xFF) / 255.0
                                b = (color_val & 0xFF) / 255.0

                                paras.append({
                                    "text": para_text,
                                    "size": float(font_height),
                                    "bold": bool(is_bold),
                                    "italic": bool(is_italic),
                                    "color": [r, g, b],
                                })
            notes_list.append({
                "slide_number": i + 1,
                "paras": paras,
            })
        return notes_list

    # ===================== 字体资源 & 子集化 =====================
    @staticmethod
    def _chars_to_text(chars) -> str:
        """把字符集合转成排序后的字符串。
        排序保证缓存 key 稳定（set 迭代顺序跨进程/跨运行不保证一致）。
        """
        return "".join(sorted(set(chars)))

    @staticmethod
    def _collect_notes_chars(notes_list) -> str:
        """收集备注所有段落里的字符，返回排序后字符串。"""
        chars = set()
        for item in (notes_list or []):
            for p in item.get("paras", []):
                chars.update(p.get("text", ""))
        return PPTLayoutEngine._chars_to_text(chars)

    @staticmethod
    def _load_font_bytes(path: str) -> bytes:
        """进程内缓存字体文件字节，避免重复 IO。"""
        cache = PPTLayoutEngine._FONT_BYTES_CACHE
        if path not in cache:
            with open(path, "rb") as f:
                cache[path] = f.read()
        return cache[path]

    @staticmethod
    def _subset_font(src_path: str, text: str, out_path: str) -> str:
        """把 src_path 字体按 text 里出现的字符子集化，输出到 out_path。"""
        from fontTools import subset
        from fontTools.ttLib import TTFont

        if not text:
            text = " "

        font_bytes = PPTLayoutEngine._load_font_bytes(src_path)
        font = TTFont(io.BytesIO(font_bytes), fontNumber=0, lazy=True)
        try:
            options = subset.Options()
            # CJK 字体的 GSUB/GPOS 是最大的表之一，备注不需要复杂排版
            options.layout_features = ["kern"]
            options.notdef_outline = True
            options.recalc_bounds = True
            options.recalc_timestamp = False
            options.drop_tables += [
                "DSIG", "EBDT", "EBLC", "CBDT", "CBLC",
                "SVG ", "COLR", "CPAL", "FFTM", "meta",
                "vhea", "vmtx", "VORG",   # 竖排相关
                "BASE", "JSTF", "MATH",   # 复杂排版
            ]
            subsetter = subset.Subsetter(options=options)
            subsetter.populate(text=text)
            subsetter.subset(font)
            font.save(out_path)
        finally:
            font.close()
        return out_path

    def _get_cached_subset(self, src_path: str, text: str) -> str:
        """返回子集字体的缓存路径。未命中才真正生成。

        key = MD5(字体路径 | 字体 mtime | 字符集)：
          - 字体被替换（mtime 变）→ 缓存失效。
          - 备注字符集不变 → 二次调用直接复用。
        """
        try:
            mtime = os.path.getmtime(src_path)
        except OSError:
            mtime = 0

        key_src = f"{src_path}|{mtime}|{text}"
        key = hashlib.md5(key_src.encode("utf-8")).hexdigest()
        cache_dir = UNO_CONST["SUBSET_FONTS_CACHE_DIR"]
        os.makedirs(cache_dir, exist_ok=True)
        cache_path = os.path.join(cache_dir, f"{key}.ttf")

        if os.path.isfile(cache_path) and os.path.getsize(cache_path) > 0:
            logger.info(f"子集字体缓存命中: {os.path.basename(cache_path)}")
            return cache_path

        # 未命中：先生成到临时文件，再原子替换到缓存路径
        fd, tmp_path = tempfile.mkstemp(suffix=".ttf", dir=cache_dir)
        os.close(fd)
        try:
            self._subset_font(src_path, text, tmp_path)
            os.replace(tmp_path, cache_path)
        except Exception:
            if os.path.exists(tmp_path):
                try:
                    os.unlink(tmp_path)
                except Exception:
                    pass
            raise

        kb = os.path.getsize(cache_path) / 1024
        logger.info(f"字体子集化完成: {os.path.basename(src_path)} → {kb:.1f} KB "
                    f"(字符数 {len(set(text))})")
        return cache_path

    def _make_subset_fonts(self, regular_file, text):
        """按 all_text 子集化字体。

        返回 (regular_path)，路径均为磁盘缓存文件（常驻）
        """
        if not regular_file or not text:
            return regular_file

        new_regular = regular_file

        try:
            new_regular = self._get_cached_subset(regular_file, text)
        except Exception as e:
            logger.warning(f"常规字体子集化失败，使用原字体: {e}")
            return regular_file

        return new_regular

    def _warmup_subset_cache(self, notes_list, outline_text):
        """备注页和大纲字体子集化，写入磁盘缓存。"""
        regular_file = DocumentHelper.get_project_font_path()
        if not regular_file:
            return

        notes_text = self._collect_notes_chars(notes_list)
        outline_str = self._chars_to_text(outline_text or "")

        try:
            if notes_text:
                self._get_cached_subset(regular_file, notes_text)

            if outline_str:
                self._get_cached_subset(regular_file, outline_str)
        except Exception as e:
            logger.warning(f"字体子集缓存预热失败（不影响主流程）: {e}")
            return

    # ===================== 备注 PDF 合成 =====================
    def _build_notes_pdf_from_raw(self, slides_pdf_path, notes_list,
                                  paper_w_mm, paper_h_mm,
                                  is_landscape, draw_border) -> str:
        """使用 slides PDF 和备注列表合成备注 PDF"""
        factor = UNO_CONST["MM_TO_PT"]
        if is_landscape:
            page_w_pt = max(paper_w_mm, paper_h_mm) * factor
            page_h_pt = min(paper_w_mm, paper_h_mm) * factor
            border_mx, border_my = 6, 4
        else:
            page_w_pt = min(paper_w_mm, paper_h_mm) * factor
            page_h_pt = max(paper_w_mm, paper_h_mm) * factor
            border_mx, border_my = 4, 6

        slides_doc = fitz.open(slides_pdf_path)
        notes_doc = fitz.open()

        regular_file = DocumentHelper.get_project_font_path()

        # ---------- 用与上传阶段完全一致的字符集查询子集缓存 ----------
        if regular_file:
            all_text = self._collect_notes_chars(notes_list)
            if all_text:
                regular_file = self._make_subset_fonts(
                    regular_file, all_text
                )
        # --------------------------------------------------------------

        if not regular_file:
            logger.warning(
                "未找到中文字体文件，备注页将使用 Helvetica，中文可能显示异常。"
            )

        try:
            for i in range(len(slides_doc)):
                slide_page = slides_doc[i]
                slide_rect = slide_page.rect
                new_page = notes_doc.new_page(width=page_w_pt, height=page_h_pt)

                if draw_border:
                    border_rect = fitz.Rect(border_mx, border_my,
                                            page_w_pt - border_mx,
                                            page_h_pt - border_my)
                    new_page.draw_rect(border_rect, color=(0, 0, 0), width=0.5)

                margin_x, margin_y, gap = 40, 72, 20
                max_slide_h_ratio = 0.55
                avail_w = page_w_pt - margin_x
                max_slide_h = (page_h_pt - 2 * margin_y - gap) * max_slide_h_ratio
                scale = min(avail_w / slide_rect.width,
                            max_slide_h / slide_rect.height)
                scaled_w = slide_rect.width * scale
                scaled_h = slide_rect.height * scale
                slide_x = (page_w_pt - scaled_w) / 2
                slide_y = margin_y

                new_page.show_pdf_page(
                    fitz.Rect(slide_x, slide_y,
                              slide_x + scaled_w, slide_y + scaled_h),
                    slides_doc, i, clip=slide_rect, rotate=0
                )

                paras = notes_list[i].get("paras", []) if i < len(notes_list) else []
                if paras:
                    notes_top = slide_y + scaled_h + gap
                    notes_bottom = page_h_pt - margin_y
                    if notes_bottom > notes_top:
                        self._render_notes_paras(
                            new_page, paras,
                            x0=60.0, y0=notes_top,
                            x1=page_w_pt - 60.0, y1=notes_bottom,
                            regular_fontfile=regular_file
                        )

            fd, out_pdf = tempfile.mkstemp(suffix="_notes.pdf")
            os.close(fd)
            notes_doc.save(out_pdf, garbage=4, deflate=False)
            return out_pdf
        finally:
            notes_doc.close()
            slides_doc.close()

    @staticmethod
    def _render_notes_paras(page, paras, x0, y0, x1, y1,regular_fontfile):
        """用 insert_textbox 渲染结构化段落，字体通过文档级或页面级提供。"""
        y = y0
        for p in paras:
            if y >= y1:
                break

            text = p.get("text", "")
            size = float(p.get("size", 12.0))
            line_h = size * 1.4

            if not text:
                y += line_h
                continue

            is_bold = bool(p.get("bold"))

            color = p.get("color", (0.0, 0.0, 0.0))
            if isinstance(color, list):
                color = tuple(color)
            if not isinstance(color, tuple) or len(color) != 3:
                color = (0.0, 0.0, 0.0)

            kwargs = {
                "fontsize": size,
                "color": color,
                "align": fitz.TEXT_ALIGN_LEFT,
            }

            if regular_fontfile:
                kwargs["fontname"] = "CJK-Regular"
                kwargs["fontfile"] = regular_fontfile
            else:
                kwargs["fontname"] = "helv"

            try:
                rc = page.insert_textbox(
                    fitz.Rect(x0, y, x1, y1), text, **kwargs
                )
            except Exception as e:
                logger.error(f"备注段落渲染失败: {e}")
                y += line_h
                continue

            if rc < 0:
                break

            consumed = (y1 - y) - rc
            y += max(consumed, line_h)

    # ===================== 大纲模式 =====================
    def _generate_outline_pdf(self, file_path, paper_w_mm, paper_h_mm,
                              is_landscape) -> str:
        """大纲模式：生成纯文本大纲 PDF"""
        outline_text = self._get_outline_text(file_path)
        return self._create_outline_pdf_from_text(
            outline_text, paper_w_mm, paper_h_mm, is_landscape
        )

    def _get_outline_text(self, file_path=None,use_cache=True) -> str:
        """提取大纲。doc 走小容量缓存（cache=True），反复调整参数时免重复加载。"""
        if use_cache:
            meta = ppt_metadata_cache.read(file_path)
            if meta is not None:
                return meta.outline

        self._ensure_metadata_cached(file_path, doc=None)
        meta = ppt_metadata_cache.read(file_path)
        return meta.outline

    def _extract_outline(self, doc) -> str:
        """使用 OutlinerShape 提取大纲"""
        outline_text = ""
        try:
            draw_pages = doc.getDrawPages()
            for i in range(draw_pages.getCount()):
                slide = draw_pages.getByIndex(i)
                title = self._extract_slide_title(slide)
                outline_text += f"{i+1}: {title}\n"
        except Exception as e:
            logger.error(f"提取大纲出错: {e}")
        return outline_text

    def _extract_slide_title(self, slide) -> str:
        """从单张幻灯片提取标题"""
        try:
            for j in range(slide.getCount()):
                shape = slide.getByIndex(j)
                if hasattr(shape, 'supportsService') and \
                   shape.supportsService("com.sun.star.presentation.TitleTextShape"):
                    text = shape.getText()
                    cursor = text.createTextCursor()
                    return cursor.getString().strip()
        except Exception as e:
            logger.error(f"提取单张标题出错: {e}")
        return ""

    def _create_outline_pdf_from_text(self, outline_text,
                                      paper_w_mm, paper_h_mm,
                                      is_landscape) -> str:
        """根据纯文本生成大纲 PDF"""
        factor = UNO_CONST["MM_TO_PT"]
        if is_landscape:
            w_pt, h_pt = max(paper_w_mm, paper_h_mm) * factor, min(paper_w_mm, paper_h_mm) * factor
        else:
            w_pt, h_pt = min(paper_w_mm, paper_h_mm) * factor, max(paper_w_mm, paper_h_mm) * factor

        regular_file = DocumentHelper.get_project_font_path()

        # ---------- ★ 用与上传阶段一致的大纲字符集查询子集缓存 ----------
        if regular_file and outline_text:
            outline_str = self._chars_to_text(outline_text)
            if outline_str:
                regular_file= self._make_subset_fonts(
                    regular_file, outline_str
                )
        # --------------------------------------------------------------
        doc = fitz.open()

        if not regular_file:
            logger.warning("大纲 PDF：无可用中文字体，回退 Helvetica")

        try:
            page = doc.new_page(width=w_pt, height=h_pt)
            y_pos = 72
            line_height = 25
            lines = outline_text.strip().split('\n')

            for line in lines:
                line = line.strip()
                if not line:
                    continue
                if y_pos > h_pt - 94:
                    page = doc.new_page(width=w_pt, height=h_pt)
                    y_pos = 72
                if ':' in line:
                    parts = line.split(':', 1)
                    page_num = parts[0].strip()
                    title = parts[1].strip()
                    text = f"{page_num}- {title}"
                    fontsize = 12
                else:
                    text = line
                    fontsize = 11

                if regular_file:
                    page.insert_text((72, y_pos), text,fontname="CJK-Regular",fontfile=regular_file, fontsize=fontsize)
                else:
                    page.insert_text((72, y_pos), text,fontname="helv", fontsize=fontsize)
                y_pos += line_height

            out_pdf = tempfile.mktemp(suffix="_outline.pdf")
            doc.save(out_pdf, garbage=4, deflate=False)
            return out_pdf
        finally:
            doc.close()

    # ===================== 辅助方法 =====================
    def _export_ppt_to_pdf(self, file_path) -> str:
        """将 PPT 导出为 raw PDF。
        优先使用 PDF 缓存；未命中时 get_or_create_pdf 会
        "用完即关"地加载 doc 转换一次并缓存，LO 内存即刻释放。"""
        return self.lo_service.get_or_create_pdf(file_path)

    def _ensure_metadata_cached(self, file_path, doc=None):
        """
        确保备注和大纲缓存存在。
        若 doc 提供，则直接提取并缓存；否则加载文档提取并缓存。
        """      
        if ppt_metadata_cache.read(file_path) is not None:
            return

        # 需要提取
        if doc is None:
            doc = self.lo_service._load_document_safely(file_path, cache=False)
            if not doc: return
            should_close = True
        else:
            should_close = False

        try:
            notes = self._extract_notes_paras(doc)
            outline = self._extract_outline(doc)
            ppt_metadata_cache.write(file_path, notes, outline)

            # 上传阶段预热字体子集缓存
            try:
                self._warmup_subset_cache(notes, outline)
            except Exception as e:
                logger.warning(f"字体子集缓存预热失败（不影响主流程）: {e}")
        except Exception as e:
            logger.error(f"缓存PPT元数据失败: {e}")
        finally:
            if should_close:
                doc.close(True)

    @staticmethod
    def _cleanup_temp(path):
        """安全删除临时文件"""
        if path and os.path.exists(path):
            try:
                os.unlink(path)
            except:
                pass