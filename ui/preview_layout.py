# This Source Code Form is subject to the terms of the Mozilla Public
# License, v. 2.0. If a copy of the MPL was not distributed with this
# file, You can obtain one at https://mozilla.org/MPL/2.0/.
"""预览排版的公共基类。

【为什么要抽这一层】
预览有两条数据源：

- **PDF 路径**：文档先导出成 PDF，再用 fitz 逐页渲染；
- **Excel 按需导出路径**：向 Calc 只申请「当前需要的页」，
  单独导出成 PDF 再渲染（见 services/excel_paged_preview.py），
  大文件时省掉整本导出。

两者的排版逻辑（单页 / N-up 拼版 / 小册子、自动旋转判定、
边框绘制）完全一致，只有「怎么拿到第 i 页的图像」不同。
把排版逻辑抽到基类，数据源只负责实现 `_load_page_image()`，
新增数据源就不用复制一遍几百行的排版代码。

【基类契约】
子类必须实现：
    _load_page_image(index) -> (QImage, width_mm, height_mm)
        返回第 index 个**输入页**的图像及其物理尺寸（毫米）。
        尺寸用于按实际纸张比例缩放，图像本身应尽量接近最终分辨率。
    可选覆盖：
        _page_size_mm(index) -> (width_mm, height_mm)
            只需物理尺寸时用它替代渲染（自动旋转判定用得上）。
"""

import math
from typing import Any, Dict, List, Optional, Tuple

from PySide6.QtCore import QLineF, QSize, Qt
from PySide6.QtGui import QImage, QPainter, QPen

from models.file_model import (
    BookletDirection, LayoutMode, PaperOrientations, ScalingMode, PrintParams,
)
from services.create_nup_pdf import (
    _adjust_layout_for_rotation, _calculate_positions as _calculate_nup_positions,
)
from utils.paper_utils import PaperSizeHelper

#: 毫米 -> 预览像素的换算系数。
#: 预览画布宽度固定为 REF_A4_WIDTH_PX 像素（对应 A4 的 210mm），
#: 所以所有物理尺寸都按这个系数折算成预览像素。
#:
#: 预览画布宽度（对应 A4 的 210mm）。
#: Linux 版保持 300，与既有界面观感一致（不引入 Windows 版的观感调整）。
REF_A4_WIDTH_PX = 300
SCALE_FACTOR = REF_A4_WIDTH_PX / 210.0

#: 预览栅格化目标宽度（像素）。
#: 源图渲染到这个宽度，保证缩放到画布尺寸时不失真。
#: PDF 路径与 Excel 按需导出路径共用此常量。
PREVIEW_TARGET_WIDTH_PX = 1100

#: 预览画布的最大像素尺寸（Linux 版既有观感参数）。
#: 超过上限时按比例缩小，避免大纸张（如 A0/A1）撑爆画布。
#: PaperViewport 与排版基类必须使用同一套换算，否则 N-up 会溢出。
MAX_PREVIEW_W = 600
MAX_PREVIEW_H = 800


def _compute_display_size(w_mm: float, h_mm: float) -> Tuple[int, int]:
    """把物理尺寸（毫米）折算成预览像素尺寸（含 MAX 上限）。"""
    width_px = int(w_mm * SCALE_FACTOR)
    height_px = int(h_mm * SCALE_FACTOR)
    if width_px > MAX_PREVIEW_W or height_px > MAX_PREVIEW_H:
        ratio = min(MAX_PREVIEW_W / width_px, MAX_PREVIEW_H / height_px)
        width_px = int(width_px * ratio)
        height_px = int(height_px * ratio)
    return width_px, height_px


def get_standard_preview_size(paper_name: str, is_landscape: bool = False) -> QSize:
    """根据纸张类型和方向，返回其在预览中的标准像素尺寸（含 MAX 限制）。"""
    paper_item = PaperSizeHelper.get_raw_data_by_display_name(paper_name)
    w_mm, h_mm = paper_item["width"], paper_item["height"]
    if is_landscape:
        w_mm, h_mm = h_mm, w_mm
    w, h = _compute_display_size(w_mm, h_mm)
    return QSize(w, h)


def _add_line_segment(line_dict, pos, start, end, tolerance):
    """线段合并。修复页面间距极小时线段未正确连接的问题。"""
    if start > end:
        start, end = end, start

    best_match_key = None
    best_merge_type = None

    for key in line_dict:
        k_pos, k_start, k_end = key
        if abs(k_pos - pos) > tolerance:
            continue

        # A: 完全包含 -> 忽略新线
        if start >= k_start and end <= k_end:
            return
        # B: 覆盖旧线
        if start <= k_start and end >= k_end:
            best_match_key, best_merge_type = key, "cover"
            break
        # C: 尾接头
        if abs(k_end - start) <= tolerance * 2:
            best_match_key, best_merge_type = key, "connect_tail_head"
            break
        # D: 头接头
        if abs(end - k_start) <= tolerance * 2:
            best_match_key, best_merge_type = key, "connect_head_tail"
            break
        # E: 向左延伸
        if start < k_start and abs(end - k_end) <= tolerance:
            best_match_key, best_merge_type = key, "extend_left"
            break
        # F: 向右延伸
        if end > k_end and abs(start - k_start) <= tolerance:
            best_match_key, best_merge_type = key, "extend_right"
            break

    if best_match_key:
        k_pos, k_start, k_end = best_match_key
        if best_merge_type == "cover":
            new_start, new_end = start, end
        elif best_merge_type == "connect_tail_head":
            new_start, new_end = k_start, end
        elif best_merge_type == "connect_head_tail":
            new_start, new_end = start, k_end
        elif best_merge_type == "extend_left":
            new_start, new_end = start, k_end
        else:  # extend_right
            new_start, new_end = k_start, end

        line_dict[(pos, new_start, new_end)] = True
        del line_dict[best_match_key]
    else:
        line_dict[(pos, start, end)] = True


class PreviewLayoutBase:
    """预览排版基类：负责页数计算、几何布局与各模式的绘制。

    子类提供 `_load_page_image()`；本类负责其余全部排版工作。
    """

    def __init__(self, params: PrintParams):
        self.params = params
        self.mode = params.layout_mode
        self.scaling_mode = params.scaling_mode
        self.total_input = 0
        self.output_count = 0
        self.container_w = 0
        self.container_h = 0
        self.target_paper_name = ""
        self.target_orientation = None

    # ==================== 准备阶段 ====================

    def _setup_layout(self, total_input: int):
        """按输入页数计算输出页数与画布尺寸。

        Args:
            total_input: 输入页总数（已应用页面范围过滤）
        """
        self.total_input = total_input

        target_paper_name = self.params.paper_size
        target_orientation = self.params.orientation
        qsize = get_standard_preview_size(
            target_paper_name,
            target_orientation == PaperOrientations.LANDSCAPE,
        )
        self.container_w = qsize.width()
        self.container_h = qsize.height()
        self.target_paper_name = target_paper_name
        self.target_orientation = target_orientation

        if self.mode == LayoutMode.PAGE_SCALE:
            self.output_count = self.total_input
        elif self.mode == LayoutMode.N_UP:
            self._prepare_nup_geometry()
            self.output_count = (
                math.ceil(self.total_input / self.per_sheet) if self.total_input else 0
            )
        elif self.mode == LayoutMode.BOOKLET:
            self.padded = ((self.total_input + 3) // 4) * 4 if self.total_input else 0
            self.output_count = self.padded // 2
            self.booklet_direction = self.params.booklet.direction
        else:
            self.output_count = 0

    def _prepare_nup_geometry(self):
        nup = self.params.n_up_layout
        self.nup_rows = max(1, nup.rows)
        self.nup_cols = max(1, nup.cols)
        self.per_sheet = self.nup_rows * self.nup_cols
        self.nup_draw_border = nup.draw_border
        nup_dir = nup.direction

        self.effective_rows = self.nup_rows
        self.effective_cols = self.nup_cols
        self.layout_order = nup_dir
        self.rotate_pages_for_auto = False

        # 自动旋转判定做一次：把首屏的宽高比与目标纸张比对
        if self.total_input > 0 and self.target_orientation == PaperOrientations.AUTO:
            # 只需要物理尺寸，不需要真的把首页渲染出来——
            # 按需导出的数据源渲染一页要 0.1s+，这里能省则省。
            src_w_mm, src_h_mm = self._page_size_mm(0)
            page_ar = src_w_mm / src_h_mm if src_h_mm > 0 else 1.0
            grid_ar = round((self.nup_cols * page_ar) / self.nup_rows, 3)
            paper_item = PaperSizeHelper.get_raw_data_by_display_name(
                self.target_paper_name
            )
            paper_ar = round(paper_item["width"] / paper_item["height"], 3)

            if grid_ar > paper_ar:
                self.rotate_pages_for_auto = True
                self.effective_rows, self.effective_cols = self.nup_cols, self.nup_rows
                self.layout_order = _adjust_layout_for_rotation(nup_dir)

        self.cell_width = self.container_w / self.effective_cols
        self.cell_height = self.container_h / self.effective_rows

    def _page_size_mm(self, index: int) -> Tuple[float, float]:
        """取第 index 个输入页的物理尺寸（毫米）。

        默认实现通过渲染该页得到尺寸；子类若能廉价地拿到尺寸
        （如按需导出引擎知道页面样式），应覆盖本方法。
        """
        _, src_w_mm, src_h_mm = self._load_page_image(index)
        return src_w_mm, src_h_mm

    # ==================== 渲染阶段 ====================

    def render_output_page(self, index: int) -> QImage:
        """渲染第 index 个输出页，返回 QImage。"""
        if index < 0 or index >= self.output_count:
            raise IndexError(f"output index {index} out of range [0, {self.output_count})")
        if self.mode == LayoutMode.PAGE_SCALE:
            
            return self._render_single(index)
        if self.mode == LayoutMode.N_UP:
            return self._render_nup(index)
        if self.mode == LayoutMode.BOOKLET:
            return self._render_booklet_side(index)
        raise ValueError(f"unknown layout mode: {self.mode}")

    def _load_page_image(self, index: int) -> Tuple[QImage, float, float]:
        """取第 index 个输入页的图像与物理尺寸（毫米）。子类必须实现。"""
        raise NotImplementedError

    def source_pages_for_output(self, index: int) -> List[int]:
        """列出渲染该输出页所需的**输入页**（filtered index 列表）。

        用于「按需导出」型数据源：一次性把这几页导出来，
        比逐页导出（每次都要走一遍 UNO 导出）快得多。

        Returns:
            输入页索引列表；空列表表示该输出页是空白占位。
        """
        if index < 0 or index >= self.output_count:
            return []

        if self.mode == LayoutMode.PAGE_SCALE:
            return [index] if index < self.total_input else []

        if self.mode == LayoutMode.N_UP:
            start = index * self.per_sheet
            end = min(start + self.per_sheet, self.total_input)
            return list(range(start, end)) if end > start else []

        if self.mode == LayoutMode.BOOKLET:
            sheet_num = index // 2
            is_front = (index % 2 == 0)
            i = sheet_num * 4
            pages_needed = self.padded

            if self.booklet_direction == BookletDirection.LEFT_TO_RIGHT:
                front_left, front_right = pages_needed - i - 1, i
                back_left, back_right = i + 1, pages_needed - i - 2
            else:
                front_left, front_right = i, pages_needed - i - 1
                back_left, back_right = pages_needed - i - 2, i + 1

            left, right = ((front_left, front_right) if is_front
                           else (back_left, back_right))
            out = []
            for p in (left, right):
                if 0 <= p < self.total_input:
                    out.append(p)
            return out

        return []

    def _render_single(self, index: int) -> QImage:
        src_img, src_w_mm, src_h_mm = self._load_page_image(index)

        if self.scaling_mode == ScalingMode.FIT_TO_PRINTABLE:
            src_w_px = src_w_mm * SCALE_FACTOR
            src_h_px = src_h_mm * SCALE_FACTOR
            scale = min(self.container_w / src_w_px, self.container_h / src_h_px)
            final_w = int(src_w_px * scale)
            final_h = int(src_h_px * scale)
        else:
            final_w = int(src_w_mm * SCALE_FACTOR)
            final_h = int(src_h_mm * SCALE_FACTOR)

        return src_img.scaled(final_w, final_h, Qt.KeepAspectRatio, Qt.SmoothTransformation)

    def _render_nup(self, output_index: int) -> QImage:
        start = output_index * self.per_sheet
        end = min(start + self.per_sheet, self.total_input)
        num_in_group = end - start

        composite = QImage(self.container_w, self.container_h, QImage.Format_RGB888)
        composite.fill(Qt.white)
        if num_in_group <= 0:
            return composite

        painter = QPainter(composite)
        try:
            positions = _calculate_nup_positions(
                num_in_group, self.effective_rows, self.effective_cols,
                self.layout_order, self.cell_width, self.cell_height,
            )
            h_lines: Dict[Any, bool] = {}
            v_lines: Dict[Any, bool] = {}
            page_rects: List[Tuple[int, int, int, int]] = []

            for i in range(num_in_group):
                src_idx = start + i
                cell_x, cell_y = positions[i]
                src_img, src_w_mm, src_h_mm = self._load_page_image(src_idx)

                if self.rotate_pages_for_auto:
                    display_w = src_h_mm * SCALE_FACTOR
                    display_h = src_w_mm * SCALE_FACTOR
                else:
                    display_w = src_w_mm * SCALE_FACTOR
                    display_h = src_h_mm * SCALE_FACTOR

                scale = min(self.cell_width / display_w, self.cell_height / display_h)
                scaled_w = int(display_w * scale)
                scaled_h = int(display_h * scale)
                draw_x = int(cell_x + (self.cell_width - scaled_w) // 2)
                draw_y = int(cell_y + (self.cell_height - scaled_h) // 2)

                if self.rotate_pages_for_auto:
                    transform = painter.transform()
                    painter.translate(draw_x + scaled_w // 2, draw_y + scaled_h // 2)
                    painter.rotate(-90)
                    rotated = src_img.scaled(
                        int(scaled_h), int(scaled_w),
                        Qt.KeepAspectRatio, Qt.SmoothTransformation,
                    )
                    painter.drawImage(int(-scaled_h // 2), int(-scaled_w // 2), rotated)
                    painter.setTransform(transform)
                else:
                    scaled_img = src_img.scaled(
                        int(scaled_w), int(scaled_h),
                        Qt.KeepAspectRatio, Qt.SmoothTransformation,
                    )
                    painter.drawImage(draw_x, draw_y, scaled_img)

                page_rects.append((draw_x, draw_y, scaled_w, scaled_h))

            if self.nup_draw_border:
                self._draw_nup_borders(painter, page_rects, h_lines, v_lines)
        finally:
            painter.end()

        return composite

    def _draw_nup_borders(self, painter, page_rects, h_lines, v_lines):
        """绘制 N-up 拼版的合并边框。"""
        tolerance = 1.0
        for rx, ry, rw, rh in page_rects:
            _add_line_segment(h_lines, ry, rx, rx + rw, tolerance)
            _add_line_segment(h_lines, ry + rh, rx, rx + rw, tolerance)
            _add_line_segment(v_lines, rx, ry, ry + rh, tolerance)
            _add_line_segment(v_lines, rx + rw, ry, ry + rh, tolerance)

        pen = QPen(Qt.black)
        pen.setWidthF(1.0)
        pen.setCosmetic(True)
        painter.setPen(pen)

        max_x = self.container_w - 1
        max_y = self.container_h - 1
        for y, x1, x2 in h_lines.keys():
            painter.drawLine(QLineF(
                min(x1, max_x), min(y + 0.5, max_y),
                min(x2, max_x), min(y + 0.5, max_y),
            ))
        for x, y1, y2 in v_lines.keys():
            painter.drawLine(QLineF(
                min(x + 0.5, max_x), min(y1, max_y),
                min(x + 0.5, max_x), min(y2, max_y),
            ))

    def _render_booklet_side(self, output_index: int) -> QImage:
        sheet_num = output_index // 2
        is_front = (output_index % 2 == 0)
        i = sheet_num * 4
        pages_needed = self.padded

        if self.booklet_direction == BookletDirection.LEFT_TO_RIGHT:
            front_left, front_right = pages_needed - i - 1, i
            back_left, back_right = i + 1, pages_needed - i - 2
        else:
            front_left, front_right = i, pages_needed - i - 1
            back_left, back_right = pages_needed - i - 2, i + 1

        left_idx, right_idx = (front_left, front_right) if is_front else (back_left, back_right)

        result = QImage(self.container_w, self.container_h, QImage.Format_RGB888)
        result.fill(Qt.white)
        painter = QPainter(result)
        try:
            half_width = self.container_w / 2
            self._draw_booklet_half(painter, left_idx, 0, half_width, self.container_h)
            self._draw_booklet_half(painter, right_idx, half_width, half_width, self.container_h)
        finally:
            painter.end()
        return result

    def _draw_booklet_half(self, painter: QPainter, page_idx: int,
                           offset_x: float, available_width: float,
                           container_height: float):
        if 0 <= page_idx < self.total_input:
            src_img, src_w_mm, src_h_mm = self._load_page_image(page_idx)
        else:
            # 空白占位页
            src_img = QImage(1, 1, QImage.Format_RGB888)
            src_img.fill(Qt.white)
            src_w_mm, src_h_mm = self._blank_page_size_mm()

        display_w = src_w_mm * SCALE_FACTOR
        display_h = src_h_mm * SCALE_FACTOR
        scale = min(available_width / display_w, container_height / display_h)
        scaled_w = int(display_w * scale)
        scaled_h = int(display_h * scale)
        draw_x = int(offset_x + (available_width - scaled_w) // 2)
        draw_y = int((container_height - scaled_h) // 2)

        painter.drawImage(
            draw_x, draw_y,
            src_img.scaled(scaled_w, scaled_h, Qt.KeepAspectRatio, Qt.SmoothTransformation),
        )

    def _blank_page_size_mm(self) -> Tuple[float, float]:
        """空白占位页的物理尺寸（毫米）。子类可覆盖。"""
        return (210.0, 297.0)

    # ==================== 生命周期 ====================

    def close(self):
        """释放资源。子类可覆盖以清理自有资源。"""
