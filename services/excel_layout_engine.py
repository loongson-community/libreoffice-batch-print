# This Source Code Form is subject to the terms of the Mozilla Public
# License, v. 2.0. If a copy of the MPL was not distributed with this
# file, You can obtain one at https://mozilla.org/MPL/2.0/.

"""Excel(Calc) 布局引擎：按指定 Sheet / 缩放方式导出 PDF。"""

import contextlib
import copy
import os
import time
import shutil
import tempfile

from utils.lo_env import uno, UnoProp, UnoSize, uno_filter_data
from models.file_model import (
    ExcelPrintMode, ExcelScalingType, PaperOrientations, PrintParams,
)
from log.logger import get_logger

logger = get_logger("ExcelLayoutEngine")


class ExcelLayoutEngine:
    def __init__(self, lo_service):
        """
        Args:
            lo_service: UnoConnectorService 实例，提供 UNO 文档操作能力。
        """
        self.lo_service = lo_service

    # ==================== Sheet 解析 ====================

    @staticmethod
    def resolve_target_sheet(doc, params):
        """根据打印模式解析目标 Sheet。

        Returns:
            (sheet_object, sheet_name)；sheet_object 为 None 表示整本。
        """
        if doc is None:
            return None, None
        sheets = doc.getSheets()
        count = sheets.getCount()
        if count == 0:
            return None, None

        if getattr(params.document_options, "print_mode", ExcelPrintMode.ENTIRE_WORKBOOK) != ExcelPrintMode.ACTIVE_SHEET:
            return None, None

        index = getattr(params.document_options, "sheet_index", 0)
        if index is None or index < 0 or index >= count:
            logger.warning(f"指定的 sheet_index {index} 不存在（共 {count} 个），使用第一个 sheet")
            index = 0
        sheet = sheets.getByIndex(index)
        return sheet, sheet.getName()

    # ==================== 打印设置配置 ====================

    #: 文档级「打印设置指纹」缓存：doc_id → 指纹串。
    #: 仅整本预览路径（`_apply_to_first_visible_sheet`）使用。
    #: 打印走临时副本，指纹没有复用价值，因此不写。
    _settings_fingerprint: dict = {}

    @staticmethod
    def settings_fingerprint(params, target_sheet=None) -> str:
        """生成打印设置指纹（用于判断是否需要重新配置页面样式）。"""
        print_mode = getattr(params.document_options, "print_mode", "")
        parts = [
            str(getattr(params.document_options, "scaling_type", "")),
            str(getattr(params.document_options, "custom_scale_percent", "")),
            str(bool(getattr(params, "orientation", False))),
            str(print_mode),
            str(getattr(params.document_options, "repeat_rows", "")),
            str(getattr(params.document_options, "repeat_cols", "")),
        ]
        if print_mode == ExcelPrintMode.ACTIVE_SHEET:
            parts.append(str(getattr(params.document_options, "sheet_index", "")))
        if target_sheet is not None:
            try:
                parts.append(str(target_sheet.getName()))
            except Exception:
                pass
        return "|".join(parts)

    @classmethod
    def forget_settings(cls, doc):
        """从指纹缓存里移除某文档的记录（文档关闭前调用，防 id 复用污染）。"""
        try:
            cls._settings_fingerprint.pop(cls._doc_key(doc), None)
        except Exception:
            pass

    def configure_excel_print_settings(self, doc, params,
                                       target_sheet=None, for_print=False):
        """配置 Excel 打印设置（页面样式 / 缩放）。

        - 传入 target_sheet：单 Sheet / 显式路径（crop / hide / 打印单Sheet）。
          文档里（或导出范围内）只有这一张表，直接改它当前样式。
        - target_sheet=None 且 for_print=True：**打印整本**，对全部可见
          Sheet 都应用缩放。
        - target_sheet=None 且 for_print=False：**预览整本**，只对首个
          可见 Sheet 应用缩放，其它 Sheet 保持原排版。
        """
        if doc is None:
            return False
        if target_sheet is not None:
            return self._apply_to_explicit_sheet(doc, params, target_sheet)
        if for_print:
            return self._apply_to_all_sheets(doc, params)
        return self._apply_to_first_visible_sheet(doc, params)

    def _apply_to_explicit_sheet(self, doc, params, target_sheet):
        """单 Sheet 路径：直接改目标 Sheet 当前样式。不写指纹。"""
        try:
            try:
                style_name = target_sheet.getPropertyValue("PageStyle")
            except Exception:
                style_name = "Default"
            page_styles = doc.getStyleFamilies().getByName("PageStyles")
            if not page_styles.hasByName(style_name):
                style_name = "Default"
            if not page_styles.hasByName(style_name):
                logger.warning(f"默认页面样式不存在，无法配置: {style_name}")
                return False

            locked = False
            try:
                doc.lockControllers()
                locked = True
            except Exception:
                pass
            try:
                self._apply_page_style(page_styles.getByName(style_name), params)
            finally:
                if locked:
                    doc.unlockControllers()
            return True
        except Exception as e:
            logger.error(f"配置单 Sheet 打印设置失败: {e}", exc_info=True)
            return False

    def _apply_to_all_sheets(self, doc, params):
        """打印整本：对所有可见 Sheet 的样式应用缩放。

        【按样式名去重】多个 Sheet 常共享同一个 PageStyle（如 "Default"），
        同一个样式只需改一次；改一次会让引用它的所有 Sheet 一起重排一次。
        """
        sheets = doc.getSheets()
        page_styles = doc.getStyleFamilies().getByName("PageStyles")

        style_names = []
        seen = set()
        for i in range(sheets.getCount()):
            sheet = sheets.getByIndex(i)
            if not bool(sheet.getPropertyValue("IsVisible")):
                continue
            name = sheet.getPropertyValue("PageStyle")
            if not page_styles.hasByName(name):
                name = "Default"
            if not page_styles.hasByName(name):
                continue
            if name not in seen:
                seen.add(name)
                style_names.append(name)

        if not style_names:
            logger.warning("[打印整本] 未找到可配置的页面样式")
            return False

        locked = False
        try:
            doc.lockControllers()
            locked = True
        except Exception:
            pass
        try:
            applied = 0
            for name in style_names:
                try:
                    self._apply_page_style(page_styles.getByName(name), params)
                    applied += 1
                except Exception as e:
                    logger.warning(f"[打印整本] 样式 {name} 配置失败: {e}")
            logger.info(
                f"[打印整本] 已对 {applied}/{len(style_names)} 个样式应用缩放"
                f"（覆盖所有可见 Sheet）"
            )
            return applied > 0
        finally:
            if locked:
                try:
                    doc.unlockControllers()
                except Exception:
                    pass

    def _apply_to_first_visible_sheet(self, doc, params):
        """预览整本：只配置首个可见 Sheet，用独占样式隔离（写指纹）。"""
        t1 = time.perf_counter()
        try:
            sheets = doc.getSheets()
            if sheets.getCount() == 0:
                return False

            first_sheet = self._first_visible_sheet(doc) or sheets.getByIndex(0)
            target_name = first_sheet.getName()

            fingerprint = self.settings_fingerprint(params, first_sheet)
            doc_key = self._doc_key(doc)
            if self._settings_fingerprint.get(doc_key) == fingerprint:
                return True

            page_styles = doc.getStyleFamilies().getByName("PageStyles")

            locked = False
            try:
                doc.lockControllers()
                locked = True
            except Exception:
                pass
            try:
                style_name = self._ensure_dedicated_style(doc, first_sheet, page_styles)
                if not page_styles.hasByName(style_name):
                    logger.warning(f"页面样式不存在: {style_name}")
                    return False
                self._apply_page_style(page_styles.getByName(style_name), params)
            finally:
                if locked:
                    doc.unlockControllers()

            self._settings_fingerprint[doc_key] = fingerprint
            logger.info(
                f"[configure] 耗时 {time.perf_counter() - t1:.3f}s, "
                f"样式={style_name}, Sheet={target_name}（预览整本，仅首个Sheet被缩放）"
            )
            return True
        except Exception as e:
            logger.error(f"配置预览整本设置失败: {e}", exc_info=True)
            return False

    # ---------- 目标 Sheet / 专属样式 ----------

    #: 专属页面样式名前缀。整本预览时给「首个 Sheet」复制一份独占样式，
    #: 只在这份样式上应用缩放，从而不污染共享同一 PageStyle 的其它 Sheet。
    _DEDICATED_STYLE_NAME = "LBP_Dedicated_Preview_Style"

    @staticmethod
    def _first_visible_sheet(doc):
        """取整本工作簿中第一个可见 Sheet（隐藏 Sheet 不参与分页/导出）。"""
        idx = ExcelLayoutEngine._first_visible_sheet_index(doc)
        if idx < 0:
            return None
        try:
            return doc.getSheets().getByIndex(idx)
        except Exception:
            return None

    @staticmethod
    def _first_visible_sheet_index(doc) -> int:
        """第一个可见 Sheet 的下标。找不到时返回 -1。"""
        try:
            sheets = doc.getSheets()
            for i in range(sheets.getCount()):
                sheet = sheets.getByIndex(i)
                try:
                    if not bool(sheet.getPropertyValue("IsVisible")):
                        continue
                except Exception:
                    pass
                return i
        except Exception:
            pass
        return -1

    def _ensure_dedicated_style(self, doc, sheet, page_styles):
        """确保目标 Sheet 使用一个独占的 PageStyle，返回样式名。

        仅整本预览路径使用（单 Sheet 路径不需要隔离）。样式名带上 Sheet 名，
        避免不同 Sheet 共用同一"专属"样式。
        """
        try:
            base = sheet.getPropertyValue("PageStyle")
        except Exception:
            base = ""
        if not base or not page_styles.hasByName(base):
            base = "Default" if page_styles.hasByName("Default") else ""

        try:
            sheet_name = sheet.getName()
        except Exception:
            sheet_name = "unknown"
        name = f"{self._DEDICATED_STYLE_NAME}_{sheet_name}"

        # 已存在：只确认 Sheet 指向它即可
        if page_styles.hasByName(name):
            if base != name:
                try:
                    sheet.setPropertyValue("PageStyle", name)
                except Exception as e:
                    logger.debug(f"切换 Sheet 到专属样式失败: {e}")
            return name

        try:
            style = doc.createInstance("com.sun.star.style.PageStyle")
            if base:  # base 为空表示连 Default 都不存在，建空样式即可
                src = page_styles.getByName(base)
                for p in src.getPropertySetInfo().getProperties():
                    if p.Attributes & 1:  # READONLY
                        continue
                    try:
                        style.setPropertyValue(p.Name, src.getPropertyValue(p.Name))
                    except Exception:
                        pass
            page_styles.insertByName(name, style)
            sheet.setPropertyValue("PageStyle", name)
            logger.debug(f"已建立专属样式 {name}（复制自 {base or '空'}）")
            return name
        except Exception as e:
            logger.warning(f"建立专属样式失败，退回 {base or '默认'}: {e}")
            return base or "Default"

    @staticmethod
    def _doc_key(doc) -> str:
        """文档对象标识（用于指纹缓存的 key）。"""
        return str(id(doc))

    def _apply_page_style(self, page_style, params):
        """应用单个工作表的打印设置。
        """
        is_landscape = (params.orientation==PaperOrientations.LANDSCAPE)

        # 纸张尺寸：仅在方向与当前宽高比冲突时才需要交换
        try:
            current_size = page_style.getPropertyValue("Size")
            need_swap = (
                (is_landscape and current_size.Width < current_size.Height)
                or (not is_landscape and current_size.Width > current_size.Height)
            )
            if need_swap:
                page_style.setPropertyValue(
                    "Size", UnoSize(current_size.Height, current_size.Width))
        except Exception as e:
            logger.warning(f"设置纸张尺寸失败: {e}")

        scaling_type = getattr(params.document_options, "scaling_type",
                               ExcelScalingType.NORMAL_SIZE)

        if scaling_type == ExcelScalingType.CUSTOM_SCALING:
            targets = (0, 0, 0, int(getattr(params.document_options, "custom_scale_percent", 100)))
        elif scaling_type == ExcelScalingType.FIT_ALL_COLUMNS_ON_ONE_PAGE:
            targets = (0, 1, 0, None)
        elif scaling_type == ExcelScalingType.FIT_ALL_ROWS_ON_ONE_PAGE:
            targets = (0, 0, 1, None)
        elif scaling_type == ExcelScalingType.FIT_SHEET_ON_ONE_PAGE:
            targets = (1, 0, 0, None)
        else:
            targets = (0, 0, 0, 100)

        try:
            stp, stpx, stpy, pscale = targets
            for prop, val in (("ScaleToPages", stp),
                              ("ScaleToPagesX", stpx),
                              ("ScaleToPagesY", stpy)):
                self._set_if_differs(page_style, prop, val)
            if pscale is not None:
                self._set_if_differs(page_style, "PageScale", pscale)
        except Exception as e:
            logger.warning(f"设置缩放失败: {e}")

    @staticmethod
    def _set_if_differs(page_style, prop, value):
        """值不同才写；读失败则直接写（保守）。"""
        try:
            current = page_style.getPropertyValue(prop)
        except Exception:
            current = None
        if current is None:
            page_style.setPropertyValue(prop, value)
            return
        try:
            same = (int(current) == int(value))
        except (TypeError, ValueError):
            same = (current == value)
        if not same:
            page_style.setPropertyValue(prop, value)

    # ==================== 打印导出 ====================

    def generate_layout_pdf(self, file_path: str, params: PrintParams):
        """打印用：将 Excel 文档按参数导出为 PDF。

        - ACTIVE_SHEET：只导出指定 Sheet（其它 Sheet 隐藏后不导出）；
        - ENTIRE_WORKBOOK：全部可见 Sheet 都应用缩放后整本导出。

        Args:
            file_path: Excel 文件路径
            params: 统一打印参数（PrintParams）

        Returns:
            导出的 PDF 临时文件路径，失败返回 None
        """

        t1 = time.perf_counter()
        try:
            with self._writable_copy(file_path) as work_doc:
                target_sheet, target_name = self.resolve_target_sheet(work_doc, params)
                if target_sheet is not None:
                    # 单 Sheet：隐藏其它 Sheet（不可见 Sheet 不参与 PDF 导出）
                    self._hide_other_sheets(work_doc.getSheets(), target_sheet)
                    if not self.configure_excel_print_settings(work_doc, params, target_sheet=target_sheet):
                        logger.warning("单 Sheet 打印参数配置失败，仍尝试导出")
                    sheet_label = target_name
                else:
                    # 整本：所有可见 Sheet 都应用缩放
                    if not self.configure_excel_print_settings(work_doc, params, for_print=True):
                        logger.warning("整本打印参数配置失败，仍尝试导出")
                    sheet_label = "全部工作簿"

                pdf_path = self._export_to_new_pdf(work_doc)

            if pdf_path:
                logger.info(
                    f"Excel 打印导出完成: {os.path.basename(file_path)} "
                    f"目标={sheet_label} 耗时 {time.perf_counter() - t1:.3f}s"
                )
            return pdf_path

        except Exception as e:
            logger.error(f"导出 Excel 为 PDF 失败: {e}", exc_info=True)
            return None

    @contextlib.contextmanager
    def _writable_copy(self, file_path):
        """以可写方式打开临时副本，退出时自动关闭并删除副本。"""
        copy_path = None
        work_doc = None
        try:
            copy_path = self._make_work_copy(file_path)
            if not copy_path:
                raise RuntimeError("创建 Excel 临时工作副本失败")
            work_doc = self._load_writable(copy_path)
            if not work_doc:
                raise RuntimeError("加载 Excel 临时副本失败")
            yield work_doc
        finally:
            if work_doc is not None:
                work_doc.close(True)
            if copy_path and os.path.exists(copy_path):
                os.unlink(copy_path)

    @staticmethod
    def _hide_other_sheets(sheets, target):
        """隐藏除 target 外的所有 Sheet（按名字比对，避免对象身份差异）。"""
        try:
            target_name = target.getName()
        except Exception:
            return
        for i in range(sheets.getCount()):
            s = sheets.getByIndex(i)
            try:
                if s.getName() == target_name:
                    continue
                s.IsVisible = False
            except Exception:
                continue

    @staticmethod
    def _make_work_copy(file_path):
        """复制源文件为临时工作副本，返回副本路径。"""
        try:
            ext = os.path.splitext(file_path)[1] or ".xlsx"
            fd, copy_path = tempfile.mkstemp(prefix="lo_xlsx_", suffix=ext)
            os.close(fd)
            shutil.copyfile(file_path, copy_path)
            return copy_path
        except Exception as e:
            logger.error(f"复制 Excel 文件失败: {e}")
            return None

    def _load_writable(self, path):
        """以可写方式加载文档（不隐藏，以便设置 Sheet 可见性）。"""
        try:
            url = uno.systemPathToFileUrl(os.path.abspath(path))
            props = (UnoProp(Name="Hidden", Value=True),)
            return self.lo_service.desktop.loadComponentFromURL(url, "_blank", 0, props)
        except Exception as e:
            logger.error(f"以可写方式加载文档失败: {e}")
            return None

    @staticmethod
    def _new_tmp_pdf():
        fd, output_pdf_path = tempfile.mkstemp(suffix=".pdf")
        os.close(fd)
        return output_pdf_path

    def _export_to_new_pdf(self, doc, page_range: str = "", sheet=None):
        """新建临时 PDF + storeToURL；失败时清理临时文件。"""
        tmp_path = self._new_tmp_pdf()
        try:
            self._store_pdf(doc, tmp_path, page_range=page_range, sheet=sheet)
        except Exception:
            os.unlink(tmp_path)
        return tmp_path

    def _store_pdf(self, doc, out_path, page_range: str = "", sheet=None):
        """调用 storeToURL 导出 PDF。

        Args:
            doc: 已打开的 UNO 文档
            out_path: 输出 PDF 路径
            page_range: 1-based 页码范围（如 "1-3"）。为空则导出全部页。
            sheet: 可选的 UNO Sheet 对象。传入时导出范围限定为该 Sheet。
        """
        filter_data = [
            UnoProp(Name="UseTaggedPDF", Value=False),
            UnoProp(Name="ExportBookmarks", Value=False),
        ]
        if page_range:
            filter_data.append(UnoProp(Name="PageRange", Value=page_range))
        if sheet is not None:
            # Selection 的值是 XInterface，必须用 uno.Any 显式定接口类型，
            # 否则 pyuno 无法转换，整个过滤器数据会被静默丢弃。
            filter_data.append(UnoProp(
                Name="Selection",
                Value=uno.Any("com.sun.star.sheet.XSpreadsheet", sheet)))

        props = (
            UnoProp(Name="FilterName", Value="calc_pdf_Export"),
            UnoProp(Name="FilterData", Value=uno_filter_data(filter_data)),
        )
        out_url = uno.systemPathToFileUrl(os.path.abspath(out_path))
        doc.storeToURL(out_url, props)

    # ==================== 预览用：按需导出 ====================

    def export_page_range(self, doc, page_range: str, sheet=None) -> str:
        """只导出指定页范围的 PDF（仅供预览使用）。

        Args:
            doc: 已打开的 UNO 文档
            page_range: 1-based 页码范围，如 "1" / "1-3"
            sheet: 可选的 UNO Sheet 对象。传入时导出范围限定为该 Sheet。

        Returns:
            导出的 PDF 临时文件路径，失败返回 None
        """
        t1 = time.perf_counter()
        try:
            tmp_path = self._export_to_new_pdf(
                doc, page_range=page_range, sheet=sheet)
            logger.debug(
                f"按需导出 PageRange={page_range}"
                f"{' + Selection' if sheet is not None else ''}: "
                f"{time.perf_counter() - t1:.3f}s"
            )
            return tmp_path
        except Exception as e:
            logger.error(f"按需导出 PDF 失败 (PageRange={page_range}): {e}",
                         exc_info=True)
            return None

    @staticmethod
    def count_pages(doc, sheet_index: int = -1) -> int:
        """用 XRenderable.getRendererCount 统计页数（不导出 PDF）。

        Args:
            doc: 已打开的 UNO 文档
            sheet_index: >=0 时只统计该 Sheet 的页数；-1 表示整本

        Returns:
            页数；失败返回 0
        """
        try:
            xr = doc.queryInterface(
                uno.getTypeByName("com.sun.star.view.XRenderable")
            )
            if xr is None:
                return 0
            if sheet_index is not None and sheet_index >= 0:
                sheets = doc.getSheets()
                if sheet_index >= sheets.getCount():
                    return 0
                selection = sheets.getByIndex(sheet_index)
            else:
                selection = doc
            # 第二个参数必须是文档/Sheet 本身，否则 FillRenderMarkData
            return int(xr.getRendererCount(selection, ()))
        except Exception as e:
            logger.debug(f"统计页数失败: {e}")
            return 0