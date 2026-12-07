# This Source Code Form is subject to the terms of the Mozilla Public
# License, v. 2.0. If a copy of the MPL was not distributed with this
# file, You can obtain one at https://mozilla.org/MPL/2.0/.
"""Excel 工作簿的「zip 级裁剪」——把多 Sheet 工作簿拆成单 Sheet 文件。"""

import os
import re
import shutil
import tempfile
import zipfile
from typing import List, Optional, Tuple

from log.logger import get_logger

logger = get_logger("ExcelSheetCrop")


# ---------------------------------------------------------------- 正则片段

_SHEET_ENTRY_RE = re.compile(
    r'<sheet\b[^>]*?/>')
_SHEET_ATTR_RE = re.compile(
    r'<sheet\b(?P<attrs>[^>]*?)/>')
_ATTR_RID_RE = re.compile(r'r:id="(?P<rid>[^"]+)"')
_ATTR_NAME_RE = re.compile(r'name="(?P<name>[^"]*)"')
_ATTR_STATE_RE = re.compile(r'state="(?P<state>[^"]*)"')
_ATTR_SHEETID_RE = re.compile(r'sheetId="(?P<sid>[^"]*)"')

_REL_ENTRY_RE = re.compile(r'<Relationship\b[^>]*?/>')
_REL_ID_RE = re.compile(r'Id="(?P<rid>[^"]+)"')
_REL_TARGET_RE = re.compile(r'Target="(?P<target>[^"]+)"')
_REL_TYPE_RE = re.compile(r'Type="(?P<type>[^"]+)"')

_OVERRIDE_RE = re.compile(r'<Override\b[^>]*?/>')
_OVERRIDE_PART_RE = re.compile(r'PartName="(?P<pn>[^"]+)"')

_DEFINED_NAMES_RE = re.compile(r'<definedNames>(?P<body>.*?)</definedNames>',
                               re.DOTALL)
#: 单个 definedName 元素。
#: 必须匹配**整个元素**（含标签体），否则形如
#: ``<definedName name="_xlnm.Print_Area" localSheetId="1">Sheet2!$A$1:$B$9</definedName>``
#: 的打印区域会被替换成一个空标签 —— 打印区域就此失效。
#: 兼容自闭合写法 ``<definedName .../>``。
_DEFINED_NAME_RE = re.compile(
    r'<definedName\b(?P<attrs>[^>]*?)(?:/>|>(?P<body>.*?)</definedName>)',
    re.DOTALL)
_DN_LOCALSHEETID_RE = re.compile(r'localSheetId="(?P<idx>\d+)"')

_SHEET_TYPE_REL = "worksheet"


# ---------------------------------------------------------------- 数据结构

class SheetInfo:
    """工作簿中的一个 Sheet。"""

    __slots__ = ("index", "name", "rid", "part_name", "state")

    def __init__(self, index: int, name: str, rid: str,
                 part_name: str, state: str):
        self.index = index
        self.name = name
        self.rid = rid
        self.part_name = part_name
        self.state = state

    @property
    def is_visible(self) -> bool:
        return self.state in ("", "visible")

    def __repr__(self) -> str:
        return f"<SheetInfo #{self.index} {self.name!r}>"


def list_sheets(xlsx_path: str) -> List[SheetInfo]:
    """读取工作簿的 Sheet 列表（只解析 workbook.xml，不解压数据）。

    Args:
        xlsx_path: .xlsx 文件路径

    Returns:
        SheetInfo 列表；解析失败返回空列表
    """
    try:
        with zipfile.ZipFile(xlsx_path) as zf:
            try:
                wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
            except KeyError:
                return []
            rels_xml = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    except (OSError, zipfile.BadZipFile) as e:
        logger.warning(f"读取工作簿失败: {e}")
        return []

    rid_to_target = _parse_rels(rels_xml)
    sheets: List[SheetInfo] = []
    for entry in _SHEET_ENTRY_RE.finditer(wb_xml):
        attrs = entry.group(0)
        m_rid = _ATTR_RID_RE.search(attrs)
        if not m_rid:
            continue
        rid = m_rid.group("rid")
        target = rid_to_target.get(rid)
        if not target:
            continue
        part = _normalize_part(target)
        m_name = _ATTR_NAME_RE.search(attrs)
        m_state = _ATTR_STATE_RE.search(attrs)
        sheets.append(SheetInfo(
            index=len(sheets),
            name=m_name.group("name") if m_name else f"Sheet{len(sheets)+1}",
            rid=rid,
            part_name=part,
            state=m_state.group("state") if m_state else "",
        ))
    return sheets


def first_visible_sheet_index(xlsx_path: str) -> int:
    """返回第一个**可见** Sheet 的下标；没有可见 Sheet 返回 -1。"""
    try:
        sheets = list_sheets(xlsx_path)
    except Exception:
        return -1
    for s in sheets:
        if s.is_visible:
            print("first visible sheet index:",s.index)
            return s.index
    return -1


def _parse_rels(rels_xml: str) -> dict:
    """rels XML → {rId: 部件路径}（只取 worksheet 类型之外的都保留映射）。"""
    out = {}
    for m in _REL_ENTRY_RE.finditer(rels_xml):
        frag = m.group(0)
        rid = _REL_ID_RE.search(frag)
        target = _REL_TARGET_RE.search(frag)
        if not rid or not target:
            continue
        out[rid.group("rid")] = target.group("target")
    return out


def _normalize_part(target: str) -> str:
    """把 rels 里的 Target 规范化成 zip 内的部件名（xl/...）。"""
    t = target.replace("\\", "/")
    if t.startswith("/"):
        return t.lstrip("/")
    if t.startswith("../"):
        return t[3:]
    if t.startswith("xl/"):
        return t
    return "xl/" + t


# ---------------------------------------------------------------- 裁剪

def crop_to_single_sheet(xlsx_path: str, sheet_index: int,
                         dest_path: Optional[str] = None) -> Optional[str]:
    """把工作簿裁剪成只含指定 Sheet 的新 xlsx 文件。

    Args:
        xlsx_path: 源 .xlsx 路径
        sheet_index: 目标 Sheet 在工作簿中的序号（0-based）
        dest_path: 输出路径；None 则在临时目录生成

    Returns:
        输出文件路径；失败返回 None（调用方应回退到原路径）
    """
    try:
        sheets = list_sheets(xlsx_path)
        if not sheets or sheet_index < 0 or sheet_index >= len(sheets):
            logger.warning(f"裁剪失败: sheet_index {sheet_index} 越界")
            return None
        keep = sheets[sheet_index]
        if len(sheets) == 1:
            # 只有一个 Sheet，裁剪没有意义，直接复制
            return _copy_file(xlsx_path, dest_path)

        if dest_path is None:
            fd, dest_path = tempfile.mkstemp(prefix="lo_crop_", suffix=".xlsx")
            os.close(fd)

        _write_cropped(xlsx_path, dest_path, keep, sheets)
        logger.debug(
            f"裁剪工作簿: {os.path.basename(xlsx_path)} "
            f"保留 {keep.name!r} ({len(sheets)} → 1)，"
            f"{os.path.getsize(xlsx_path)/1024:.0f}KB → "
            f"{os.path.getsize(dest_path)/1024:.0f}KB"
        )
        return dest_path
    except Exception as e:
        logger.error(f"裁剪工作簿失败: {e}", exc_info=True)
        return None


def _copy_file(src: str, dest_path: Optional[str]) -> str:
    if dest_path is None:
        fd, dest_path = tempfile.mkstemp(prefix="lo_crop_", suffix=".xlsx")
        os.close(fd)
    shutil.copyfile(src, dest_path)
    return dest_path


def _write_cropped(src: str, dest: str, keep: SheetInfo,
                   sheets: List[SheetInfo]) -> None:
    """写出裁剪后的 zip。"""
    with zipfile.ZipFile(src) as zin:
        wb_xml = zin.read("xl/workbook.xml").decode("utf-8")
        rels_xml = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        try:
            ct_xml = zin.read("[Content_Types].xml").decode("utf-8")
        except KeyError:
            ct_xml = None

        new_wb = _rewrite_workbook(wb_xml, keep, sheets)
        new_rels = _rewrite_rels(rels_xml, keep, sheets)
        keep_set = {keep.index}
        new_ct = (_rewrite_content_types(ct_xml, sheets, keep_set)
                  if ct_xml else None)

        drop_prefixes = []
        for s in sheets:
            if s.index == keep.index:
                continue
            drop_prefixes.append(s.part_name)
            drop_prefixes.append(_rels_part_for(s.part_name))

        with zipfile.ZipFile(dest, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                name = item.filename
                if name in drop_prefixes:
                    continue
                if name == "xl/workbook.xml":
                    zout.writestr(item, new_wb)
                elif name == "xl/_rels/workbook.xml.rels":
                    zout.writestr(item, new_rels)
                elif name == "[Content_Types].xml" and new_ct is not None:
                    zout.writestr(item, new_ct)
                else:
                    zout.writestr(item, zin.read(name))


def _rels_part_for(part_name: str) -> str:
    """xl/worksheets/sheet1.xml → xl/worksheets/_rels/sheet1.xml.rels"""
    head, _, tail = part_name.rpartition("/")
    return f"{head}/_rels/{tail}.rels"


def _rewrite_workbook(wb_xml: str, keep: SheetInfo,
                      sheets: List[SheetInfo]) -> str:
    """重写 workbook.xml：只留目标 Sheet，并重映射 definedNames。"""
    keep_attrs = ""
    for m in _SHEET_ENTRY_RE.finditer(wb_xml):
        attrs = m.group(0)
        m_rid = _ATTR_RID_RE.search(attrs)
        if m_rid and m_rid.group("rid") == keep.rid:
            keep_attrs = attrs
            break
    # 目标 Sheet 强制可见
    keep_attrs = re.sub(r'\sstate="[^"]*"', "", keep_attrs)

    out = []
    pos = 0
    for m in _SHEET_ENTRY_RE.finditer(wb_xml):
        out.append(wb_xml[pos:m.start()])
        out.append("")          # 删除的 Sheet 留空
        pos = m.end()
    out.append(wb_xml[pos:])
    out = "".join(out)

    # 把目标 Sheet 条目插回原位置：找到 <sheets> 容器
    m_sheets = re.search(r'<sheets\b[^>]*>', out)
    if m_sheets and keep_attrs:
        out = out[:m_sheets.end()] + keep_attrs + out[m_sheets.end():]

    # activeTab / firstSheet 指向已删除的 Sheet 时重置
    out = re.sub(r'\sactiveTab="\d+"', "", out)
    out = re.sub(r'\sfirstSheet="\d+"', "", out)

    # definedNames：localSheetId 是「在 sheets 列表中的下标」，
    # 裁剪后下标变成 0，需要重映射；指向已删除 Sheet 的直接丢弃。
    def _dn_sub(m):
        body = m.group("body")
        new_body = []
        for dm in _DEFINED_NAME_RE.finditer(body):
            frag = dm.group(0)
            lm = _DN_LOCALSHEETID_RE.search(frag)
            if lm:
                old_idx = int(lm.group("idx"))
                if old_idx != keep.index:
                    continue      # 属于被删除的 Sheet
                frag = _DN_LOCALSHEETID_RE.sub('localSheetId="0"', frag)
            new_body.append(frag)
        if not new_body:
            return ""
        return "<definedNames>" + "".join(new_body) + "</definedNames>"

    out = _DEFINED_NAMES_RE.sub(_dn_sub, out)
    return out


def _rewrite_rels(rels_xml: str, keep: SheetInfo,
                   sheets: List[SheetInfo]) -> str:
    """重写 workbook.xml.rels：删除指向其它 Sheet 的 relationship。"""
    drop_rids = {s.rid for s in sheets if s.index != keep.index}

    out = []
    pos = 0
    for m in _REL_ENTRY_RE.finditer(rels_xml):
        frag = m.group(0)
        rid_m = _REL_ID_RE.search(frag)
        if rid_m and rid_m.group("rid") in drop_rids:
            out.append(rels_xml[pos:m.start()])
            out.append("")
            pos = m.end()
    out.append(rels_xml[pos:])
    return "".join(out)


def _rewrite_content_types(ct_xml: str, sheets: List[SheetInfo],
                           keep_set) -> str:
    """重写 [Content_Types].xml：删除已移除 Sheet 的 Override。

    残留的 Override 会指向 zip 里已不存在的部件，导致 Excel/LibreOffice
    报「文件损坏」，必须同步清理。
    """
    drop_parts = {"/" + s.part_name for s in sheets if s.index not in keep_set}

    out = []
    pos = 0
    for m in _OVERRIDE_RE.finditer(ct_xml):
        frag = m.group(0)
        pm = _OVERRIDE_PART_RE.search(frag)
        if pm and pm.group("pn") in drop_parts:
            out.append(ct_xml[pos:m.start()])
            out.append("")          # 删除该 Override
            pos = m.end()
    out.append(ct_xml[pos:])
    return "".join(out)


def crop_to_sheets(xlsx_path: str, sheet_indices: List[int],
                   dest_path: Optional[str] = None) -> Optional[str]:
    """把工作簿裁剪成只含指定若干 Sheet 的新 xlsx（保序）。

    Args:
        xlsx_path: 源 .xlsx
        sheet_indices: 目标 Sheet 下标列表（0-based）
        dest_path: 输出路径

    Returns:
        输出路径；失败返回 None
    """
    try:
        sheets = list_sheets(xlsx_path)
        if not sheets:
            return None
        keep_set = {i for i in sheet_indices if 0 <= i < len(sheets)}
        if not keep_set:
            return None
        if len(keep_set) == len(sheets):
            return _copy_file(xlsx_path, dest_path)
        if len(keep_set) == 1:
            return crop_to_single_sheet(xlsx_path, next(iter(keep_set)),
                                        dest_path)

        if dest_path is None:
            fd, dest_path = tempfile.mkstemp(prefix="lo_crop_", suffix=".xlsx")
            os.close(fd)
        _write_cropped_multi(xlsx_path, dest_path, sheets, keep_set)
        return dest_path
    except Exception as e:
        logger.error(f"裁剪多 Sheet 失败: {e}", exc_info=True)
        return None


def _write_cropped_multi(src: str, dest: str, sheets: List[SheetInfo],
                         keep_set) -> None:
    """写出只含若干 Sheet 的 zip（保序，definedNames 重映射）。"""
    kept = [s for s in sheets if s.index in keep_set]
    old_to_new = {s.index: i for i, s in enumerate(kept)}

    with zipfile.ZipFile(src) as zin:
        wb_xml = zin.read("xl/workbook.xml").decode("utf-8")
        rels_xml = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        try:
            ct_xml = zin.read("[Content_Types].xml").decode("utf-8")
        except KeyError:
            ct_xml = None

        # workbook.xml：删掉未保留的 Sheet 条目，保留的按原顺序
        keep_frags = {}
        for m in _SHEET_ENTRY_RE.finditer(wb_xml):
            rm = _ATTR_RID_RE.search(m.group(0))
            if rm:
                keep_frags[rm.group("rid")] = m.group(0)

        out = []
        pos = 0
        removed = []
        for m in _SHEET_ENTRY_RE.finditer(wb_xml):
            frag = m.group(0)
            rm = _ATTR_RID_RE.search(frag)
            rid = rm.group("rid") if rm else ""
            out.append(wb_xml[pos:m.start()])
            if rid in keep_frags and rid not in removed:
                out.append(frag)
            else:
                removed.append(rid)
            pos = m.end()
        out.append(wb_xml[pos:])
        new_wb = "".join(out)
        new_wb = re.sub(r'\sactiveTab="\d+"', "", new_wb)
        new_wb = re.sub(r'\sfirstSheet="\d+"', "", new_wb)

        # definedNames 重映射：old index → new index
        def _dn_sub(m):
            body = m.group("body")
            new_body = []
            for dm in _DEFINED_NAME_RE.finditer(body):
                frag = dm.group(0)
                lm = _DN_LOCALSHEETID_RE.search(frag)
                if lm:
                    old_idx = int(lm.group("idx"))
                    if old_idx not in old_to_new:
                        continue
                    frag = _DN_LOCALSHEETID_RE.sub(
                        f'localSheetId="{old_to_new[old_idx]}"', frag)
                new_body.append(frag)
            if not new_body:
                return ""
            return "<definedNames>" + "".join(new_body) + "</definedNames>"

        new_wb = _DEFINED_NAMES_RE.sub(_dn_sub, new_wb)

        # rels：删除未保留 Sheet 的 relationship
        drop_rids = {s.rid for s in sheets if s.index not in keep_set}
        out = []
        pos = 0
        for m in _REL_ENTRY_RE.finditer(rels_xml):
            frag = m.group(0)
            rid_m = _REL_ID_RE.search(frag)
            out.append(rels_xml[pos:m.start()])
            if not (rid_m and rid_m.group("rid") in drop_rids):
                out.append(frag)
            pos = m.end()
        out.append(rels_xml[pos:])
        new_rels = "".join(out)

        drop_parts = set()
        for s in sheets:
            if s.index not in keep_set:
                drop_parts.add(s.part_name)
                drop_parts.add(_rels_part_for(s.part_name))

        new_ct = (_rewrite_content_types(ct_xml, sheets, keep_set)
                  if ct_xml else None)

        with zipfile.ZipFile(dest, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                name = item.filename
                if name in drop_parts:
                    continue
                if name == "xl/workbook.xml":
                    zout.writestr(item, new_wb)
                elif name == "xl/_rels/workbook.xml.rels":
                    zout.writestr(item, new_rels)
                elif name == "[Content_Types].xml" and new_ct is not None:
                    zout.writestr(item, new_ct)
                else:
                    zout.writestr(item, zin.read(name))
