# -*- coding: utf-8 -*-
"""
TrgID Sync V1.0 —— 微震事件交集与对齐工具（单文件交付）

职责：以 17 位文本 TrgID 为唯一关联依据，求两个 XLSX 工作表的共同事件，
      分别输出两个源文件的完整原始数据行，并保证两个输出逐行对齐。

分层：
    1. 基础设施（常量、异常、SHA-256、原始 XML 扫描）
    2. 输入装载与校验（表头识别、TrgID 严格校验、重复拦截、公式缓存）
    3. 输出生成（完整行复制、样式复制、原始数值文本透传）
    4. 回读验收与批次发布（run_match）
    5. 图形界面（tkinter）
    6. 命令行入口（--cli / --check-env，供自动化测试与诊断使用）

继承自 make_intersection_sheets.py（v5）的核心思想：TrgID 成员判断 + 保留全部数据列 + 保持原顺序。
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import os
import re
import shutil
import sys
import tempfile
import time
import traceback
import warnings
import zipfile
from copy import copy, deepcopy
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree as ET

# ----------------------------------------------------------------------------
# 1. 常量与依赖
# ----------------------------------------------------------------------------
APP_NAME = "TrgID Sync"
APP_VERSION = "1.0.1"
APP_CN = "微震事件交集与对齐工具"
APP_TITLE = f"{APP_NAME} V1.0.1 测试版  {APP_CN}"
BASE_DIR = Path(__file__).resolve().parent
DEFAULT_OUT_DIRNAME = "交集结果"
REPORT_FILENAME = "匹配报告.txt"
HEADER_SCAN_ROWS = 20
TRGID_LENGTH = 17
TRGID_PATTERN = re.compile(r"[0-9]{17}")
TEXT_NUMBER_FORMAT = "@"

try:
    import openpyxl
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, PatternFill, Protection
    from openpyxl.styles.cell_style import StyleArray
    from openpyxl.styles.numbers import BUILTIN_FORMATS
    from openpyxl.utils import get_column_letter
    from openpyxl.utils.datetime import to_excel, MAC_EPOCH
    from openpyxl.utils.indexed_list import IndexedList
    from openpyxl.worksheet.worksheet import Worksheet

    OPENPYXL_ERROR = ""
except Exception as _e:  # pragma: no cover - 由启动器/--check-env 报告
    openpyxl = None
    OPENPYXL_ERROR = f"{type(_e).__name__}: {_e}"

_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_TAG_C = f"{{{_MAIN_NS}}}c"
_TAG_V = f"{{{_MAIN_NS}}}v"
_TAG_F = f"{{{_MAIN_NS}}}f"
_TAG_ROW = f"{{{_MAIN_NS}}}row"
_CELL_REF_RE = re.compile(r"([A-Z]+)([0-9]+)")
_OUT_CELL_RE = re.compile(rb'<c r="([A-Z]+[0-9]+)"([^>]*)><v>([^<]*)</v></c>')
_ILLEGAL_NAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_BLANK = ("b", None, None)  # effective_cell 的“空白”结果


# ----------------------------------------------------------------------------
# 异常体系（消息均面向用户，中文）
# ----------------------------------------------------------------------------
class SyncError(Exception):
    """本工具所有可预期错误的基类。"""

    error_code = "ERROR"

    def __init__(self, message: str, details: str = ""):
        super().__init__(message)
        self.message = message
        self.details = details

    def full_text(self) -> str:
        return self.message if not self.details else f"{self.message}\n{self.details}"


class InputError(SyncError):
    error_code = "E_INPUT"


class HeaderError(InputError):
    error_code = "E_HEADER"


class TrgIDError(InputError):
    error_code = "E_TRGID"


class DuplicateTrgIDError(TrgIDError):
    error_code = "E_DUP"


class FormulaCacheError(InputError):
    error_code = "E_FORMULA"


class MergedCellError(InputError):
    error_code = "E_MERGE"


class OutputError(SyncError):
    error_code = "E_OUTPUT"


class VerificationError(SyncError):
    error_code = "E_VERIFY"


class PublishError(SyncError):
    error_code = "E_PUBLISH"


class _StyleFallback(Exception):
    """私有样式映射自检失败，需要改用公开接口重建输出。"""


def require_openpyxl() -> None:
    if openpyxl is None:
        raise SyncError("缺少 openpyxl 依赖，无法处理 Excel 文件。", OPENPYXL_ERROR)


# ----------------------------------------------------------------------------
# 基础工具
# ----------------------------------------------------------------------------
def sha256_file(path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _key(row: int, col: int) -> int:
    return row * 16384 + col


def _cast_number(text: str):
    if "." in text or "E" in text or "e" in text:
        return float(text)
    return int(text)


def _same_path(p1, p2) -> bool:
    return os.path.normcase(os.path.abspath(os.fspath(p1))) == os.path.normcase(os.path.abspath(os.fspath(p2)))


def _same_value(a, b) -> bool:
    """严格比较：空白归一后类型必须一致且值完全相等（数值不做容差）。"""
    if a is None or (isinstance(a, str) and a == ""):
        a = None
    if b is None or (isinstance(b, str) and b == ""):
        b = None
    if a is None or b is None:
        return a is None and b is None
    return type(a) is type(b) and a == b


def _norm_blank(v):
    if v is None or (isinstance(v, str) and v == ""):
        return None
    return v


def _fmt_pct(num: int, den: int) -> str:
    return "不适用" if den == 0 else f"{num / den * 100:.2f}%"


def _display(v) -> str:
    if isinstance(v, str):
        return repr(v)
    return f"{v!r}（类型 {type(v).__name__}）"


# ----------------------------------------------------------------------------
# 原始 XML 扫描：取数值原始文本、公式单元格缓存信息
# ----------------------------------------------------------------------------
@dataclass
class RawSheet:
    num_text: dict            # key -> 数值型 <v> 原始文本
    formula: dict             # key -> (t 属性, <v> 文本或 None)
    iso_date: set             # key -> t="d"（ISO 日期文本单元格）
    part: str = ""


def _resolve_sheet_part(zf, title: str) -> str:
    """定位工作表对应的 ZIP 内部件名。zf 可为 ZipFile 对象或 XLSX 文件路径。"""
    opened = None
    if not hasattr(zf, "read"):
        opened = zipfile.ZipFile(zf)
        zf = opened
    try:
        return _resolve_sheet_part_impl(zf, title)
    finally:
        if opened is not None:
            opened.close()


def _resolve_sheet_part_impl(zf: zipfile.ZipFile, title: str) -> str:
    try:
        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    except (KeyError, ET.ParseError, zipfile.BadZipFile) as e:
        raise InputError("文件结构损坏，无法读取工作簿目录。", f"{type(e).__name__}: {e}") from None
    rid_map = {r.get("Id"): r.get("Target", "") for r in rels_root}
    for s in wb_root.iter(f"{{{_MAIN_NS}}}sheet"):
        if s.get("name") == title:
            target = rid_map.get(s.get(f"{{{_REL_NS}}}id"))
            if not target:
                break
            if target.startswith("/"):
                return target.lstrip("/")
            return "xl/" + target.lstrip("/")
    raise InputError("无法定位工作表在文件中的位置。", f"工作表：{title}")


def scan_sheet_xml(path, title: str) -> RawSheet:
    """直接解析工作表 XML，不经过 openpyxl 的类型转换。"""
    num_text: dict = {}
    formula: dict = {}
    iso_date: set = set()
    with zipfile.ZipFile(path) as zf:
        part = _resolve_sheet_part(zf, title)
        with zf.open(part) as fh:
            cur_row = cur_col = 0
            for _, el in ET.iterparse(fh, events=("end",)):
                tag = el.tag
                if tag == _TAG_C:
                    ref = el.get("r")
                    if ref:
                        m = _CELL_REF_RE.fullmatch(ref)
                        if m is None:
                            raise InputError("工作表中存在无法解析的单元格地址。", f"{title}!{ref}")
                        col = 0
                        for ch in m.group(1):
                            col = col * 26 + ord(ch) - 64
                        row = int(m.group(2))
                    else:
                        row, col = cur_row, cur_col + 1
                    cur_col = col
                    t = el.get("t", "n")
                    v = el.find(_TAG_V)
                    if v is None:
                        text = None
                    else:
                        text = v.text if v.text is not None else ""
                    if el.find(_TAG_F) is not None:
                        formula[_key(row, col)] = (t, text)
                    elif text:
                        if t == "n":
                            num_text[_key(row, col)] = text
                        elif t == "d":
                            iso_date.add(_key(row, col))
                    el.clear()
                elif tag == _TAG_ROW:
                    rr = el.get("r")
                    cur_row = int(rr) if rr else cur_row + 1
                    cur_col = 0
                    el.clear()
    return RawSheet(num_text, formula, iso_date, part)


# ----------------------------------------------------------------------------
# 2. 输入装载与校验
# ----------------------------------------------------------------------------
def _trgid_problem(cell, is_formula: bool):
    """返回非法原因（中文）；合法返回 None。禁止任何自动修复。"""
    if is_formula:
        return "公式生成的 TrgID（不允许）"
    if cell is None:
        return "TrgID 为空（该行其他列有数据）"
    v = cell.value
    if v is None or (isinstance(v, str) and v.strip() == ""):
        return "TrgID 为空白"
    if isinstance(v, bool):
        return "布尔值类型的 TrgID"
    if isinstance(v, (int, float)):
        return "数值型 TrgID（17 位数值在 Excel 中可能已丢失精度，必须在源文件中改为文本）"
    if not isinstance(v, str):
        return f"非文本类型 TrgID（{type(v).__name__}）"
    if cell.data_type == "e":
        return f"Excel 错误值 TrgID（{v}）"
    if v != v.strip():
        return "编号前后含有空格"
    if any(ch.isdigit() and not ch.isascii() for ch in v):
        return "含有非 ASCII（全角）数字"
    if "e" in v.lower():
        return "疑似科学计数法文本编号"
    if len(v) != TRGID_LENGTH:
        return f"长度为 {len(v)} 位（应为 {TRGID_LENGTH} 位）"
    if not TRGID_PATTERN.fullmatch(v):
        return "含有非数字字符"
    return None


@dataclass
class SourceSheet:
    label: str
    path: Path
    title: str
    sha256: str
    wb: object = None
    ws: object = None
    wb_values: object = None
    ws_values: object = None
    raw: RawSheet = None
    epoch: object = None
    header_row: int = 0
    header_text: str = ""
    trgid_col: int = 0
    first_col: int = 1
    last_col: int = 1
    rows: list = field(default_factory=list)      # 有效事件所在原始行号（原顺序）
    ids: list = field(default_factory=list)       # 与 rows 一一对应的 TrgID
    row_of: dict = field(default_factory=dict)
    blank_rows_interior: int = 0
    blank_rows_trailing: int = 0
    last_data_row: int = 0
    hidden_rows: int = 0
    active_filter: bool = False
    has_autofilter: bool = False
    hidden_cols: int = 0
    n_formula_converted: int = 0
    n_formula_empty_str: int = 0

    @property
    def n_cols(self) -> int:
        return self.last_col - self.first_col + 1


def _load_wb(path, data_only: bool):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        return load_workbook(os.fspath(path), data_only=data_only, keep_links=False)


def _header_text(src_ws, raw: RawSheet, ws_values, r: int, c: int):
    """表头识别用的显示文本：公式单元格取其缓存字符串。"""
    key = _key(r, c)
    f = raw.formula.get(key)
    if f is not None:
        t, text = f
        if t == "str" and text and ws_values is not None:
            vc = ws_values._cells.get((r, c))
            val = vc.value if vc is not None else None
        else:
            return None
    else:
        cell = src_ws._cells.get((r, c))
        val = cell.value if cell is not None else None
    return val if isinstance(val, str) else None


def find_header(src_ws, raw: RawSheet, ws_values):
    """在前 HEADER_SCAN_ROWS 行内查找 TrgID 表头。返回 (行, 列, 原始表头文字)。"""
    candidates = []
    for (r, c) in src_ws._cells:
        if r > HEADER_SCAN_ROWS:
            continue
        text = _header_text(src_ws, raw, ws_values, r, c)
        if text is not None and text.strip().casefold() == "trgid":
            candidates.append((r, c, text))
    if not candidates:
        raise HeaderError(
            f"前 {HEADER_SCAN_ROWS} 行内未找到 TrgID 表头。",
            "请确认所选工作表正确，且第 1~20 行内存在名为 TrgID 的列标题（忽略大小写和首尾空格）。\n"
            "本版本不提供手动指定表头功能。",
        )
    if len(candidates) > 1:
        pos = "、".join(f"第{r}行 {get_column_letter(c)}列（{t.strip()}）" for r, c, t in candidates[:20])
        raise HeaderError("存在多个候选 TrgID 表头位置，无法确定唯一表头。", f"候选位置：{pos}")
    r, c, text = candidates[0]
    return r, c, text


def load_source(label: str, path, title: str, progress=None) -> SourceSheet:
    require_openpyxl()
    path = Path(path)
    who = f"文件{label}（{path.name}）"
    if not path.exists():
        raise InputError(f"{who}不存在。", str(path))
    if not path.is_file():
        raise InputError(f"{who}不是普通文件。", str(path))
    if path.suffix.lower() != ".xlsx":
        raise InputError(f"{who}不是 XLSX 文件。", f"扩展名：{path.suffix or '无'}。本版本仅支持 .xlsx（不支持 .xls/.xlsm/.csv）")
    if not zipfile.is_zipfile(path):
        raise InputError(
            f"{who}不是有效的 XLSX 文件。",
            "文件可能已损坏，或实际上是旧版 .xls / 受密码保护文件。请勿直接改扩展名。",
        )
    digest = sha256_file(path)
    try:
        wb = _load_wb(path, False)
    except SyncError:
        raise
    except Exception as e:
        raise InputError(f"{who}无法读取（可能已损坏或加密）。", f"{type(e).__name__}: {e}") from None
    if title not in wb.sheetnames:
        raise InputError(f"{who}中不存在工作表“{title}”。", f"实际工作表：{wb.sheetnames}")
    ws = wb[title]
    if not isinstance(ws, Worksheet):
        raise InputError(f"{who}的工作表“{title}”不是数据工作表。")

    raw = scan_sheet_xml(path, title)
    wb_values = ws_values = None
    if raw.formula:
        wb_values = _load_wb(path, True)
        ws_values = wb_values[title]
    if progress:
        progress(f"已读取{who}，正在识别表头并校验 TrgID …")

    src = SourceSheet(label=label, path=path, title=title, sha256=digest, wb=wb, ws=ws,
                      wb_values=wb_values, ws_values=ws_values, raw=raw, epoch=wb.epoch)
    src.header_row, src.trgid_col, src.header_text = find_header(ws, raw, ws_values)
    header_row = src.header_row

    # 有效数据列范围：由表头行及之后各行中“有实际内容”的单元格决定（不依赖 max_column）
    first_col = last_col = None
    row_map: dict = {}
    for (r, c), cell in ws._cells.items():
        if r < header_row:
            continue
        v = cell.value
        if v is None or (isinstance(v, str) and v == ""):
            continue
        first_col = c if first_col is None else min(first_col, c)
        last_col = c if last_col is None else max(last_col, c)
        row_map.setdefault(r, []).append((c, cell))
    if first_col is None:
        raise InputError(f"{who}的工作表“{title}”在表头及其后没有任何数据。", f"表头行：第{header_row}行")
    src.first_col, src.last_col = first_col, last_col
    bottom = max(row_map)  # 最后一行有内容的行
    src.last_data_row = bottom

    # 与表头/数据区域相交的合并单元格：拦截
    merged_bad = [str(rng) for rng in ws.merged_cells.ranges
                  if rng.min_row <= bottom and rng.max_row >= header_row
                  and rng.min_col <= last_col and rng.max_col >= first_col]
    if merged_bad:
        raise MergedCellError(
            f"{who}的表头或数据区域存在合并单元格，可能导致数据丢失或错位。",
            f"工作表：{title}\n相交的合并区域：{'、'.join(merged_bad[:20])}\n请先在源文件中取消合并后另存。",
        )

    trgid_col = src.trgid_col
    rows, ids, invalid = [], [], []
    for r in sorted(row_map):
        if r == header_row:
            continue
        entries = row_map[r]
        tid_cell = None
        for c, cell in entries:
            if c == trgid_col:
                tid_cell = cell
                break
        is_f = (_key(r, trgid_col) in raw.formula) or (tid_cell is not None and tid_cell.data_type == "f")
        reason = _trgid_problem(tid_cell, is_f)
        if reason:
            coord = f"{get_column_letter(trgid_col)}{r}"
            shown = "（空）" if tid_cell is None else _display(tid_cell.value)
            invalid.append(f"  单元格 {coord}：{reason}；实际值 {shown}")
        else:
            rows.append(r)
            ids.append(tid_cell.value)
            src.row_of[tid_cell.value] = r
    if invalid:
        raise TrgIDError(
            f"{who}存在 {len(invalid)} 个非法或空白的 TrgID，已停止输出。",
            f"工作表：{title}\n" + "\n".join(invalid[:30]) +
            ("\n  …（其余略）" if len(invalid) > 30 else "") +
            "\n本工具不会自动修复或转换编号，请在源文件中改正后重试。",
        )
    seen: dict = {}
    for r, tid in zip(rows, ids):
        seen.setdefault(tid, []).append(r)
    dups = {tid: rws for tid, rws in seen.items() if len(rws) > 1}
    if dups:
        lines = [f"  {tid}：原始行号 {rws}" for tid, rws in list(dups.items())[:30]]
        raise DuplicateTrgIDError(
            f"{who}存在 {len(dups)} 个重复的 TrgID，已停止输出。",
            f"工作表：{title}\n" + "\n".join(lines) + ("\n  …（其余略）" if len(dups) > 30 else "") +
            "\n即使重复行内容完全一致也不会自动去重，请在源文件中核实。",
        )
    src.rows, src.ids = rows, ids
    n_after = sum(1 for r in row_map if r > header_row)
    if rows:
        last_idx = rows[-1]
        src.blank_rows_interior = (last_idx - header_row) - len(rows)
        src.blank_rows_trailing = sum(1 for r in row_map if r > last_idx)
    else:
        src.blank_rows_trailing = n_after

    rd = ws.row_dimensions
    src.hidden_rows = sum(1 for r in rows if (d := rd.get(r)) is not None and d.hidden)
    af = ws.auto_filter
    src.has_autofilter = bool(af.ref)
    src.active_filter = src.has_autofilter and (len(af.filterColumn) > 0 or af.sortState is not None)
    src.hidden_cols = sum(1 for _, d in ws.column_dimensions.items()
                          if d.hidden and (d.max or 0) >= first_col and (d.min or 0) <= last_col)
    return src


def effective_cell(src: SourceSheet, r: int, c: int):
    """源单元格的输出值：(类型, 值, 数值原始文本)。
    类型 b=空白 s=文本 n=数值 e=错误值 bool=布尔。公式单元格取其缓存值。"""
    key = _key(r, c)
    f = src.raw.formula.get(key)
    if f is not None:
        t, text = f
        coord = f"{src.title}!{get_column_letter(c)}{r}"
        if text is None:
            raise FormulaCacheError(f"{coord} 是公式单元格且没有缓存计算值。", "请在 Excel 中打开源文件并保存一次后重试。")
        if text == "":
            if t == "str":
                return _BLANK
            raise FormulaCacheError(f"{coord} 是公式单元格，缓存计算值为空。", "无法确认有效计算结果，已保守拦截。")
        if t == "e":
            raise FormulaCacheError(f"{coord} 是公式单元格，缓存计算值为 Excel 错误值（{text}）。", "请先在源文件中处理该错误。")
        vc = src.ws_values._cells.get((r, c)) if src.ws_values is not None else None
        val = vc.value if vc is not None else None
        if t == "d":
            if isinstance(val, (dt.date, dt.time, dt.timedelta)):
                return ("n", to_excel(val, src.epoch), None)
            raise FormulaCacheError(f"{coord} 的公式缓存无法读取。")
        if t == "b":
            if isinstance(val, bool):
                return ("bool", val, None)
            raise FormulaCacheError(f"{coord} 的公式缓存无法读取（布尔值）。")
        if t in ("str", "s", "inlineStr"):
            if not isinstance(val, str):
                raise FormulaCacheError(f"{coord} 的公式缓存无法读取（文本）。")
            return _BLANK if val == "" else ("s", val, None)
        try:
            return ("n", _cast_number(text), text)
        except ValueError:
            raise FormulaCacheError(f"{coord} 的公式缓存不是有效数值（{text!r}）。") from None
    if key in src.raw.num_text:
        text = src.raw.num_text[key]
        return ("n", _cast_number(text), text)
    cell = src.ws._cells.get((r, c))
    if cell is None:
        return _BLANK
    val = cell.value
    if val is None or (isinstance(val, str) and val == ""):
        return _BLANK
    if isinstance(val, bool):
        return ("bool", val, None)
    if isinstance(val, str):
        return ("e", val, None) if cell.data_type == "e" else ("s", val, None)
    coord = f"{src.title}!{get_column_letter(c)}{r}"
    if key in src.raw.iso_date:
        if isinstance(val, (dt.date, dt.time, dt.timedelta)):
            return ("n", to_excel(val, src.epoch), None)
    if isinstance(val, (int, float)):
        return ("n", val, None)
    raise SyncError(f"不支持的单元格数据类型，无法保证保真。", f"{coord}：{type(val).__name__}")


def check_formula_caches(src: SourceSheet, rows) -> None:
    """对待输出行（含表头行）内的公式单元格检查缓存是否有效。"""
    raw = src.raw
    bad = []
    for r in [src.header_row] + list(rows):
        for c in range(src.first_col, src.last_col + 1):
            f = raw.formula.get(_key(r, c))
            if f is None:
                continue
            t, text = f
            coord = f"{src.title}!{get_column_letter(c)}{r}"
            if text is None:
                bad.append(f"  {coord}：无缓存值")
            elif text == "" and t != "str":
                bad.append(f"  {coord}：缓存为空（无有效计算值）")
            elif t == "e":
                bad.append(f"  {coord}：缓存为 Excel 错误值 {text}")
    if bad:
        raise FormulaCacheError(
            f"文件{src.label}（{src.path.name}）待输出的数据中有 {len(bad)} 个公式单元格没有有效缓存，已停止输出。",
            f"工作表：{src.title}\n" + "\n".join(bad[:30]) + ("\n  …（其余略）" if len(bad) > 30 else "") +
            "\n处理方法：在 Excel 中打开源文件，确认公式已计算出结果后“保存”，再重新运行。",
        )


# ----------------------------------------------------------------------------
# 3. 输出生成
# ----------------------------------------------------------------------------
def _align_default_style(out_wb, src_wb) -> bool:
    """保留 cellXfs[0] 与 Normal 的独立定义及其完整引用表。"""
    for name in ("_fonts", "_fills", "_borders", "_alignments", "_protections",
                 "_number_formats", "_cell_styles", "_named_styles"):
        values = getattr(src_wb, name)
        setattr(out_wb, name, (deepcopy(values) if name == "_named_styles"
                               else IndexedList([deepcopy(v) for v in values])))
    return True


_TEXT_FORMAT_ID = 49  # BUILTIN_FORMATS_REVERSE["@"]


class _StyleMapper:
    """把源单元格样式映射到输出工作簿。优先用 StyleArray 映射（快），逐样式自检；失败回退公开接口。"""

    def __init__(self, src_wb, out_wb, private: bool = True):
        self.src_wb, self.out_wb, self.private = src_wb, out_wb, private
        self.cache: dict = {}

    def apply(self, sc, dc, text_format: bool = False) -> None:
        if sc is None or sc._style is None:
            return
        if self.private:
            sa = sc._style
            k = (tuple(sa), text_format)
            st = self.cache.get(k)
            if st is None:
                st = self._map_private(sa, text_format)
                self.cache[k] = st
            dc._style = st
        else:
            k = (tuple(sc._style), text_format)
            st = self.cache.get(k)
            if st is None:
                st = (copy(sc.font), copy(sc.fill), copy(sc.border), copy(sc.alignment), copy(sc.protection))
                self.cache[k] = st
            dc.font, dc.fill, dc.border, dc.alignment, dc.protection = st
            dc.number_format = TEXT_NUMBER_FORMAT if text_format else sc.number_format
            dc._style.quotePrefix = sc._style.quotePrefix
            dc._style.pivotButton = sc._style.pivotButton
            dc._style.xfId = sc._style.xfId

    def _map_private(self, sa, text_format: bool) -> StyleArray:
        sw, ow = self.src_wb, self.out_wb
        t = StyleArray()
        t.fontId = ow._fonts.add(copy(sw._fonts[sa.fontId]))
        t.fillId = ow._fills.add(copy(sw._fills[sa.fillId]))
        t.borderId = ow._borders.add(copy(sw._borders[sa.borderId]))
        t.protectionId = ow._protections.add(copy(sw._protections[sa.protectionId]))
        t.alignmentId = ow._alignments.add(copy(sw._alignments[sa.alignmentId]))
        nf = sa.numFmtId
        if nf >= 164:
            nf = ow._number_formats.add(sw._number_formats[nf - 164]) + 164
        t.numFmtId = _TEXT_FORMAT_ID if text_format else nf
        t.pivotButton, t.quotePrefix, t.xfId = sa.pivotButton, sa.quotePrefix, sa.xfId
        if text_format:
            want_fmt = got_fmt = TEXT_NUMBER_FORMAT
        elif sa.numFmtId >= 164:
            want_fmt, got_fmt = sw._number_formats[sa.numFmtId - 164], ow._number_formats[nf - 164]
        else:
            want_fmt = got_fmt = BUILTIN_FORMATS.get(sa.numFmtId, "General")
        ok = (want_fmt == got_fmt
              and repr(ow._fonts[t.fontId]) == repr(sw._fonts[sa.fontId])
              and repr(ow._fills[t.fillId]) == repr(sw._fills[sa.fillId])
              and repr(ow._borders[t.borderId]) == repr(sw._borders[sa.borderId])
              and repr(ow._protections[t.protectionId]) == repr(sw._protections[sa.protectionId])
              and repr(ow._alignments[t.alignmentId]) == repr(sw._alignments[sa.alignmentId]))
        if not ok:
            raise _StyleFallback()
        return t


def _create_out_workbook(src: SourceSheet):
    out_wb = Workbook()
    aligned = _align_default_style(out_wb, src.wb)
    out_wb.epoch = src.epoch
    out_wb.loaded_theme = src.wb.loaded_theme
    ws = out_wb.active
    try:
        ws.title = src.title
    except ValueError:
        ws.title = f"{src.label}_结果"
    sf, osf = src.ws.sheet_format, ws.sheet_format
    osf.defaultRowHeight, osf.defaultColWidth, osf.baseColWidth = sf.defaultRowHeight, sf.defaultColWidth, sf.baseColWidth
    ws.sheet_view.showGridLines = src.ws.sheet_view.showGridLines
    return out_wb, ws, aligned


def _expected_freeze(src: SourceSheet):
    fp = src.ws.freeze_panes
    if not fp:
        return None
    m = _CELL_REF_RE.fullmatch(fp)
    if not m:
        return None
    col = 0
    for ch in m.group(1):
        col = col * 26 + ord(ch) - 64
    row = int(m.group(2))
    out_r = 2 if row >= 2 else 1
    out_c = max(col - src.first_col + 1, 1)
    if (out_r, out_c) == (1, 1):
        return None
    return f"{get_column_letter(out_c)}{out_r}"


def _fill_output(src: SourceSheet, out_wb, ws, src_rows, mapper: _StyleMapper):
    """写入表头与数据行。返回 (数值原始文本透传表, 公式转换单元格数, 空字符串缓存数)。"""
    passthrough: dict = {}
    n_formula = n_empty = 0
    s_cells, raw = src.ws._cells, src.raw
    first, last, shift = src.first_col, src.last_col, src.first_col - 1
    tid_out = src.trgid_col - shift
    all_rows = [src.header_row] + list(src_rows)
    for i, r in enumerate(all_rows, start=1):
        for c in range(first, last + 1):
            ec = effective_cell(src, r, c)
            key = _key(r, c)
            sc = s_cells.get((r, c))
            if ec[0] == "b":
                if sc is not None and sc._style is not None and any(sc._style):
                    mapper.apply(sc, ws.cell(i, c - shift))
                if key in raw.formula:
                    n_empty += 1
                continue
            dc = ws.cell(i, c - shift)
            is_tid = i > 1 and c == src.trgid_col
            mapper.apply(sc, dc, is_tid)
            kind, val, text = ec
            if kind == "s":
                dc.value = val
                dc.data_type = "s"      # 防止以“=”开头或形如错误码的文本被写成公式/错误值
            elif kind == "e":
                dc.value = val
                dc.data_type = "e"
            else:
                dc.value = val          # n / bool
                if kind == "n" and text is not None:
                    passthrough[f"{get_column_letter(c - shift)}{i}".encode("ascii")] = text
            if key in raw.formula:
                n_formula += 1

    n_out = last - shift
    for idx, d in src.ws.column_dimensions.items():
        lo = d.min if d.min is not None else 1
        hi = d.max if d.max is not None else lo
        lo, hi = max(lo, first), min(hi, last)
        if lo > hi:
            continue
        od = ws.column_dimensions[get_column_letter(lo - shift)]
        od.min, od.max, od.bestFit = lo - shift, hi - shift, bool(d.bestFit)
        if d.width is not None:
            od.width = d.width
    rd = src.ws.row_dimensions
    hd = rd.get(src.header_row)
    if hd is not None and hd.height is not None:
        ws.row_dimensions[1].height = hd.height
    for i, r in enumerate(src_rows, start=2):
        d = rd.get(r)
        if d is not None and d.height is not None:
            ws.row_dimensions[i].height = d.height
    fz = _expected_freeze(src)
    if fz:
        ws.freeze_panes = fz
    if src.has_autofilter and src_rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(n_out)}{len(src_rows) + 1}"
    return passthrough, n_formula, n_empty


def _rewrite_numeric_texts(path: Path, part: str, passthrough: dict) -> int:
    """把输出工作表 XML 中数值单元格的 <v> 文本替换为源文件原始文本（IEEE-754 位级一致）。"""
    if not passthrough:
        return 0
    with zipfile.ZipFile(path) as zf:
        data = zf.read(part)
        infos = zf.infolist()
        others = {i.filename: (i, zf.read(i.filename)) for i in infos if i.filename != part}
    count = 0

    def _repl(m):
        nonlocal count
        want = passthrough.get(m.group(1))
        if want is None:
            return m.group(0)
        wb_ = want.encode("ascii")
        if wb_ == m.group(3):
            return m.group(0)
        count += 1
        return b'<c r="' + m.group(1) + b'"' + m.group(2) + b'><v>' + wb_ + b"</v></c>"

    new_data = _OUT_CELL_RE.sub(_repl, data)
    if count == 0:
        return 0
    tmp = path.with_name(path.name + ".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in infos:
            if info.filename == part:
                zout.writestr(info, new_data)
            else:
                zi, blob = others[info.filename]
                zout.writestr(zi, blob)
    os.replace(tmp, path)
    return count


def _preserve_absent_theme(path):
    with zipfile.ZipFile(path) as zf:
        parts = [(i, zf.read(i.filename)) for i in zf.infolist()]
    tmp = path.with_name(path.name + ".theme.tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zf:
        for info, data in parts:
            if info.filename == "xl/theme/theme1.xml":
                continue
            if info.filename in ("xl/_rels/workbook.xml.rels", "[Content_Types].xml"):
                root = ET.fromstring(data)
                for el in list(root):
                    if (el.get("Type", "").endswith("/theme") or
                            el.get("PartName") == "/xl/theme/theme1.xml"):
                        root.remove(el)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zf.writestr(info, data)
    os.replace(tmp, path)


def build_output(src: SourceSheet, src_rows, out_path: Path):
    """生成一个输出工作簿（表头 + 指定源行），返回生成信息。"""
    mapper = None
    for attempt in (True, False):
        out_wb, ws, aligned = _create_out_workbook(src)
        mapper = _StyleMapper(src.wb, out_wb, private=attempt)
        try:
            passthrough, n_formula, n_empty = _fill_output(src, out_wb, ws, src_rows, mapper)
            break
        except _StyleFallback:
            if not attempt:
                raise
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        out_wb.save(os.fspath(out_path))
    if src.wb.loaded_theme is None:
        _preserve_absent_theme(out_path)
    replaced = _rewrite_numeric_texts(out_path, _resolve_sheet_part(out_path, ws.title), passthrough)
    return {"default_aligned": aligned, "private_style": mapper.private,
            "n_formula": n_formula, "n_empty": n_empty, "n_numeric": len(passthrough),
            "n_rewritten": replaced, "sheet_title": ws.title}


def _source_col_width(src: SourceSheet, c: int):
    for idx, d in src.ws.column_dimensions.items():
        lo = d.min if d.min is not None else 1
        hi = d.max if d.max is not None else lo
        if lo <= c <= hi:
            return d.width
    return None


def _style_equal(sc, oc, text_format: bool):
    want_fmt = TEXT_NUMBER_FORMAT if text_format else sc.number_format
    if oc.number_format != want_fmt:
        return False, f"数字格式不一致（源 {sc.number_format} / 输出 {oc.number_format}）"
    for attr in ("font", "fill", "border", "alignment", "protection"):
        if repr(getattr(sc, attr)) != repr(getattr(oc, attr)):
            return False, f"{attr} 样式不一致"
    for attr in ("quotePrefix", "pivotButton"):
        if getattr(sc, attr) != getattr(oc, attr):
            return False, f"{attr} 样式不一致"
    return True, ""


def verify_output_file(path: Path, src: SourceSheet, src_rows, info: dict):
    """重新打开已生成的输出文件，逐单元格与源文件比对。失败抛 VerificationError。返回输出中的 TrgID 序列。"""
    problems = []

    def bad(msg):
        if len(problems) < 30:
            problems.append("  " + msg)

    try:
        if zipfile.ZipFile(path).testzip() is not None:
            bad("ZIP 结构校验失败")
        owb = _load_wb(path, False)
    except Exception as e:
        raise VerificationError(f"输出文件无法重新打开：{path.name}", f"{type(e).__name__}: {e}") from None
    title = info["sheet_title"]
    if owb.sheetnames != [title]:
        bad(f"工作表名称异常：{owb.sheetnames}")
    ows = owb[owb.sheetnames[0]]
    oraw = scan_sheet_xml(path, owb.sheetnames[0])
    if oraw.formula:
        bad(f"输出文件仍含有 {len(oraw.formula)} 个活动公式单元格")
    n_out = src.n_cols
    if ows.max_row != len(src_rows) + 1 or ows.max_column != n_out:
        bad(f"输出范围异常：应为 {len(src_rows) + 1} 行 × {n_out} 列，实际 {ows.max_row} 行 × {ows.max_column} 列")
    if owb.epoch != src.epoch:
        bad("日期系统（1900/1904）与源文件不一致")
    if owb.loaded_theme != src.wb.loaded_theme:
        bad("工作簿颜色主题与源文件不一致")
    if info["default_aligned"]:
        try:
            if repr(owb._fonts[0]) != repr(src.wb._fonts[0]):
                bad("工作簿默认字体与源文件不一致")
        except Exception:
            pass
    sf, osf = src.ws.sheet_format, ows.sheet_format
    for name, a, b in (("默认行高", sf.defaultRowHeight, osf.defaultRowHeight),
                       ("默认列宽", sf.defaultColWidth, osf.defaultColWidth),
                       ("基础列宽", sf.baseColWidth, osf.baseColWidth)):
        if a != b:
            bad(f"{name}不一致（源 {a} / 输出 {b}）")
    if ows.sheet_view.showGridLines != src.ws.sheet_view.showGridLines:
        bad("网格线显示设置不一致")
    for idx, d in ows.column_dimensions.items():
        if d.hidden:
            bad(f"输出列 {idx} 被隐藏")
    for idx, d in ows.row_dimensions.items():
        if d.hidden:
            bad(f"输出第 {idx} 行被隐藏")

    s_cells, raw = src.ws._cells, src.raw
    first, last, shift = src.first_col, src.last_col, src.first_col - 1
    out_ids = []
    style_cache: dict = {}
    o_cells = ows._cells
    all_rows = [src.header_row] + list(src_rows)
    for i, r in enumerate(all_rows, start=1):
        for c in range(first, last + 1):
            j = c - shift
            coord = f"{get_column_letter(c)}{r}"
            sc = s_cells.get((r, c))
            ec = effective_cell(src, r, c)
            oc = o_cells.get((i, j))
            okey = _key(i, j)
            is_tid = i > 1 and c == src.trgid_col
            kind, val, text = ec
            if kind == "b":
                if oc is not None and oc.value not in (None, ""):
                    bad(f"源 {coord} 为空白，但输出有值 {_display(oc.value)}")
                if okey in oraw.num_text or okey in oraw.formula:
                    bad(f"源 {coord} 为空白，但输出为数值/公式")
                # Missing blank cells resolve through each workbook's own style zero.
                ok, why = _style_equal(sc if sc is not None else src.ws.cell(r, c),
                                       oc if oc is not None else ows.cell(i, j), False)
                if not ok:
                    bad(f"{coord} 空白单元格样式不一致：{why}")
                continue
            if oc is None:
                bad(f"源 {coord} 有数据，但输出缺少单元格")
                continue
            ov = oc.value
            if kind == "s":
                if type(ov) is not str or ov != val or oc.data_type != "s":
                    bad(f"{coord} 文本不一致：源 {val!r} / 输出 {ov!r}")
            elif kind == "e":
                if ov != val or oc.data_type != "e":
                    bad(f"{coord} 错误值不一致：源 {val!r} / 输出 {ov!r}")
            elif kind == "bool":
                if not isinstance(ov, bool) or ov is not val:
                    bad(f"{coord} 布尔值不一致")
            else:  # 数值（含日期序列值、公式数值缓存）
                if okey not in oraw.num_text:
                    bad(f"{coord} 应为数值单元格，输出不是数值")
                elif text is not None and oraw.num_text.get(okey) != text:
                    bad(f"{coord} 数值原始文本不一致：源 {text!r} / 输出 {oraw.num_text.get(okey)!r}")
                ref = _reference_value(src, r, c, sc)
                if (isinstance(ov, (dt.datetime, dt.date, dt.time, dt.timedelta))
                        and isinstance(ref, (dt.datetime, dt.date, dt.time, dt.timedelta))):
                    if to_excel(ov, src.epoch) != to_excel(ref, src.epoch):
                        bad(f"{coord} 日期/时间数值不一致：源 {ref!r} / 输出 {ov!r}")
                elif not _same_value(ov, ref):
                    bad(f"{coord} 数值在 openpyxl 层面不一致：源 {_display(ref)} / 输出 {_display(ov)}")
            if is_tid:
                out_ids.append(ov)
                if not (type(ov) is str and TRGID_PATTERN.fullmatch(ov or "")) or oc.data_type != "s":
                    bad(f"{coord} 输出的 TrgID 不是合法的 17 位文本")
                if oc.number_format != TEXT_NUMBER_FORMAT:
                    bad(f"{coord} 输出的 TrgID 未应用文本格式")
            sp = (tuple(sc._style) if (sc is not None and sc._style is not None) else None,
                  tuple(oc._style) if oc._style is not None else None, is_tid)
            if sp not in style_cache:
                style_cache[sp] = _style_equal(sc, oc, is_tid)
            ok, why = style_cache[sp]
            if not ok:
                bad(f"{coord} 样式不一致：{why}")

    # 列宽 / 行高 / 冻结 / 筛选
    for j in range(1, n_out + 1):
        want = _source_col_width(src, j + shift)
        od = ows.column_dimensions.get(get_column_letter(j))
        got = od.width if od is not None else None
        if want != got:
            bad(f"第 {j} 列列宽不一致：源 {want} / 输出 {got}")
    rd = src.ws.row_dimensions
    hd = rd.get(src.header_row)
    if (hd.height if hd is not None else None) != (ows.row_dimensions.get(1).height if ows.row_dimensions.get(1) is not None else None):
        bad("表头行行高不一致")
    for i, r in enumerate(src_rows, start=2):
        d = rd.get(r)
        od = ows.row_dimensions.get(i)
        if (d.height if d is not None else None) != (od.height if od is not None else None):
            bad(f"第 {i} 行行高不一致（源行 {r}）")
            break
    if ows.freeze_panes != _expected_freeze(src):
        bad(f"冻结窗格不一致：期望 {_expected_freeze(src)} / 实际 {ows.freeze_panes}")
    want_filter = f"A1:{get_column_letter(n_out)}{len(src_rows) + 1}" if (src.has_autofilter and src_rows) else None
    if ows.auto_filter.ref != want_filter:
        bad(f"自动筛选区域不一致：期望 {want_filter} / 实际 {ows.auto_filter.ref}")
    if problems:
        raise VerificationError(
            f"输出文件回读验收失败：{path.name}",
            "\n".join(problems) + "\n本次结果不会发布。",
        )
    return out_ids


def _reference_value(src: SourceSheet, r: int, c: int, sc):
    """源单元格在 openpyxl 层面的值：公式取 data_only 视图的缓存；ISO 日期文本取其转换后的序列值。"""
    key = _key(r, c)
    if key in src.raw.formula:
        vc = src.ws_values._cells.get((r, c)) if src.ws_values is not None else None
        return vc.value if vc is not None else None
    return sc.value if sc is not None else None


# ----------------------------------------------------------------------------
# 文件名与目录
# ----------------------------------------------------------------------------
def _safe_part(s: str, maxlen: int) -> str:
    s = _ILLEGAL_NAME_RE.sub("_", s).strip().rstrip(" .")
    s = s[:maxlen].rstrip(" .")
    return s or "未命名"


def output_filename(prefix: str, stem: str, sheet: str, suffix: str) -> str:
    sheet_part = _safe_part(sheet, 40)
    fixed = len(prefix) + 1 + 1 + len(sheet_part) + 1 + len(suffix) + 5
    stem_part = _safe_part(stem, max(10, min(80, 140 - fixed)))
    return f"{prefix}_{stem_part}_{sheet_part}_{suffix}.xlsx"


def _create_tmp_batch(out_root: Path):
    """创建本次批次的临时目录 _tmp_时间戳（互斥创建，冲突自动追加序号）。
    返回 (临时目录, 批次名)。正式目录名 = 批次名，发布时通过同目录重命名完成。"""
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    for n in range(1, 10000):
        name = stamp if n == 1 else f"{stamp}_{n}"
        candidate = out_root / f"_tmp_{name}"
        try:
            candidate.mkdir()
            return candidate, name
        except FileExistsError:
            continue
        except Exception as e:
            raise OutputError("无法在输出目录中创建本次批次目录（可能不可写）。", f"{candidate} | {type(e).__name__}: {e}") from None
    raise OutputError("无法创建唯一的结果批次目录（同名目录过多）。", str(out_root))


def _publish_batch(tmp_dir: Path) -> Path:
    """把临时批次目录在同一父目录内原子重命名为正式目录（去掉 _tmp_ 前缀）。"""
    parent = tmp_dir.parent
    base = tmp_dir.name[len("_tmp_"):]
    for n in range(1, 10000):
        name = base if n == 1 else f"{base}_{n}"
        try:
            target = parent / name
            os.rename(tmp_dir, target)
            return target
        except FileExistsError:
            continue
    raise OutputError("无法发布结果目录（正式目录名冲突过多）。", str(parent / base))


def _remove_tree(path: Path, out_root: Path) -> None:
    """只清理本次运行在输出根目录下创建的临时目录。"""
    try:
        rp = path.resolve()
        if rp.parent == out_root.resolve() and rp.name.startswith("_tmp_") and rp.is_dir():
            shutil.rmtree(rp, ignore_errors=True)
    except Exception:
        pass


# ----------------------------------------------------------------------------
# 4. 一次完整匹配
# ----------------------------------------------------------------------------
@dataclass
class MatchConfig:
    file_a: str
    sheet_a: str
    file_b: str
    sheet_b: str
    base: str = "A"                 # 'A' 或 'B'
    out_root: str = str(BASE_DIR / DEFAULT_OUT_DIRNAME)
    output_only_a: bool = False
    output_only_b: bool = False
    save_report: bool = True


@dataclass
class RunResult:
    ok: bool = False
    status: str = "FAIL"
    message: str = ""               # 失败原因（成功时为空或提示）
    details: str = ""
    output_dir: str = ""
    report_path: str = ""
    stats_text: str = ""
    elapsed: float = 0.0
    warnings: list = field(default_factory=list)
    log: list = field(default_factory=list)
    zero_intersection: bool = False
    error_code: str = ""
    n_a: object = None
    n_b: object = None
    n_inter: object = None
    n_only_a: object = None
    n_only_b: object = None
    header_a: str = ""
    header_b: str = ""



# ----------------------------------------------------------------------------
# 5. 一次完整匹配（核心入口，与 GUI 解耦）
# ----------------------------------------------------------------------------
def _source_warnings(src: SourceSheet) -> list:
    out = []
    if src.hidden_rows:
        out.append(f"文件{src.label}工作表“{src.title}”存在 {src.hidden_rows} 个隐藏的数据行；本工具按全部有效数据行处理，输出行全部可见。")
    if src.active_filter:
        out.append(f"文件{src.label}工作表“{src.title}”存在活动筛选状态；本工具按筛选前的全部有效数据行处理。")
    elif src.has_autofilter:
        out.append(f"文件{src.label}工作表“{src.title}”存在自动筛选区域；输出文件按实际输出数据范围重建筛选区域，不继承筛选状态。")
    if src.hidden_cols:
        out.append(f"文件{src.label}工作表“{src.title}”的数据列中存在隐藏列；隐藏状态不保留，数据完整输出。")
    n_blank = src.blank_rows_interior + src.blank_rows_trailing
    if n_blank:
        out.append(f"文件{src.label}工作表“{src.title}”忽略完全空白行 {n_blank} 个。")
    return out


def _source_report_lines(src: SourceSheet) -> list:
    return [
        f"输入文件{src.label}：{src.path}",
        f"工作表：{src.title}",
        f"表头行号：第 {src.header_row} 行",
        f"TrgID 列位置：第 {get_column_letter(src.trgid_col)} 列（表头文字：{src.header_text.strip()}）",
        f"有效事件数：{len(src.ids)}",
        f"有效数据列数：{src.n_cols}（{get_column_letter(src.first_col)} 列 ~ {get_column_letter(src.last_col)} 列）",
        f"空白行数量：{src.blank_rows_interior + src.blank_rows_trailing}（完全空白行，已忽略）",
        f"重复编号数量：0（如存在重复编号，运行已停止，不会输出）",
        f"非法编号数量：0（如存在非法编号，运行已停止，不会输出）",
        f"SHA-256：{src.sha256}",
    ]


def _build_report(cfg: MatchConfig, stats: dict, checks: list, res: RunResult, elapsed: float, batch_name: str) -> str:
    src_a, src_b = stats["src_a"], stats["src_b"]
    lines = []
    add = lines.append
    add(APP_TITLE)
    add("=" * 60)
    add("")
    add(f"运行时间：{dt.datetime.now():%Y-%m-%d %H:%M:%S}")
    add(f"程序版本：V{APP_VERSION}")
    add(f"运行耗时：{elapsed:.2f} 秒")
    add("最终状态：PASS" + ("（附警告）" if res.warnings else ""))
    add("")
    add("---------- 文件 A ----------")
    lines.extend(_source_report_lines(src_a))
    add("")
    add("---------- 文件 B ----------")
    lines.extend(_source_report_lines(src_b))
    add("")
    add("---------- 匹配统计 ----------")
    add(f"基础参照：文件{cfg.base}（两个交集结果统一按其原始事件顺序排列）")
    add(f"共同事件数量：{stats['inter']}")
    add(f"A 独有事件数量：{stats['only_a']}")
    add(f"B 独有事件数量：{stats['only_b']}")
    add(f"A 匹配率：{stats['rate_a']}（交集 / A 有效事件数）")
    add(f"B 匹配率：{stats['rate_b']}（交集 / B 有效事件数）")
    add("")
    add("---------- 公式与格式 ----------")
    add(f"公式处理：待输出区域检出公式单元格 文件A {stats['f_a']} 个、文件B {stats['f_b']} 个，"
        f"全部以缓存计算值写出；空字符串缓存 文件A {stats['fe_a']} 个、文件B {stats['fe_b']} 个（按空白写出）。"
        f"缓存值的新鲜度未经程序验证。")
    if res.warnings:
        add("隐藏行及筛选检查：" + "；".join(res.warnings))
    else:
        add("隐藏行及筛选检查：未发现隐藏行、活动筛选或隐藏列。")
    epoch_name = "1904" if src_a.epoch == MAC_EPOCH else "1900"
    add(f"格式保留情况：数据列与列顺序、字体、填充、边框、对齐、数字格式、列宽、行高、"
        f"工作簿默认字体、颜色主题、{epoch_name} 日期系统均已复制；"
        f"TrgID 列输出应用文本格式（@）。"
        f"默认样式对齐：{'已按源文件默认字体对齐' if stats['default_aligned'] else '未能对齐（使用 openpyxl 默认样式，已如实报告）'}；"
        f"样式复制方式：{'私有样式表映射' if stats['private_style'] else '公开接口回退'}。")
    add("")
    add("---------- 实际输出 ----------")
    add(f"结果目录：交集结果\\{batch_name}")
    for o in stats["outputs"]:
        add(f"  {o['name']}：{o['rows']} 行数据（{o['kind']}）")
    if cfg.save_report:
        add(f"  {REPORT_FILENAME}")
    add("")
    add("---------- 验收项目 ----------")
    for name, state in checks:
        add(f"{name}：{state}")
    add("")
    add("---------- 已知限制及警告 ----------")
    if res.warnings:
        for w in res.warnings:
            add(f"警告：{w}")
    else:
        add("本次运行无警告。")
    add("限制 1：图表、图片、宏、数据透视表、条件格式等复杂 Excel 对象不复制。")
    add("限制 2：公式输出为其缓存计算值，缓存值新鲜度未经程序验证；活动公式一律不复制。")
    add("限制 3：输入 TrgID 合法仅代表当前文件内检查通过，不能证明该编号在更早的数据处理环节未发生精度损失。")
    add("限制 4：隐藏行/列的隐藏状态不保留，输出数据行全部可见。")
    add("限制 5：不复制表头之前的标题/说明行，不复制未选中的其他工作表。")
    add("")
    add("最终验收结论：PASS")
    return "\n".join(lines) + "\n"


def run_match(cfg: MatchConfig, progress=None) -> RunResult:
    """核心入口：前置检查 → 读取校验 → 集合计算 → 公式缓存检查 → 临时批次生成 →
    回读验收 → 对齐核验 → 输入完整性复核 → 报告 → 发布。可预期错误一律以 RunResult 返回。"""
    require_openpyxl()
    t0 = time.perf_counter()
    res = RunResult()
    log = res.log

    def say(msg):
        log.append(msg)
        if progress:
            try:
                progress(msg)
            except Exception:
                pass

    tmp_dir = None
    out_root = Path(cfg.out_root) if cfg.out_root else BASE_DIR / DEFAULT_OUT_DIRNAME
    published = False
    try:
        # ---- 前置检查 ----
        if cfg.base not in ("A", "B"):
            raise SyncError("基础参照必须是文件 A 或文件 B。")
        pa, pb = Path(cfg.file_a), Path(cfg.file_b)
        if _same_path(pa, pb) and cfg.sheet_a == cfg.sheet_b:
            raise InputError(
                "文件 A 与文件 B 是同一文件的同一工作表，禁止与自身匹配。",
                "如需比较同一工作簿的不同工作表，请在 A、B 中分别选择两个不同的工作表。",
            )
        if _same_path(out_root, pa) or _same_path(out_root, pb):
            raise InputError("输出目录不能与输入文件路径相同。", str(out_root))
        if out_root.exists() and not out_root.is_dir():
            raise OutputError("输出目录路径已被一个文件占用，不是目录。", str(out_root))
        try:
            out_root.mkdir(parents=True, exist_ok=True)
            test_file = out_root / ".write_test"
            test_file.write_text("", encoding="ascii")
            test_file.unlink()
        except SyncError:
            raise
        except Exception as e:
            raise OutputError("输出目录不可写，无法创建或写入。", f"{out_root} | {type(e).__name__}: {e}") from None

        # ---- 读取与校验 ----
        say("阶段 1/5：读取并校验文件 A …")
        src_a = load_source("A", pa, cfg.sheet_a, say)
        say(f"文件 A 校验通过：有效事件 {len(src_a.ids)}，数据列 {src_a.n_cols}，表头第 {src_a.header_row} 行。")
        say("阶段 1/5：读取并校验文件 B …")
        src_b = load_source("B", pb, cfg.sheet_b, say)
        say(f"文件 B 校验通过：有效事件 {len(src_b.ids)}，数据列 {src_b.n_cols}，表头第 {src_b.header_row} 行。")
        res.n_a, res.n_b = len(src_a.ids), len(src_b.ids)
        res.header_a = f"第 {src_a.header_row} 行 / {get_column_letter(src_a.trgid_col)} 列（{src_a.header_text.strip()}）"
        res.header_b = f"第 {src_b.header_row} 行 / {get_column_letter(src_b.trgid_col)} 列（{src_b.header_text.strip()}）"

        # ---- 集合计算 ----
        say(f"阶段 2/5：计算交集与差集（基础参照：文件{cfg.base}）…")
        base, other = (src_a, src_b) if cfg.base == "A" else (src_b, src_a)
        other_ids = set(other.ids)
        ordered = [tid for tid in base.ids if tid in other_ids]
        set_a, set_b = set(src_a.ids), set(src_b.ids)
        inter = set_a & set_b
        rows_a = [src_a.row_of[tid] for tid in ordered]
        rows_b = [src_b.row_of[tid] for tid in ordered]
        only_a = [r for r, tid in zip(src_a.rows, src_a.ids) if tid not in set_b]
        only_b = [r for r, tid in zip(src_b.rows, src_b.ids) if tid not in set_a]
        if not (len(src_a.ids) == len(inter) + len(only_a) and len(src_b.ids) == len(inter) + len(only_b)):
            raise VerificationError("集合数量恒等关系不成立（程序内部错误）。")
        res.n_inter, res.n_only_a, res.n_only_b = len(inter), len(only_a), len(only_b)
        res.zero_intersection = not ordered
        if not ordered:
            res.warnings.append("交集为 0：两个文件没有任何共同事件。已输出仅含原始表头的交集文件。")
        say(f"共同事件 {len(inter)}；A 独有 {len(only_a)}；B 独有 {len(only_b)}。")
        res.warnings.extend(_source_warnings(src_a))
        res.warnings.extend(_source_warnings(src_b))

        # ---- 公式缓存检查 ----
        say("阶段 3/5：检查待输出单元格的公式缓存 …")
        plan_a = sorted(set(rows_a) | (set(only_a) if cfg.output_only_a else set()))
        plan_b = sorted(set(rows_b) | (set(only_b) if cfg.output_only_b else set()))
        check_formula_caches(src_a, plan_a)
        check_formula_caches(src_b, plan_b)

        # ---- 临时批次 ----
        tmp_dir, batch_name = _create_tmp_batch(out_root)
        say(f"本次批次临时目录：{tmp_dir.name}（验收通过后发布为 {batch_name}）")

        tasks = [(src_a, rows_a, "A", "交集"), (src_b, rows_b, "B", "交集")]
        if cfg.output_only_a:
            tasks.append((src_a, only_a, "A", "独有"))
            if not only_a:
                res.warnings.append("A 独有事件为 0：已生成仅含表头的 A 独有文件。")
        if cfg.output_only_b:
            tasks.append((src_b, only_b, "B", "独有"))
            if not only_b:
                res.warnings.append("B 独有事件为 0：已生成仅含表头的 B 独有文件。")

        outputs = []
        used_names = set()
        for src, rows, label, suffix in tasks:
            name = output_filename(label, src.path.stem, src.title, suffix)
            key = name.lower()
            if key in used_names:
                raise OutputError("输出文件名称冲突（两个输入文件同名且工作表同名）。", name)
            used_names.add(key)
            dest = tmp_dir / name
            if _same_path(dest, pa) or _same_path(dest, pb):
                raise OutputError("输出文件路径与输入文件相同，已阻止。", str(dest))
            say(f"阶段 4/5：生成 {name} …")
            info = build_output(src, rows, dest)
            src.n_formula_converted += info["n_formula"]
            src.n_formula_empty_str += info["n_empty"]
            say(f"  已生成（{len(rows)} 行数据）。")
            outputs.append({"name": name, "src": src, "rows": rows, "info": info,
                            "dest": dest, "kind": suffix, "ids": None})

        # ---- 回读验收 ----
        say("阶段 4/5：回读验收（重新打开输出文件逐单元格比对）…")
        for o in outputs:
            o["ids"] = verify_output_file(o["dest"], o["src"], o["rows"], o["info"])
            say(f"  回读验收通过：{o['name']}")

        outs_a = [o for o in outputs if o["kind"] == "交集" and o["src"] is src_a]
        outs_b = [o for o in outputs if o["kind"] == "交集" and o["src"] is src_b]
        ids_a, ids_b = outs_a[0]["ids"], outs_b[0]["ids"]
        if ids_a != ids_b:
            raise VerificationError("两个交集文件的 TrgID 序列不一致，逐行对齐失败。", "本次结果不会发布。")
        if ids_a != ordered:
            raise VerificationError("交集文件的事件顺序与基础参照文件不一致。")
        if set(ids_a) != inter or len(ids_a) != len(inter):
            raise VerificationError("交集文件内容与集合计算结果不一致。")
        for o in outputs:
            if o["kind"] == "独有":
                expect = [o["src"].ids[o["src"].rows.index(r)] for r in o["rows"]]
                if o["ids"] != expect:
                    raise VerificationError(f"独有事件文件 {o['name']} 的内容或顺序与预期不一致。")

        # ---- 输入文件完整性复核 ----
        say("阶段 5/5：复核输入文件完整性并发布 …")
        if sha256_file(pa) != src_a.sha256:
            raise PublishError("输入文件 A 在运行期间发生了变化，已停止发布本次结果。", str(pa))
        if sha256_file(pb) != src_b.sha256:
            raise PublishError("输入文件 B 在运行期间发生了变化，已停止发布本次结果。", str(pb))

        elapsed = time.perf_counter() - t0
        stats = {
            "src_a": src_a, "src_b": src_b,
            "inter": len(inter), "only_a": len(only_a), "only_b": len(only_b),
            "rate_a": _fmt_pct(len(inter), len(src_a.ids)),
            "rate_b": _fmt_pct(len(inter), len(src_b.ids)),
            "f_a": src_a.n_formula_converted, "f_b": src_b.n_formula_converted,
            "fe_a": src_a.n_formula_empty_str, "fe_b": src_b.n_formula_empty_str,
            "outputs": [{"name": o["name"], "rows": len(o["rows"]), "kind": o["kind"]} for o in outputs],
            "default_aligned": outputs[0]["info"]["default_aligned"],
            "private_style": outputs[0]["info"]["private_style"],
        }
        checks = [
            ("TrgID 类型及精度（全部为 17 位 ASCII 数字文本）", "通过"),
            ("重复编号检查（A、B 内部分别唯一）", "通过"),
            ("集合数量一致性（有效数 = 交集 + 独有）", "通过"),
            ("交集完整性与差集互斥", "通过" + ("（零交集）" if not ordered else "")),
            ("两个交集文件 TrgID 逐行对齐", "通过"),
            ("完整行数据一致性（回读逐单元格比对，数值位级一致）", "通过"),
            ("列名称及列顺序保持", "通过"),
            ("基本格式一致性（字体/填充/边框/对齐/数字格式/列宽/行高/主题）", "通过"),
            ("公式缓存有效性及转换", f"通过（A {stats['f_a']} 个、B {stats['f_b']} 个转为缓存值）"),
            ("输出文件可重新打开（ZIP 结构校验）", "通过"),
            ("原始输入文件完整性（SHA-256 运行前后一致）", "通过"),
            ("输出覆盖保护（全新时间戳批次目录）", "通过"),
        ]
        if cfg.save_report:
            report = _build_report(cfg, stats, checks, res, elapsed, batch_name)
            try:
                (tmp_dir / REPORT_FILENAME).write_text(report, encoding="utf-8-sig")
            except Exception as e:
                raise OutputError("写入匹配报告失败。", f"{type(e).__name__}: {e}") from None

        res.stats_text = "\n".join([
            f"A有效事件：{res.n_a}    B有效事件：{res.n_b}",
            f"共同事件：{res.n_inter}    A独有：{res.n_only_a}",
            f"B独有：{res.n_only_b}    逐行对齐：PASS",
            f"A匹配率：{stats['rate_a']}    B匹配率：{stats['rate_b']}",
            f"输出目录：交集结果\\{batch_name}",
            f"耗时：{elapsed:.2f} 秒",
        ])

        final_dir = _publish_batch(tmp_dir)
        published = True
        res.ok = True
        res.status = "PASS"
        res.output_dir = str(final_dir)
        res.report_path = str(final_dir / REPORT_FILENAME) if cfg.save_report else ""
        say(f"全部验收通过，结果已发布：{final_dir}")
        if res.zero_intersection:
            say("注意：交集为 0，请确认所选工作表是否正确。")

    except SyncError as e:
        res.status = "FAIL"
        res.message = e.message
        res.details = e.details
        res.error_code = e.error_code
        say(f"失败：{e.message}")
    except Exception as e:
        res.status = "FAIL"
        res.message = "发生未预期的程序错误，本次未输出任何正式结果。"
        res.details = f"{type(e).__name__}: {e}"
        res.error_code = "E_UNEXPECTED"
        log.append(traceback.format_exc())
    finally:
        res.elapsed = time.perf_counter() - t0
        if not published and tmp_dir is not None:
            _remove_tree(tmp_dir, out_root)
    return res


# ----------------------------------------------------------------------------
# 6. 命令行入口
# ----------------------------------------------------------------------------
def _check_env() -> int:
    print(APP_TITLE)
    print(f"Python：{sys.version.split()[0]}（{sys.executable}）")
    if openpyxl is None:
        print(f"openpyxl：缺失（{OPENPYXL_ERROR}）")
        print("请安装：python -m pip install openpyxl")
        return 1
    print(f"openpyxl：{openpyxl.__version__}")
    try:
        import tkinter
        print(f"tkinter：Tk {tkinter.TkVersion}")
    except Exception as e:
        print(f"tkinter：缺失（{e}）—— 图形界面无法启动，可使用 --cli 命令行模式")
        return 1
    print("环境检查通过。")
    return 0


def _run_cli(argv: list) -> int:
    parser = argparse.ArgumentParser(
        prog="TrgID_Sync.py",
        description=f"{APP_TITLE}（命令行模式；不带参数运行则启动图形界面）",
    )
    parser.add_argument("--cli", nargs=4, metavar=("文件A", "工作表A", "文件B", "工作表B"),
                        help="执行一次匹配，例如：--cli a.xlsx Sheet1 b.xlsx Results")
    parser.add_argument("--base", choices=("A", "B"), default="A", help="基础参照（默认 A）")
    parser.add_argument("--only-a", action="store_true", help="输出 A 独有事件")
    parser.add_argument("--only-b", action="store_true", help="输出 B 独有事件")
    parser.add_argument("--out", default=None, help="输出根目录（默认：程序所在目录\\交集结果）")
    parser.add_argument("--no-report", action="store_true", help="不保存匹配报告")
    args = parser.parse_args(argv)
    if not args.cli:
        parser.print_help()
        return 2
    cfg = MatchConfig(
        file_a=args.cli[0], sheet_a=args.cli[1], file_b=args.cli[2], sheet_b=args.cli[3],
        base=args.base, output_only_a=args.only_a, output_only_b=args.only_b,
        save_report=not args.no_report,
        out_root=args.out or str(BASE_DIR / DEFAULT_OUT_DIRNAME),
    )
    res = run_match(cfg, progress=lambda m: print(m, flush=True))
    print()
    if res.stats_text:
        print(res.stats_text)
    print()
    for w in res.warnings:
        print(f"警告：{w}")
    if res.status == "FAIL":
        print(f"最终状态：FAIL（错误代码 {res.error_code}）")
        print(res.message)
        if res.details:
            print(res.details)
        return 1
    print("最终状态：PASS")
    if res.output_dir:
        print(f"结果目录：{res.output_dir}")
    return 0


# ----------------------------------------------------------------------------
# 7. 图形界面
# ----------------------------------------------------------------------------
def _run_gui() -> int:
    try:
        import queue
        import threading
        import tkinter as tk
        from tkinter import ttk, filedialog, messagebox
    except Exception as e:
        print(f"无法导入 tkinter 图形库：{type(e).__name__}: {e}", file=sys.stderr)
        print("图形界面无法启动。可运行 --check-env 检查环境，或使用 --cli 命令行模式。", file=sys.stderr)
        return 1

    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass

    UI_FONT = "Microsoft YaHei UI"
    XLSX_TYPES = [("Excel 工作簿 (*.xlsx)", "*.xlsx"), ("所有文件", "*.*")]

    class App:
        def __init__(self, root):
            self.root = root
            self.q = queue.Queue()
            self.worker = None
            self.last_res = None
            self._closing = False

            root.title(APP_TITLE)
            root.minsize(860, 700)
            try:
                ttk.Style().theme_use("vista")
            except Exception:
                pass
            style = ttk.Style()
            for opt in (".", "TLabel", "TButton", "TCheckbutton", "TRadiobutton",
                        "TCombobox", "TEntry", "TLabelframe.Label"):
                try:
                    style.configure(opt, font=(UI_FONT, 10))
                except Exception:
                    pass

            main = ttk.Frame(root, padding=(12, 10))
            main.pack(fill="both", expand=True)

            head = ttk.Frame(main)
            head.pack(fill="x", pady=(0, 6))
            ttk.Label(head, text=APP_TITLE, font=(UI_FONT, 12, "bold")).pack(side="left")
            ttk.Label(head, text="本地离线运行", foreground="#666666").pack(side="right")

            self.panels = {}
            for label in ("A", "B"):
                box = ttk.LabelFrame(main, text=f"文件 {label}", padding=(10, 6))
                box.pack(fill="x", pady=4)
                path_var = tk.StringVar()
                sheet_var = tk.StringVar()
                info_var = tk.StringVar(value="工作表：待选择      表头识别：待运行")
                row1 = ttk.Frame(box)
                row1.pack(fill="x")
                ttk.Label(row1, text="输入文件：").pack(side="left")
                ttk.Entry(row1, textvariable=path_var).pack(side="left", fill="x", expand=True, padx=(0, 6))
                ttk.Button(row1, text="浏览…", width=8, command=lambda w=label: self.browse(w)).pack(side="left")
                row2 = ttk.Frame(box)
                row2.pack(fill="x", pady=(4, 0))
                ttk.Label(row2, text="工作表：").pack(side="left")
                combo = ttk.Combobox(row2, textvariable=sheet_var, state="readonly", width=34)
                combo.pack(side="left", padx=(0, 12))
                ttk.Label(row2, textvariable=info_var, foreground="#444444").pack(side="left")
                for v in (path_var, sheet_var):
                    v.trace_add("write", self.on_setting_changed)
                self.panels[label] = {"path": path_var, "sheet": sheet_var,
                                      "info": info_var, "combo": combo}

            base_box = ttk.LabelFrame(main, text="基础参照", padding=(10, 6))
            base_box.pack(fill="x", pady=4)
            self.base_var = tk.StringVar(value="A")
            row = ttk.Frame(base_box)
            row.pack(fill="x")
            ttk.Radiobutton(row, text="文件 A", value="A", variable=self.base_var).pack(side="left")
            ttk.Radiobutton(row, text="文件 B", value="B", variable=self.base_var).pack(side="left", padx=(16, 0))
            ttk.Label(row, text="两个交集结果统一按基础参照文件的原始事件顺序排列",
                      foreground="#444444").pack(side="left", padx=(16, 0))
            self.base_var.trace_add("write", self.on_setting_changed)

            opt_box = ttk.LabelFrame(main, text="输出选项", padding=(10, 6))
            opt_box.pack(fill="x", pady=4)
            self.only_a = tk.BooleanVar(value=False)
            self.only_b = tk.BooleanVar(value=False)
            self.save_report = tk.BooleanVar(value=True)
            self.out_var = tk.StringVar(value=str(BASE_DIR / DEFAULT_OUT_DIRNAME))
            r1 = ttk.Frame(opt_box)
            r1.pack(fill="x")
            ttk.Checkbutton(r1, text="输出 A 独有事件", variable=self.only_a).pack(side="left")
            ttk.Checkbutton(r1, text="输出 B 独有事件", variable=self.only_b).pack(side="left", padx=(16, 0))
            ttk.Checkbutton(r1, text="保存匹配验收报告（匹配报告.txt）", variable=self.save_report).pack(side="left", padx=(16, 0))
            r2 = ttk.Frame(opt_box)
            r2.pack(fill="x", pady=(4, 0))
            ttk.Label(r2, text="输出目录：").pack(side="left")
            ttk.Entry(r2, textvariable=self.out_var).pack(side="left", fill="x", expand=True, padx=(0, 6))
            ttk.Button(r2, text="更改…", width=8, command=self.change_outdir).pack(side="left")
            for v in (self.only_a, self.only_b, self.save_report, self.out_var):
                v.trace_add("write", self.on_setting_changed)

            run_row = ttk.Frame(main)
            run_row.pack(fill="x", pady=8)
            self.state_var = tk.StringVar(value="待运行")
            self.run_btn = ttk.Button(run_row, text="开始匹配并输出", command=self.start)
            self.run_btn.pack(side="left")
            self.state_lbl = ttk.Label(run_row, textvariable=self.state_var, font=(UI_FONT, 10, "bold"))
            self.state_lbl.pack(side="left", padx=(16, 0))

            res_box = ttk.LabelFrame(main, text="运行结果", padding=(10, 6))
            res_box.pack(fill="both", expand=True, pady=4)
            stat = ttk.Frame(res_box)
            stat.pack(fill="x")
            self.stat_vars = {k: tk.StringVar(value="—") for k in
                              ("a", "b", "inter", "only_a", "only_b", "align")}

            def cell(caption, var, col, row_):
                ttk.Label(stat, text=caption).grid(row=row_, column=col * 2, sticky="e", padx=(12 if col else 0, 4))
                ttk.Label(stat, textvariable=var, font=(UI_FONT, 10, "bold"),
                          foreground="#1F4E78").grid(row=row_, column=col * 2 + 1, sticky="w")

            cell("A 有效事件：", self.stat_vars["a"], 0, 0)
            cell("B 有效事件：", self.stat_vars["b"], 1, 0)
            cell("共同事件：", self.stat_vars["inter"], 2, 0)
            cell("A 独有：", self.stat_vars["only_a"], 0, 1)
            cell("B 独有：", self.stat_vars["only_b"], 1, 1)
            cell("逐行对齐：", self.stat_vars["align"], 2, 1)

            self.log = tk.Text(res_box, height=10, state="disabled", font=("Consolas", 9),
                               background="#FAFAFA", relief="solid", borderwidth=1)
            self.log.pack(fill="both", expand=True, pady=(6, 4))
            btn_row = ttk.Frame(res_box)
            btn_row.pack(fill="x")
            self.open_btn = ttk.Button(btn_row, text="打开结果目录", command=self.open_outdir, state="disabled")
            self.open_btn.pack(side="left")
            self.copy_btn = ttk.Button(btn_row, text="复制运行统计", command=self.copy_stats, state="disabled")
            self.copy_btn.pack(side="left", padx=(8, 0))

            root.after(80, self.poll)
            root.protocol("WM_DELETE_WINDOW", self.on_close)

        # ---- 事件处理 ----
        def on_setting_changed(self, *_):
            if self.last_res is not None and not (self.worker and self.worker.is_alive()):
                self.state_var.set(f"设置已修改 —— 以上为上次运行结果（{self.last_res.status}），请重新运行")

        def browse(self, which):
            path = filedialog.askopenfilename(title=f"选择文件 {which}", initialdir=str(BASE_DIR),
                                              filetypes=XLSX_TYPES, parent=self.root)
            if not path:
                return
            self.panels[which]["path"].set(path)
            threading.Thread(target=self.load_sheets, args=(which, path), daemon=True).start()

        def load_sheets(self, which, path):
            try:
                wb = load_workbook(os.fspath(path), read_only=True, keep_links=False)
                names = list(wb.sheetnames)
                wb.close()
                self.q.put(("sheets", (which, names, "")))
            except Exception as e:
                self.q.put(("sheets", (which, [], f"{type(e).__name__}: {e}")))

        def apply_sheets(self, payload):
            which, names, err = payload
            panel = self.panels[which]
            if err:
                panel["info"].set("工作表：读取失败      表头识别：—")
                messagebox.showerror(f"文件 {which} 无法读取", f"无法读取工作表列表：\n{err}", parent=self.root)
                return
            if not names:
                panel["info"].set("工作表：无      表头识别：—")
                messagebox.showerror(f"文件 {which}", "该文件没有任何工作表。", parent=self.root)
                return
            panel["combo"].config(values=names)
            panel["info"].set(f"工作表：共 {len(names)} 个      表头识别：待运行")
            current = panel["sheet"].get()
            if len(names) == 1:
                panel["sheet"].set(names[0])
            elif current not in names:
                panel["sheet"].set("")

        def change_outdir(self):
            d = filedialog.askdirectory(title="选择输出目录", initialdir=str(BASE_DIR), parent=self.root)
            if d:
                self.out_var.set(d)

        def start(self):
            if self.worker and self.worker.is_alive():
                return
            pa = self.panels["A"]["path"].get().strip()
            pb = self.panels["B"]["path"].get().strip()
            sa = self.panels["A"]["sheet"].get().strip()
            sb = self.panels["B"]["sheet"].get().strip()
            problems = []
            if not pa or not pb:
                problems.append("请先选择文件 A 和文件 B。")
            if not sa or not sb:
                problems.append("请先为文件 A、B 各选择一个工作表。")
            if problems:
                messagebox.showwarning("无法运行", "\n".join(problems), parent=self.root)
                return
            cfg = MatchConfig(
                file_a=pa, sheet_a=sa, file_b=pb, sheet_b=sb,
                base=self.base_var.get(),
                out_root=self.out_var.get().strip() or str(BASE_DIR / DEFAULT_OUT_DIRNAME),
                output_only_a=self.only_a.get(), output_only_b=self.only_b.get(),
                save_report=self.save_report.get(),
            )
            self.run_btn.config(state="disabled")
            self.open_btn.config(state="disabled")
            self.copy_btn.config(state="disabled")
            self.state_var.set("运行中 …（处理大文件时界面可能短暂停顿）")
            self._append_log("---- 新的运行开始 ----")
            for k in self.stat_vars:
                self.stat_vars[k].set("—")

            def progress(msg):
                self.q.put(("log", msg))

            def work():
                try:
                    res = run_match(cfg, progress)
                except Exception as e:
                    res = RunResult(status="FAIL", message="发生未预期的程序错误。",
                                    details=f"{type(e).__name__}: {e}", error_code="E_UNEXPECTED")
                self.q.put(("done", res))

            self.worker = threading.Thread(target=work, daemon=True)
            self.worker.start()

        def finish(self, res):
            self.last_res = res
            for k, v in (("a", res.n_a), ("b", res.n_b), ("inter", res.n_inter),
                         ("only_a", res.n_only_a), ("only_b", res.n_only_b)):
                self.stat_vars[k].set("—" if v is None else str(v))
            if res.status == "PASS":
                self.stat_vars["align"].set("PASS（零交集）" if res.zero_intersection else "PASS")
                self.state_var.set("PASS —— 匹配完成，验收通过" if not res.zero_intersection
                                   else "PASS（注意：交集为 0）")
                self.open_btn.config(state="normal")
                self.copy_btn.config(state="normal")
                for which in ("A", "B"):
                    info = res.header_a if which == "A" else res.header_b
                    if info:
                        self.panels[which]["info"].set(
                            f"工作表：{self.panels[which]['sheet'].get()}      表头识别：{info}")
                self._append_log("---- 运行结束：PASS ----")
            else:
                self.stat_vars["align"].set("未完成独立验收")
                self.state_var.set("FAIL —— 匹配未完成，未发布任何结果")
                self._append_log(f"错误（{res.error_code}）：{res.message}")
                if res.details:
                    self._append_log(res.details)
                self._append_log("---- 运行结束：FAIL ----")
            self.run_btn.config(state="normal")

        def open_outdir(self):
            if self.last_res and self.last_res.output_dir:
                try:
                    os.startfile(self.last_res.output_dir)
                except Exception as e:
                    messagebox.showerror("无法打开目录", f"{type(e).__name__}: {e}", parent=self.root)

        def copy_stats(self):
            if not self.last_res:
                return
            text = self.last_res.stats_text or ""
            if self.last_res.status == "FAIL":
                text = f"最终状态：FAIL\n{self.last_res.message}\n{self.last_res.details}"
            try:
                self.root.clipboard_clear()
                self.root.clipboard_append(text)
                messagebox.showinfo("已复制", "运行统计已复制到剪贴板。", parent=self.root)
            except Exception as e:
                messagebox.showerror("复制失败", f"{type(e).__name__}: {e}", parent=self.root)

        def on_close(self):
            self._closing = True
            self.root.destroy()

        def poll(self):
            if self._closing:
                return
            try:
                while True:
                    kind, payload = self.q.get_nowait()
                    if kind == "log":
                        self._append_log(payload)
                    elif kind == "sheets":
                        self.apply_sheets(payload)
                    elif kind == "done":
                        self.finish(payload)
            except queue.Empty:
                pass
            self.root.after(80, self.poll)

        def _append_log(self, text):
            self.log.config(state="normal")
            self.log.insert("end", text + "\n")
            self.log.see("end")
            self.log.config(state="disabled")

    root = tk.Tk()
    App(root)
    root.mainloop()
    return 0


# ----------------------------------------------------------------------------
# 8. 程序入口
# ----------------------------------------------------------------------------
def main(argv=None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    if "--check-env" in args:
        return _check_env()
    if "--cli" in args:
        return _run_cli(args)
    return _run_gui()


if __name__ == "__main__":
    sys.exit(main())
