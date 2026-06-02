#!/usr/bin/env python3
"""
DOCX ICD to XLSX Converter v2.0
================================
将 RS-422 接口控制文档 (ICD) 的 .docx 文件解析并转换为结构化的 .xlsx 参数表。

支持:
  - 总表（含"数据帧名"）→ 字节-信号映射表
  - 子表（含"信号名"/"信号范围"/"分辨率"/"精度"/"比例尺"）
    - 数值型：比例尺含公式，长度由 LSB/MSB 位跨度决定
    - 布尔型：每位独立布尔参数
    - 枚举型：连续相同描述的位组成枚举组

用法:
    python convert_icd.py <docx_path> <template_xlsx_path> <output_xlsx_path>

依赖:
    python-docx, openpyxl
"""

import os
import sys
import re
import logging
from typing import List, Optional, Tuple, Dict

# 强制 Python >= 3.6 检查
if sys.version_info < (3, 6):
    sys.exit("错误: 需要 Python >= 3.6，当前版本: %s" % sys.version)

from docx import Document
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# 日志配置
# ---------------------------------------------------------------------------
import io

# 确保控制台输出使用 UTF-8 编码（Windows 兼容）
for _stream_name in ('stdout', 'stderr'):
    _stream = getattr(sys, _stream_name)
    try:
        _buf = _stream.buffer
        setattr(sys, _stream_name, io.TextIOWrapper(_buf, encoding='utf-8', errors='replace'))
    except (AttributeError, ValueError):
        pass  # 非控制台环境（如 IDE），保持默认

logging.basicConfig(
    level=logging.INFO,
    format="%(levelname)s: %(message)s",
    handlers=[
        logging.StreamHandler(sys.stderr),
    ],
)
log = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# 数据结构 (Python 3.6 兼容，不使用 dataclasses)
# ---------------------------------------------------------------------------

class BitDef:
    """单个位的定义"""
    def __init__(self, bit_num: int, label: str = "", description: str = ""):
        self.bit_num = bit_num
        self.label = label
        self.description = description


class SignalDef:
    """一个子表信号的所有信息"""
    def __init__(self, signal_name: str = "", signal_range: str = "-",
                 resolution: str = "-", accuracy: str = "-",
                 scale_formula: str = "-", scale_factor: str = "-",
                 notes: str = "", bits: Optional[List[BitDef]] = None,
                 start_byte: int = 0, unit: str = ""):
        self.signal_name = signal_name
        self.signal_range = signal_range
        self.resolution = resolution
        self.accuracy = accuracy
        self.scale_formula = scale_formula
        self.scale_factor = scale_factor
        self.notes = notes
        self.bits = bits if bits is not None else []
        self.start_byte = start_byte
        self.unit = unit


class MasterEntry:
    """总表中的一行字节-信号映射"""
    def __init__(self, byte_num: int, signal_name: str, description: str = "",
                 sub_table_ref: str = ""):
        self.byte_num = byte_num
        self.signal_name = signal_name
        self.description = description
        self.sub_table_ref = sub_table_ref


class ParamRow:
    """XLSX 中的一行参数数据"""
    def __init__(self, seq: int, param_name: str, data_type: str,
                 range_lower=0.0, range_upper=0.0,
                 start_byte: int = 0, start_bit: int = 0, length: int = 8,
                 lsb=0.0, offset=0.0, unit: str = "N/A",
                 precision=0.0, notes: str = ""):
        self.seq = seq
        self.param_name = param_name
        self.data_type = data_type
        self.range_lower = range_lower
        self.range_upper = range_upper
        self.start_byte = start_byte
        self.start_bit = start_bit
        self.length = length
        self.lsb = lsb
        self.offset = offset
        self.unit = unit
        self.precision = precision
        self.notes = notes


# ---------------------------------------------------------------------------
# 常量
# ---------------------------------------------------------------------------

RESERVED_KEYWORDS = {'备用', '备 用', '保留', '预留'}

HEADERS = [
    "序号", "参数名称", "数据类型", "范围下限", "范围上限",
    "起始字节", "起始位", "长度", "物理量还原LSB", "物理量还原偏置",
    "单位", "精度", "定义",
]

EXCEL_MAX_SHEET_NAME = 31


# ---------------------------------------------------------------------------
# 表格类型检测
# ---------------------------------------------------------------------------

def _table_has_text(table, *keywords: str) -> bool:
    """检查表是否包含任意关键字"""
    all_text = ""
    for row in table.rows:
        for cell in row.cells:
            all_text += cell.text
    for kw in keywords:
        if kw in all_text:
            return True
    return False


def detect_table_type(table) -> str:
    """检测表格类型: 'master' | 'sub_numeric' | 'sub_boolean'"""
    all_text = ""
    for row in table.rows:
        for cell in row.cells:
            all_text += cell.text

    # 总表识别
    if '数据帧名' in all_text:
        return 'master'

    # 子表识别
    if '信号名' in all_text and '比例尺' in all_text:
        # 检查比例尺是否有公式
        if re.search(r'Y\s*=', all_text, re.IGNORECASE):
            return 'sub_numeric'
        else:
            return 'sub_boolean'

    # 回退：如果含"信号名"但无"比例尺"，检查行10是否有公式
    if '信号名' in all_text:
        for row in table.rows:
            for cell in row.cells:
                if re.search(r'Y\s*=', cell.text, re.IGNORECASE):
                    return 'sub_numeric'
        return 'sub_boolean'

    return 'unknown'


# ---------------------------------------------------------------------------
# 文本提取辅助
# ---------------------------------------------------------------------------

def safe_cell_text(row, col_idx: int) -> str:
    """安全获取单元格文本（自动过滤单删除线和双删除线内容）"""
    return safe_cell_text_content(row, col_idx, skip_strikethrough=True)


def safe_cell_text_content(row, col_idx: int, skip_strikethrough: bool = False) -> str:
    """安全获取单元格文本，可选跳过删除线格式的文本。

    Word 文档中带有单删除线或双删除线的信息表示已废弃/不适用，
    根据规则不应填写到输出中。此函数在 skip_strikethrough=True 时
    遍历所有 run 并仅保留非删除线的文本。
    """
    try:
        cell = row.cells[col_idx]
    except IndexError:
        return ""

    if not skip_strikethrough:
        return cell.text.strip()

    # 遍历段落和 run，过滤删除线文本
    text_parts = []
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            # 跳过单删除线和双删除线标记的 run
            if run.font.strike or run.font.double_strike:
                continue
            text_parts.append(run.text)
    return ''.join(text_parts).strip()


def _find_row_with_label(table, label: str, start_row: int = 0, end_row: int = 20) -> int:
    """在表格中查找包含指定标签的行号"""
    for ri in range(start_row, min(end_row, len(table.rows))):
        row = table.rows[ri]
        for cell in row.cells:
            if label in cell.text:
                return ri
    return -1


def _get_value_col_for_sub_table(table) -> int:
    """确定子表中数值所在的列（信号名等值的列）。

    检测标签区域宽度：遍历标签行（row 6-12），若 col 3 与 col 1 文本相同
    （即 col 3 也在标签合并区域内），则值从 col 4 开始；否则从 col 3 开始。
    """
    for ri in range(6, min(13, len(table.rows))):
        row = table.rows[ri]
        if len(row.cells) > 3:
            c1 = safe_cell_text(row, 1)
            c3 = safe_cell_text(row, 3)
            if c1 and c3 and c1 == c3:
                return 4
    return 3


def _find_signal_name_in_table(table) -> str:
    """在子表中查找信号名。

    信号名在 Row 0（或 Row 0-1 合并），位于 col 3+ 中第一个非"信号名"标签的值。
    遍历所有列，跳过"信号名"/"信号说明"等标签词，取第一个有意义的文本。
    """
    rows = table.rows
    # 检查前2行
    for ri in range(min(3, len(rows))):
        row = rows[ri]
        for ci in range(3, min(len(row.cells), 14)):
            txt = safe_cell_text(row, ci)
            if txt and txt not in ('信号名', '信号名称', '信号说明', '') and not txt.startswith('版本'):
                # 清理文本（可能含换行符、括号残留）
                clean = txt.replace('\n', '').replace('\r', '').strip()
                clean = _clean_param_name(clean)
                if clean and len(clean) > 1:
                    return clean
    return ""


# ---------------------------------------------------------------------------
# 总表解析
# ---------------------------------------------------------------------------

def parse_master_table(table) -> Tuple[List[MasterEntry], Dict[str, int], str, str]:
    """解析总表，返回 (条目列表, {信号名: 字节号} 映射, 源, 目的)"""
    entries = []
    byte_map = {}
    source = ""
    destination = ""

    # ---- 从表头区域动态提取"源"和"目的"的值 ----
    # 扫描标签所在行，取标签右侧第一个不同于标签的单元格作为值
    for ri in range(min(10, len(table.rows))):
        row = table.rows[ri]
        nc = len(row.cells)
        for ci in range(min(nc, 8)):
            label = safe_cell_text(row, ci)
            if not label:
                continue
            # 源（排除"来源"）
            if '源' in label and '来' not in label and not source:
                for cj in range(ci + 1, min(nc, 13)):
                    val = safe_cell_text(row, cj)
                    if val and val != label:
                        source = val
                        break
            # 目的／目标
            if ('目的' in label or '目标' in label) and not destination:
                for cj in range(ci + 1, min(nc, 13)):
                    val = safe_cell_text(row, cj)
                    if val and val != label:
                        destination = val
                        break

    # ---- 从表头行动态检测字节列和信号名列 ----
    header_row = _find_row_with_label(table, '字节', 0, 15)
    if header_row < 0:
        header_row = 9  # 回退到固定位置

    hdr_nc = len(table.rows[header_row].cells)
    byte_pairs = []  # [(byte_col, sig_col), ...]
    for ci in range(hdr_nc):
        # 跳过已被合并单元格覆盖的相邻"字节"列（间距 ≤2 视为合并残留）
        if byte_pairs and ci - byte_pairs[-1][0] <= 2:
            continue
        hdr_text = safe_cell_text(table.rows[header_row], ci)
        if '字节' in hdr_text:
            # 在右侧 1~4 列内找"信号名"列
            sig_col = -1
            for cj in range(ci + 1, min(ci + 5, hdr_nc)):
                if '信号名' in safe_cell_text(table.rows[header_row], cj):
                    sig_col = cj
                    break
            if sig_col >= 0:
                byte_pairs.append((ci, sig_col))

    if not byte_pairs:
        # 兜底：至少有一个左侧 (0, 1) 对
        byte_pairs = [(0, 1)]

    data_start = header_row + 1

    # 查找数据结束位置（第一列含"备注"/"附注"的行之前）
    notes_row = len(table.rows)
    for ri in range(data_start, len(table.rows)):
        first_text = safe_cell_text(table.rows[ri], 0)
        if '备注' in first_text or '附注' in first_text:
            notes_row = ri
            break

    # ---- 按动态检测的列对解析数据行 ----
    for ri in range(data_start, notes_row):
        row = table.rows[ri]
        nc = len(row.cells)

        for byte_col, sig_col in byte_pairs:
            if nc <= byte_col:
                continue
            byte_str = safe_cell_text(row, byte_col)
            sig_name = safe_cell_text(row, sig_col) if nc > sig_col else ""
            if byte_str and sig_name and byte_str.isdigit():
                bn = int(byte_str)
                # 提取子表引用（如"表1-5-2-1"）
                desc = safe_cell_text(row, sig_col + 1) if nc > sig_col + 1 else ""
                ref_match = re.search(r'表[\d\-]+', desc)
                ref = ref_match.group(0) if ref_match else ""
                entries.append(MasterEntry(bn, sig_name, desc, ref))
                if sig_name not in byte_map:
                    byte_map[sig_name] = bn

    log.info("总表: 解析 %d 条字节-信号映射", len(entries))
    return entries, byte_map, source, destination


# ---------------------------------------------------------------------------
# 子表解析
# ---------------------------------------------------------------------------

def parse_sub_table_metadata(table, table_index: int) -> Optional[SignalDef]:
    """从子表中提取元数据（信号名、范围、精度、比例尺等）"""
    rows = table.rows
    val_col = _get_value_col_for_sub_table(table)

    signal_name = ""
    signal_range = "-"
    resolution = "-"
    accuracy = "-"
    scale_formula = "-"
    scale_factor = "-"
    unit = ""  # 显式单位（优先于从信号范围中提取的单位）

    # 先尝试从表头区域提取信号名
    signal_name = _find_signal_name_in_table(table)

    for ri in range(min(15, len(rows))):
        row = rows[ri]
        label_text = ""
        for cell in row.cells:
            label_text += cell.text

        # 根据标签确定行内容
        if '信号名' in label_text and not signal_name:
            signal_name = _find_signal_name_in_table(table)
        elif '信号范围' in label_text:
            signal_range = safe_cell_text(row, val_col) or "-"
        elif '分辨率' in label_text:
            resolution = safe_cell_text(row, val_col) or "-"
        elif '精度' in label_text:
            accuracy = safe_cell_text(row, val_col) or "-"
        elif '比例尺' in label_text:
            scale_formula = safe_cell_text(row, val_col) or "-"
        elif '比例系数' in label_text:
            scale_factor = safe_cell_text(row, val_col) or "-"
        elif '单位' in label_text and '源单位' not in label_text and '目标单位' not in label_text and '总师单位' not in label_text:
            unit = safe_cell_text(row, val_col) or ""

    if not signal_name:
        log.warning("表 %d: 未找到信号名（可能被删除线标记），跳过", table_index)
        return None

    return SignalDef(
        signal_name=signal_name,
        signal_range=signal_range,
        resolution=resolution,
        accuracy=accuracy,
        scale_formula=scale_formula,
        scale_factor=scale_factor,
        unit=unit,
    )


def find_bit_section(table):
    """找到位定义区域。

    返回: (start_row, end_row, bit_label_col, bit_desc_cols, right_bit_label_col, right_bit_desc_cols)
    其中 desc_cols 是 (label_col, desc_col) 元组列表

    对于不同格式:
    - 11列表: bit_label=col 1, desc_start=col 3 (col 3-10 都是desc)
    - 14列表左半: bit_label=col 1, desc=col 4; 右半: bit_label=col 8, desc=col 11
    """
    # 找"位"表头行
    bit_header_row = -1
    for ri in range(10, min(20, len(table.rows))):
        row = table.rows[ri]
        for cell in row.cells:
            if '位' in cell.text and ('说明' in row.cells[3].text if len(row.cells) > 3 else True):
                bit_header_row = ri
                break
        if bit_header_row >= 0:
            break

    if bit_header_row < 0:
        bit_header_row = 12  # 默认

    # 找"备注"或"附注"结束行
    notes_row = -1
    for ri in range(bit_header_row + 1, len(table.rows)):
        row = table.rows[ri]
        first_text = row.cells[0].text if row.cells else ''
        if '备注' in first_text or '附注' in first_text:
            notes_row = ri
            break

    if notes_row < 0:
        notes_row = len(table.rows)

    start_row = bit_header_row + 1
    end_row = notes_row
    nc = len(table.columns)

    # 确定列结构
    # bit_label_col: 位号所在列
    # desc_cols: [(bit_label_col, desc_col), ...] - 用于读取位描述的位置

    bit_positions = []  # list of (bit_label_col, desc_col)

    if nc >= 14:
        # 14列格式：左半 (bits 0-7) + 右半 (bits 8-15)
        # 左: bit_label=col 1, desc=col 4
        bit_positions.append((1, 4))
        # 右: bit_label=col 8, desc=col 11
        bit_positions.append((8, 11))
    elif nc == 13:
        # 13列格式：左半 (bits 0-7) + 右半 (bits 8-15)
        # 左: bit_label=col 1, desc=col 3
        bit_positions.append((1, 3))
        # 右: bit_label=col 7, desc=col 9
        bit_positions.append((7, 9))
    elif nc >= 11:
        # 11-12列格式：单个位块
        # bit_label=col 1, desc=col 3 (也可能在 col 3-10 都是合并的描述)
        bit_positions.append((1, 3))
    else:
        # 最小格式
        bit_positions.append((1, 3))

    return start_row, end_row, bit_positions


def extract_bit_number_from_label(label: str) -> Optional[int]:
    """从位标签提取数字。

    格式: '0（低）', '7（高）', '15(高)', '0', '15'
    """
    # 去掉括号内的内容
    clean = re.sub(r'[（(][^)）]*[)）]', '', label).strip()
    m = re.search(r'(\d+)', clean)
    if m:
        return int(m.group(1))
    return None


def parse_numeric_signal(signal: SignalDef, table, bit_section) -> List[ParamRow]:
    """解析数值型子表：通过 LSB/MSB 位标记确定长度"""
    start_row, end_row, bit_positions = bit_section

    # 扫描所有位行，找到 LSB 和 MSB 标记
    all_bits = []  # [(bit_num, desc)]
    lsb_bit = None
    msb_bit = None

    for ri in range(start_row, end_row):
        row = table.rows[ri]
        for lbl_col, desc_col in bit_positions:
            lbl = safe_cell_text(row, lbl_col)
            desc = safe_cell_text_content(row, desc_col, skip_strikethrough=True)

            bit_num = extract_bit_number_from_label(lbl)
            if bit_num is not None:
                all_bits.append(bit_num)
                # 检测 LSB/MSB 标记
                desc_upper = desc.upper().replace(' ', '')
                if 'LSB' in desc_upper:
                    lsb_bit = bit_num
                if 'MSB' in desc_upper:
                    msb_bit = bit_num

    # 如果没找到 LSB/MSB 标记（如 Y=X 简单信号），使用最小/最大位
    if lsb_bit is None and all_bits:
        lsb_bit = min(all_bits)
    if msb_bit is None and all_bits:
        msb_bit = max(all_bits)

    # 检测符号位（通常在 bit 0 标记为"符号位"）
    sign_bit = None
    for ri in range(start_row, end_row):
        row = table.rows[ri]
        for lbl_col, desc_col in bit_positions:
            lbl = safe_cell_text(row, lbl_col)
            desc = safe_cell_text_content(row, desc_col, skip_strikethrough=True)
            bit_num = extract_bit_number_from_label(lbl)
            if bit_num is not None and '符号' in desc:
                sign_bit = bit_num
                break

    # 确定长度
    if lsb_bit is not None and msb_bit is not None:
        if sign_bit is not None:
            # 包含符号位的最小位
            min_bit = min(lsb_bit, msb_bit, sign_bit)
            max_bit = max(lsb_bit, msb_bit, sign_bit)
        else:
            min_bit = min(lsb_bit, msb_bit)
            max_bit = max(lsb_bit, msb_bit)
        length = max_bit - min_bit + 1
        start_bit = min_bit
    elif all_bits:
        length = max(all_bits) - min(all_bits) + 1
        start_bit = min(all_bits)
    else:
        length = 8
        start_bit = 0

    # 解析信号范围
    range_lower, range_upper, unit = parse_range(signal.signal_range)
    # 若表中显式指定了单位，优先使用
    if signal.unit:
        unit = signal.unit

    # 解析比例尺公式
    lsb_val, offset = parse_scale_formula(signal.scale_formula, signal.scale_factor)

    # 精度
    precision = _parse_float(signal.accuracy, 0.0)

    # 备注（定义列）- 使用规范化后的公式文本
    notes = _normalize_number(signal.scale_formula) if signal.scale_formula and signal.scale_formula != '-' else ""

    param = ParamRow(
        seq=1,
        param_name=signal.signal_name,
        data_type="数值",
        range_lower=range_lower,
        range_upper=range_upper,
        start_byte=signal.start_byte,
        start_bit=start_bit,
        length=length,
        lsb=lsb_val,
        offset=offset,
        unit=unit,
        precision=precision,
        notes=notes,
    )

    log.info("  数值型: '%s', LSB=bit%s, MSB=bit%s, length=%d, byte=%d",
             signal.signal_name, lsb_bit if lsb_bit is not None else '?',
             msb_bit if msb_bit is not None else '?', length, signal.start_byte)

    return [param]


def parse_boolean_signal(signal: SignalDef, table, bit_section) -> List[ParamRow]:
    """解析布尔/枚举型子表：每位独立分析"""
    start_row, end_row, bit_positions = bit_section

    # 收集所有位定义（跳过删除线文本 - 规则第4条）
    bits = []
    for ri in range(start_row, end_row):
        row = table.rows[ri]
        for lbl_col, desc_col in bit_positions:
            lbl = safe_cell_text(row, lbl_col)
            desc = safe_cell_text_content(row, desc_col, skip_strikethrough=True)

            bit_num = extract_bit_number_from_label(lbl)
            if bit_num is not None:
                # 如果描述在跳过删除线后为空，视为备用位
                if desc:
                    bits.append(BitDef(bit_num=bit_num, label=lbl, description=desc))

    if not bits:
        log.warning("  '%s': 未找到位定义", signal.signal_name)
        return []

    # 按位号排序（左右两侧交替收集的位需要排序后才能正确连续分组）
    bits.sort(key=lambda b: b.bit_num)

    # 使用分组+分类逻辑（复用原有算法）
    return classify_bits_from_list(bits, signal.signal_name, signal.start_byte)


# ---------------------------------------------------------------------------
# 位分类引擎（从旧代码移植并适配）
# ---------------------------------------------------------------------------

def is_reserved(desc: str) -> bool:
    """判断是否为备用位（空描述也视为备用）"""
    d = desc.strip().replace(' ', '').replace('\n', '')
    if not d:
        return True
    for kw in RESERVED_KEYWORDS:
        if d == kw or d.startswith(kw):
            return True
    return False


def _normalize_delimiters(s: str) -> str:
    """规范化中文标点为可匹配的ASCII等价形式"""
    if not s:
        return s
    # 先去掉换行
    s = s.replace('\n', '').replace('\r', '').strip()
    # 全角标点 → 半角
    s = s.replace('，', ',')   # 全角逗号
    s = s.replace('：', ':')   # 全角冒号
    s = s.replace('；', ';')   # 全角分号
    s = s.replace('－', '-')   # 全角减号
    s = s.replace('（', '(')   # 全角左括号
    s = s.replace('）', ')')   # 全角右括号
    # 数学符号
    s = s.replace('−', '-')   # 数学减号
    s = s.replace('–', '-')   # en dash
    s = s.replace('—', '-')   # em dash
    return s


def extract_boolean_parts(desc: str) -> Tuple[str, str]:
    """从布尔位描述中提取参数名称和状态描述。

    通过查找独立的 0：/1：标记来定位定义边界：
      - 名称 = 第一个 0：/1：标记（或其前方开括号）之前的内容
      - 定义 = 0：状态0 换行 1：状态1（始终 0 在前）

    支持格式: 括号/逗号/空格分隔、紧凑格式、状态顺序反转等。
    """
    d = desc.strip().replace('\n', '').replace('\r', '')
    d = _normalize_delimiters(d)

    # 查找所有独立的 0: 和 1: 标记（含 0- / 1- 变体）
    zero_matches = [(m.start(), m.end()) for m in re.finditer(r'(?<!\d)0[-:]', d)]
    one_matches = [(m.start(), m.end()) for m in re.finditer(r'(?<!\d)1[-:]', d)]

    if not zero_matches and not one_matches:
        return d, ""

    all_markers = sorted(zero_matches + one_matches, key=lambda x: x[0])

    # 定义起始位置：第一个标记；若其紧前方是开括号，则括号为起始
    def_start = all_markers[0][0]
    prefix = d[:def_start]
    paren_match = re.search(r'[（(][^)）]*$', prefix)
    if paren_match:
        def_start = paren_match.start()

    # 提取名称
    name = d[:def_start].strip()
    name = name.rstrip(',;:，；：()（）/\\（(').strip()

    # 提取指定标记后的状态文本（到下一个标记、闭括号或结尾为止）
    def _extract_state(start_pos: int) -> str:
        text = d[start_pos:]
        end_m = re.search(r'(?<!\d)[01][-:]|[)）]', text)
        if end_m:
            return text[:end_m.start()].strip().rstrip(',;:，；：, ').strip()
        return text.strip().rstrip(',;:，；：, ').strip()

    state0 = ""
    state1 = ""
    for start, end in zero_matches:
        state0 = _extract_state(end)
    for start, end in one_matches:
        state1 = _extract_state(end)

    if state0 or state1:
        return name, f"0：{state0}\n1：{state1}"

    return d, ""


def extract_enum_name(desc: str) -> Tuple[str, str]:
    """从枚举位描述中提取参数名称和值定义。

    支持格式:
      "00：无效，10：有效"               ← 编码:标签（冒号在编码后）
      "飞行阶段:00000-地面等待,00001-驶入" ← 名称:编码-标签（冒号在名称后）
      "01  地检模式  10  任务模式"        ← 无名称前缀，编码+空格+标签
    """
    d = desc.strip().replace('\n', '').replace('\r', '')

    # 规范化常见标点（含全角括号 → 半角，统一处理）
    d = _normalize_delimiters(d)

    if '|' in d:
        parts = d.split('|', 1)
        name = parts[0].strip().rstrip(',;:，；：()（）/\\').strip()
        return name, _restore_fullwidth_colon(parts[1].strip())

    # 方案 1: 冒号分隔——冒号前不是纯数码时，冒号为名称/编码的分界
    #   "飞行阶段:00000-地面等待" → name="飞行阶段", codes="00000-地面等待"
    colon_m = re.search(r'[：:]', d)
    if colon_m:
        prefix = d[:colon_m.start()].strip()
        # 如果冒号前以 2+ 位数结尾，则是 "00:无效" 格式（留给方案 2）
        if not re.search(r'\d{2,}$', prefix) and prefix:
            # 但如果前缀看起来像编码（纯数字+可选字母后缀如 00H/FFH），则不是名称
            if re.match(r'^\d{2,}[A-Za-z]*$', prefix):
                return "", _restore_fullwidth_colon(d)
            name = prefix.rstrip(',;:，；：()（）/\\').strip()
            codes = d[colon_m.end():].strip().rstrip(')）').strip()
            if name:
                return name, _restore_fullwidth_colon(codes)

    # 方案 2: 找到第一个 "DD:" 模式（编码后跟冒号，如 "00:无效,11:有效"）
    m = re.search(r'\d{2,}[：:]', d)
    if m:
        split_pos = m.start()
        name = d[:split_pos].strip().rstrip(',;:，；：()（）/\\').strip()
        codes = d[split_pos:].strip().rstrip(')）').strip()
        return name, _restore_fullwidth_colon(codes)

    # 方案 3: 无冒号——找第一个数码序列，之前为名称
    #   "飞行阶段 00000-地面等待" → name="飞行阶段"
    m = re.search(r'\d{2,}', d)
    if m and m.start() > 0:
        name = d[:m.start()].strip().rstrip(',;:，；：()（）/\\- ').strip()
        codes = d[m.start():].strip().rstrip(')）').strip()
        if name:
            return name, _restore_fullwidth_colon(codes)

    # 方案 4: 纯编码开头，无名称前缀
    #   "01  地检模式  10  任务模式" → name="", codes=全文
    if re.match(r'\d{2,}', d):
        return "", _restore_fullwidth_colon(d)

    return d, ""


def _restore_fullwidth_colon(text: str) -> str:
    """将编码-标签之间的分隔符统一转为全角冒号（美观显示）。

    处理 ASCII 冒号、各类连字符（- — – −）及十六进制编码后缀（00H:）→ 全角冒号。
    仅转换编码后的分隔符，避免误伤标签内的短横。
    """
    text = re.sub(r'(\d):', r'\1：', text)
    text = re.sub(r'([0-9A-Fa-f]{2,}H?):', r'\1：', text)
    text = re.sub(r'(\d{2,})[-—–−]', r'\1：', text)
    return text


def _clean_param_name(text: str) -> str:
    """清理参数名称：去除首尾的括号、标点等残留字符。

    统一处理各种可能污染名称的字符，确保输出干净。
    """
    if not text:
        return text
    # 去除换行
    text = text.replace('\n', '').replace('\r', '').strip()
    # 去除末尾的括号、标点、斜杠等残留
    text = text.rstrip(',;:，；：()（）/\\| \t')
    text = text.strip()
    return text


def _count_enum_states(value_def: str) -> int:
    """从枚举值定义中统计状态数量。支持纯数字及十六进制编码（00H, FFH）。"""
    codes = re.findall(r'([0-9A-Fa-f]{2,}H?)[：:]', value_def)
    if codes:
        return len(set(codes))
    return 0


def _format_enum_notes(value_def: str) -> str:
    """将枚举值定义格式化为备注文本（每行一个 编码：标签 对）。

    示例: "00：无效，10：有效" 或 "00000-地面等待,00001-驶入"
       → "00：无效\\n10：有效" 或 "00000：地面等待\\n00001：驶入"
    """
    text = value_def.strip().rstrip(')）')

    # 按常见分隔符拆分为独立项
    text = re.sub(r'[，,；;]\s*', '\n', text)

    # 多个空格分隔的编码对 → 换行
    # 适用于 "00：0  01：1"（有冒号）和 "01  地检模式  10  任务模式"（无冒号）
    text = re.sub(r'\s{2,}(?=\d{2,})', '\n', text)

    # 处理紧凑格式：在编码前缺少分隔符处插入换行
    # 如 "00：无效10：有效" → "00：无效\n10：有效"
    text = re.sub(r'(?<=[^\d\s\n])(\d{2,}：)', r'\n\1', text)

    # 清理每行，统一格式为 编码：标签
    lines = []
    for line in text.split('\n'):
        line = line.strip()
        if not line:
            continue
        # 如果编码后是空格而非冒号，替换为首个空格 → 全角冒号
        # "01  地检模式" → "01：地检模式"
        if '：' not in line and ':' not in line:
            line = re.sub(r'^(\d{2,})\s+', r'\1：', line)
        lines.append(line)

    return '\n'.join(lines)


def _find_matching_signal(signal_name: str, byte_map: Dict[str, int]) -> int:
    """从byte_map中查找信号名对应的起始字节。

    支持部分匹配（因为信号名可能有细微差异）
    """
    # 精确匹配
    if signal_name in byte_map:
        return byte_map[signal_name]

    # 信号名可能包含换行符，尝试清理后匹配
    clean_name = signal_name.replace('\n', '').replace('\r', '').strip()
    if clean_name in byte_map:
        return byte_map[clean_name]

    # 尝试在byte_map的键中查找包含关系
    for key, val in byte_map.items():
        clean_key = key.replace('\n', '').replace('\r', '').strip()
        if clean_name in clean_key or clean_key in clean_name:
            return val

    # 字符序列相似度匹配（处理名称中间插入/删除字符的情况，如"SSPC供电故障5" vs "SSPC单路供电故障5"）
    best_ratio = 0.0
    best_val = 0
    for key, val in byte_map.items():
        clean_key = key.replace('\n', '').replace('\r', '').strip()
        if len(clean_name) < 3 or len(clean_key) < 3:
            continue
        ratio = _char_similarity(clean_name, clean_key)
        if ratio > best_ratio:
            best_ratio = ratio
            best_val = val
    if best_ratio >= 0.75:
        return best_val

    return 0


def _char_similarity(a: str, b: str) -> float:
    """计算两个字符串的字符级相似度（基于最长公共子序列）。"""
    m, n = len(a), len(b)
    if m == 0 or n == 0:
        return 0.0
    # 动态规划求最长公共子序列长度
    dp = [[0] * (n + 1) for _ in range(m + 1)]
    for i in range(1, m + 1):
        for j in range(1, n + 1):
            if a[i - 1] == b[j - 1]:
                dp[i][j] = dp[i - 1][j - 1] + 1
            else:
                dp[i][j] = max(dp[i - 1][j], dp[i][j - 1])
    lcs_len = dp[m][n]
    return (2.0 * lcs_len) / (m + n)


def classify_bits_from_list(bits: List[BitDef], signal_name: str, start_byte: int) -> List[ParamRow]:
    """将位定义列表分类为一组 ParamRow。

    分类逻辑:
    1. 所有非备用位描述相同 → 数值型 (1行)
    2. 连续相同描述的位 → 枚举组
    3. 单个有描述的位 → 布尔型
    4. 备用位 → 跳过
    """
    # ---- 数值型检测（仅在所有非备用位描述相同且≥4个有效位时触发） ----
    non_reserved_descs = [b.description for b in bits if not is_reserved(b.description)]
    if len(non_reserved_descs) >= 4 and len(set(non_reserved_descs)) == 1:
        # 多个相同描述的非备用位 → 可能是枚举（如所有位都是同一个2-bit枚举）
        desc = non_reserved_descs[0]
        if re.search(r'\d{2,}[A-Za-z]*[：:–—-]', desc):
            pass  # 让枚举分组处理
        else:
            # 真正数值型（所有位相同），这在布尔表中不应出现
            log.info("  '%s' → 数值型（所有位描述相同，跳过）", signal_name)
            return []

    # ---- 连续位分组 + 分类 ----
    groups = _group_consecutive_bits(bits)
    params = []
    seq = 1

    for gtype, gbits in groups:
        if gtype == 'reserved':
            continue

        desc = gbits[0].description
        bit_nums = [b.bit_num for b in gbits]

        if len(gbits) == 1:
            # 单 bit → 可能是布尔，也可能是枚举（如"00：X，11：Y"占2+ bit但表中每bit独立描述）
            # 检测是否是 2-code enum 模式
            enum_codes = re.findall(r'(\d{2,})[：:]', desc)
            if len(enum_codes) >= 2:
                # 这是枚举型描述在单个位上
                name_enum, value_def = extract_enum_name(desc)
                state_count = _count_enum_states(value_def)
                enum_notes = _format_enum_notes(value_def)
                range_upper = state_count - 1 if state_count > 0 else 0
                # 单bit但有多个枚举值 → 实际是多个位组成，但表中每bit单独列出
                # 这种情况：看作布尔（bit级），但有状态值
                name_bp, state_notes_bp = extract_boolean_parts(desc)
                # 优先使用较短的名称（成功提取的名称应短于完整描述）
                if name_bp and len(name_bp) < len(name_enum):
                    name = _clean_param_name(name_bp)
                    state_notes = state_notes_bp
                else:
                    name = _clean_param_name(name_enum)
                    state_notes = enum_notes
                p = ParamRow(
                    seq=seq, param_name=name, data_type="布尔",
                    range_upper=1,
                    start_byte=start_byte, start_bit=bit_nums[0], length=1,
                    notes=state_notes,
                )
                log.info("  bit %d → 布尔: %s", bit_nums[0], name)
            else:
                # 普通布尔
                name, state_notes = extract_boolean_parts(desc)
                name = _clean_param_name(name)
                p = ParamRow(
                    seq=seq, param_name=name, data_type="布尔",
                    range_upper=1,
                    start_byte=start_byte, start_bit=bit_nums[0], length=1,
                    notes=state_notes,
                )
                log.info("  bit %d → 布尔: %s", bit_nums[0], name)
        else:
            # 多 bit → 枚举
            name, value_def = extract_enum_name(desc)
            name = _clean_param_name(name) if name else signal_name
            name = _clean_param_name(name)
            state_count = _count_enum_states(value_def)
            enum_notes = _format_enum_notes(value_def)
            range_upper = state_count - 1 if state_count > 0 else 0
            p = ParamRow(
                seq=seq, param_name=name, data_type="枚举",
                range_upper=range_upper,
                start_byte=start_byte, start_bit=bit_nums[0], length=len(gbits),
                notes=enum_notes,
            )
            log.info("  bits %s → 枚举(%dbit): %s", bit_nums, len(gbits), name)

        params.append(p)
        seq += 1

    return params


def _group_consecutive_bits(bits: List[BitDef]) -> List[Tuple[str, List[BitDef]]]:
    """将位按连续相同描述分组。"""
    groups = []
    i = 0
    while i < len(bits):
        bit = bits[i]
        if is_reserved(bit.description):
            groups.append(('reserved', [bit]))
            i += 1
            continue

        group = [bit]
        j = i + 1
        while j < len(bits) and bits[j].description == bit.description:
            group.append(bits[j])
            j += 1

        groups.append(('signal', group))
        i = j

    return groups


# ---------------------------------------------------------------------------
# 字符串解析辅助
# ---------------------------------------------------------------------------

def parse_range(range_str: str) -> Tuple[float, float, str]:
    """解析信号范围字符串。"""
    if not range_str or range_str == '-':
        return 0.0, 0.0, "N/A"

    s = range_str.strip()

    # 先提取单位（末尾的非数字、非~/-/空格 字符）
    unit = "N/A"
    m = re.search(r'([^\d\.~～\s\-]+)$', s)
    if m:
        unit = m.group(1).strip()
        # 从字符串中去掉所有该单位字符（用于后续数值解析）
        s = s.replace(unit, '').strip()

    # 规范化数字部分
    s = _normalize_number(s)

    # 按 ~ 或 ～ 分割
    parts = re.split(r'\s*[~～]\s*', s)
    if len(parts) == 2:
        lo = _parse_float(parts[0].strip(), 0.0)
        hi = _parse_float(parts[1].strip(), 0.0)
        return lo, hi, unit

    return 0.0, 0.0, unit


def parse_scale_formula(formula: str, factor: str) -> Tuple:
    """解析比例尺公式，返回 (LSB, offset)。

    LSB 可以是数值或字符串表达式。

    支持格式:
      Y=X → (1.0, 0.0)
      Y=10X+0.5 → (10.0, 0.5)
      Y=X*32/(2^15-1) → (数值或表达式, 0.0)
      y=25/(2^8-1)x → (数值或表达式, 0.0)
    """
    if not formula or formula == '-':
        k = _parse_float(factor, 0.0)
        return (k if k else 0.0), 0.0

    # 规范化公式文本
    f = _normalize_number(formula.strip())

    # Y=X 或 y=x
    if re.match(r'^[Yy]=[Xx]$', f):
        return 1.0, 0.0

    # Y=kX+b 或 y=kx+b
    m = re.match(r'^[Yy]=([\d.]+)?[Xx]([+\-][\d.]+)?$', f)
    if m:
        k = float(m.group(1)) if m.group(1) else 1.0
        b_str = m.group(2)
        b = float(b_str) if b_str else 0.0
        return k, b

    # Y=X*表达式 或 y=x*表达式
    m = re.match(r'^[Yy]=[Xx]\*(.+)$', f)
    if m:
        expr = m.group(1)
        val = _safe_eval(expr)
        if val is not None:
            return val, 0.0
        return expr, 0.0

    # y=kx 或 y=kx+b (无*号，k是表达式) 如 y=25/(2^8-1)x
    m = re.match(r'^[Yy]=(.+?)([Xx])(.*)$', f)
    if m:
        k_expr = m.group(1).rstrip('*')  # 去掉末尾的 * 号
        b_expr = m.group(3)
        # 尝试求 k
        k = _safe_eval(k_expr) if k_expr else 1.0
        if k is None:
            k = k_expr
        b = 0.0
        if b_expr:
            result = _safe_eval(b_expr)
            if result is not None:
                b = result
        return (k if k != '' else 1.0), float(b) if isinstance(b, (int, float)) else 0.0

    # y=x/k 或 y=x/k+b (除号形式) 如 y=x/100
    m = re.match(r'^[Yy]=[Xx](/.+)$', f)
    if m:
        expr = '1' + m.group(1)
        result = _safe_eval(expr)
        if result is not None:
            return float(result), 0.0
        return expr, 0.0

    # Y=X*表达式 (变体)
    m = re.match(r'^[Yy]=[Xx]\*(.+)$', f)
    if m:
        expr = m.group(1)
        val = _safe_eval(expr)
        if val is not None:
            return val, 0.0
        return expr, 0.0

    # 回退: 使用比例系数
    k = _parse_float(factor, 0.0)
    return (k if k else formula), 0.0


def _safe_eval(expr: str):
    """安全求值数学表达式，失败返回 None"""
    if not expr or not expr.strip():
        return None
    try:
        safe = expr.replace('^', '**')
        val = eval(safe, {"__builtins__": {}}, {})
        return float(val)
    except Exception:
        return None


def _normalize_number(s: str) -> str:
    """规范化数字字符串：统一减号、上标数字、移除不可见字符"""
    if not s:
        return s
    # 统一各种减号/连接号为 ASCII 减号
    for ch in ['−', '－', '–', '—', '―', '﹣']:
        s = s.replace(ch, '-')
    # 连续上标数字 → ^数字
    s = _normalize_superscripts(s)
    # Full-width parentheses
    s = s.replace('（', '(').replace('）', ')')
    s = s.replace(' ', '')
    # 修复丢失上标的 2^n 模式（如 "215" → "2^15"）
    s = _fix_power_notation(s)
    return s


def _fix_power_notation(text: str) -> str:
    """修复因丢失上标格式导致的 2^n 显示问题。

    python-docx 读取 Word 上标文本时会丢失上标信息，
    导致公式中 "2^8" 读成 "28"、"2^15" 读成 "215"。
    此函数检测这类模式并还原为 "2^8"、"2^15"。

    策略: 仅在公式常见的上下文中修复 —
      (2XX-1) 模式 (如 ADC 分辨力公式)
      其中 XX ∈ {7,8,10,11,12,13,14,15,16,24,32}
    """
    known_exponents = {'7', '8', '10', '11', '12', '13', '14', '15', '16', '24', '32'}
    # 模式: (2 + 1~2位数字 + -1) → 插入 ^
    # 如 "(215-1)" → "(2^15-1)", "(28-1)" → "(2^8-1)"
    def _replace(match):
        digits = match.group(1)
        if digits in known_exponents:
            return f'(2^{digits}-1)'
        return match.group(0)
    return re.sub(r'\(2(\d{1,2})-1\)', _replace, text)


def _normalize_superscripts(text: str) -> str:
    """将上标/下标数字字符规范化。

    '2¹⁵' → '2^15' (连续上标合并为一个指数)
    """
    sup_digits = {
        '⁰': '0', '¹': '1', '²': '2', '³': '3', '⁴': '4',
        '⁵': '5', '⁶': '6', '⁷': '7', '⁸': '8', '⁹': '9',
    }
    sub_digits = {
        '₀': '0', '₁': '1', '₂': '2', '₃': '3', '₄': '4',
        '₅': '5', '₆': '6', '₇': '7', '₈': '8', '₉': '9',
    }
    # 替换连续上标: 在连续上标序列前插入 ^，然后将每个上标转为普通数字
    result = []
    i = 0
    while i < len(text):
        ch = text[i]
        if ch in sup_digits:
            result.append('^')
            while i < len(text) and text[i] in sup_digits:
                result.append(sup_digits[text[i]])
                i += 1
        elif ch in sub_digits:
            result.append('_')
            while i < len(text) and text[i] in sub_digits:
                result.append(sub_digits[text[i]])
                i += 1
        else:
            result.append(ch)
            i += 1
    return ''.join(result)


def _parse_float(s: str, default: float) -> float:
    """安全解析浮点数"""
    if not s or s == '-':
        return default
    s = _normalize_number(s)
    # 去掉末尾的非数字字符（如单位符号）
    s = re.sub(r'[^\d\.\-]+$', '', s)
    if not s or s == '-':
        return default
    try:
        return float(s)
    except ValueError:
        return default


# ---------------------------------------------------------------------------
# XLSX 输出
# ---------------------------------------------------------------------------

def sanitize_sheet_name(name: str) -> str:
    """清理工作表名（Excel 限制 31 字符，不能含特殊字符）"""
    name = re.sub(r'[\\/*?:\[\]]', '', name)
    if len(name) > EXCEL_MAX_SHEET_NAME:
        name = name[:28] + "..."
    return name


def make_unique_names(names: List[str]) -> List[str]:
    """确保工作表名唯一，重复时追加序号"""
    result = []
    seen = {}
    for name in names:
        base = sanitize_sheet_name(name)
        if base not in seen:
            seen[base] = 1
            result.append(base)
        else:
            suffix = f" ({seen[base] + 1})"
            if len(base) + len(suffix) > EXCEL_MAX_SHEET_NAME:
                base_trunc = base[:EXCEL_MAX_SHEET_NAME - len(suffix)]
            else:
                base_trunc = base
            seen[base] += 1
            result.append(base_trunc + suffix)
    return result


def _get_template_styles(template_path: str):
    """从模板提取样式信息"""
    try:
        wb = load_workbook(template_path)
        # 提取列宽
        col_widths = {}
        # 提取字体、边框等样式
        header_font = Font(name='等线', size=11, color='000000', bold=True)
        header_align = Alignment(horizontal='center', vertical='center')
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin'),
        )
        data_font = Font(name='等线', size=11)

        # 尝试从第一个子表sheet获取实际样式
        for sname in wb.sheetnames:
            ws = wb[sname]
            if ws.max_column >= 13:  # 子表格式
                # 读取表头样式
                for col in range(1, 14):
                    cell = ws.cell(row=1, column=col)
                    if cell.font:
                        header_font = Font(
                            name=cell.font.name or '等线',
                            size=cell.font.size or 11,
                            bold=cell.font.bold,
                            color=cell.font.color or '000000',
                        )
                    if cell.alignment:
                        header_align = cell.alignment
                    if cell.border:
                        thin_border = cell.border
                    # 列宽
                    col_letter = get_column_letter(col)
                    if col_letter in ws.column_dimensions:
                        col_widths[col_letter] = ws.column_dimensions[col_letter].width
                break

        wb.close()
        return col_widths, header_font, header_align, thin_border, data_font
    except Exception as e:
        log.warning("无法读取模板样式: %s，使用默认样式", e)
        return {}, Font(name='等线', size=11), Alignment(horizontal='center', vertical='center'), Border(), Font(name='等线', size=11)


def _write_master_sheet(ws, master_entries: List[MasterEntry], styles, source: str = "", destination: str = ""):
    """写入总表工作表"""
    col_widths, header_font, header_align, thin_border, data_font = styles

    ws.column_dimensions['A'].width = 12.33
    ws.column_dimensions['B'].width = 13.58

    header_align_obj = Alignment(horizontal='center', vertical='center')
    left_align = Alignment(horizontal='left', vertical='center')

    # Row 1: 源/目标
    ws.cell(row=1, column=1, value="源").font = header_font
    ws.cell(row=1, column=1).alignment = header_align_obj
    ws.cell(row=1, column=2, value="目标").font = header_font
    ws.cell(row=1, column=2).alignment = header_align_obj

    # Row 2: 具体值（从 DOCX 总表提取）
    ws.cell(row=2, column=1, value=source or "—").font = data_font
    ws.cell(row=2, column=2, value=destination or "—").font = data_font

    # Row 4: 表头
    ws.cell(row=4, column=1, value="字节").font = header_font
    ws.cell(row=4, column=1).alignment = header_align_obj
    ws.cell(row=4, column=2, value="信号名").font = header_font
    ws.cell(row=4, column=2).alignment = header_align_obj

    # 数据行（从 row 5 开始），按字节号排序
    sorted_entries = sorted(master_entries, key=lambda e: e.byte_num)
    for i, entry in enumerate(sorted_entries):
        row_idx = 5 + i
        ws.cell(row=row_idx, column=1, value=entry.byte_num).font = data_font
        ws.cell(row=row_idx, column=1).alignment = header_align_obj
        ws.cell(row=row_idx, column=2, value=entry.signal_name).font = data_font
        ws.cell(row=row_idx, column=2).alignment = left_align


def _write_sub_sheet_header(ws, styles):
    """写 13 列表头"""
    _, header_font, _, _, _ = styles
    header_align = Alignment(horizontal='center', vertical='center')

    for col, title in enumerate(HEADERS, 1):
        cell = ws.cell(row=1, column=col, value=title)
        cell.font = header_font
        cell.alignment = header_align


def write_params_to_sheet(ws, params: List[ParamRow]):
    """将参数列表写入工作表"""
    name_font = Font(name='宋体', size=11)
    normal_font = Font(name='等线', size=11)
    center_align = Alignment(horizontal='center', vertical='center')
    left_align = Alignment(horizontal='left', vertical='center')

    for p in params:
        row_idx = p.seq + 1  # 第 1 行是表头，数据从第 2 行开始

        values = [
            p.seq, p.param_name, p.data_type,
            p.range_lower, p.range_upper,
            p.start_byte, p.start_bit, p.length,
            p.lsb, p.offset, p.unit, p.precision,
            p.notes if p.notes else '',
        ]

        for col, val in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col, value=val)

            if col == 2:  # 参数名称 → 宋体
                cell.font = name_font
                cell.alignment = left_align
            elif col == 13:  # 定义列 → 换行
                cell.font = normal_font
                cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            elif col == 11:  # 单位 → 居中
                cell.font = normal_font
                cell.alignment = center_align
            else:
                cell.font = normal_font
                if col in (1, 3, 4, 5, 6, 7, 8, 9, 10, 12):
                    cell.alignment = center_align
                else:
                    cell.alignment = left_align


def _write_toc_sheet(wb, sheet_names: List[str], styles):
    """创建目录工作表（最前面），每行一个带超链接的 sheet 名，点击跳转。"""
    _, header_font, _, _, data_font = styles

    ws = wb.create_sheet(title="目录", index=0)
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 40

    title_font = Font(name='等线', size=14, bold=True)
    header_align = Alignment(horizontal='center', vertical='center')
    left_align = Alignment(horizontal='left', vertical='center')

    # 标题行
    ws.cell(row=1, column=1, value="序号").font = header_font
    ws.cell(row=1, column=1).alignment = header_align
    ws.cell(row=1, column=2, value="工作表").font = header_font
    ws.cell(row=1, column=2).alignment = header_align

    for i, sname in enumerate(sheet_names):
        row_idx = 2 + i
        ws.cell(row=row_idx, column=1, value=i + 1).font = data_font
        ws.cell(row=row_idx, column=1).alignment = header_align

        cell = ws.cell(row=row_idx, column=2, value=sname)
        cell.font = Font(name='等线', size=11, underline='single', color='0563C1')
        cell.alignment = left_align
        # 超链接：点击跳转到目标 sheet 的 A1
        cell.hyperlink = f"#{sname}!A1"


def _write_return_link(ws, row_idx: int, styles):
    """在指定行写入"返回目录"超链接。"""
    _, _, _, _, data_font = styles
    cell = ws.cell(row=row_idx, column=1, value="← 返回目录")
    cell.font = Font(name='等线', size=10, underline='single', color='0563C1')
    cell.alignment = Alignment(horizontal='left', vertical='center')
    cell.hyperlink = "#目录!A1"


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------

def main(docx_path: str, template_path: str, output_path: str):
    """主转换流程"""
    log.info("=" * 60)
    log.info("DOCX → XLSX ICD 转换器 v2.0")
    log.info("=" * 60)

    # 1. 解析 DOCX
    log.info("解析 DOCX: %s", docx_path)
    doc = Document(docx_path)
    log.info("共 %d 个表格", len(doc.tables))

    # 2. 分类表格
    master_entries = []
    byte_map = {}
    sub_table_params = []  # [(sheet_name, [ParamRow]), ...]

    for ti, table in enumerate(doc.tables):
        table_type = detect_table_type(table)

        if table_type == 'master':
            log.info("表 %d: 总表", ti)
            master_entries, byte_map, source, destination = parse_master_table(table)

        elif table_type in ('sub_numeric', 'sub_boolean'):
            signal = parse_sub_table_metadata(table, ti)
            if not signal:
                continue

            # 查找字节映射
            start_byte = _find_matching_signal(signal.signal_name, byte_map)
            signal.start_byte = start_byte

            bit_section = find_bit_section(table)

            if table_type == 'sub_numeric':
                log.info("表 %d: 数值型子表 '%s'", ti, signal.signal_name)
                params = parse_numeric_signal(signal, table, bit_section)
            else:
                log.info("表 %d: 布尔型子表 '%s'", ti, signal.signal_name)
                params = parse_boolean_signal(signal, table, bit_section)

            if params:
                sub_table_params.append((signal.signal_name, params))

        else:
            log.info("表 %d: 跳过（未识别类型）", ti)

    log.info("解析完成: 总表 %d 条映射, %d 个子表", len(master_entries), len(sub_table_params))

    if not sub_table_params:
        log.error("未找到任何子表，退出")
        sys.exit(1)

    # 3. 提取模板样式
    styles = _get_template_styles(template_path)

    # 4. 创建输出工作簿
    wb = Workbook()
    del wb[wb.sheetnames[0]]

    # 总表 sheet
    master_name = sanitize_sheet_name("数据帧")
    ws_master = wb.create_sheet(title=master_name, index=0)
    _write_master_sheet(ws_master, master_entries, styles, source, destination)
    log.info("总表 sheet: '%s' (%d 行)  源=%s → 目标=%s", master_name, len(master_entries), source, destination)

    # 子表 sheets
    sheet_names = [name for name, _ in sub_table_params]
    unique_names = make_unique_names(sheet_names)

    for i, (uniq_name, (orig_name, params)) in enumerate(zip(unique_names, sub_table_params)):
        ws = wb.create_sheet(title=uniq_name)
        # 设置默认列宽
        for col_letter, width in styles[0].items():
            if col_letter in ws.column_dimensions or True:
                ws.column_dimensions[col_letter].width = width
        _write_sub_sheet_header(ws, styles)
        write_params_to_sheet(ws, params)
        log.info("子表 '%s': %d 个参数 (起始字节=%d)",
                 uniq_name, len(params), params[0].start_byte if params else 0)

    # ---- 目录 sheet + 返回链接 ----
    # 收集所有 sheet 名（目录自身除外）
    all_sheet_names = [master_name] + unique_names
    _write_toc_sheet(wb, all_sheet_names, styles)

    # 为每个子表添加"返回目录"链接
    for sname in all_sheet_names:
        ws = wb[sname]
        # 找到最后一个已用行，在其后两行添加返回链接
        last_row = ws.max_row
        return_row = last_row + 2
        _write_return_link(ws, return_row, styles)

    # 5. 保存
    os.makedirs(os.path.dirname(output_path) or '.', exist_ok=True)
    log.info("保存到: %s", output_path)
    wb.save(output_path)
    log.info("完成！共 %d 个工作表", len(wb.sheetnames))

    # 6. 生成/刷新中文注释版启动脚本
    _write_cn_bat(os.path.dirname(output_path))


def _write_cn_bat(out_dir: str):
    """生成带中文注释的 Windows 启动脚本"""
    bat_path = os.path.join(out_dir, os.pardir, "run_convert_cn.bat")
    bat_path = os.path.normpath(bat_path)
    content = r'''@echo off
setlocal enabledelayedexpansion
REM ============================================================
REM  ICD 转换器启动脚本
REM  拖拽 .docx 文件到图标，或命令行调用:
REM    run_convert_cn.bat <docx文件>
REM    run_convert_cn.bat <docx> <模板> <输出>
REM ============================================================
cd /d "%~dp0"

REM --- 无参数：显示用法 ---
if "%~1"=="" (
    echo.
    echo   ========================================
    echo     ICD 转换器 v2.2
    echo   ========================================
    echo     用法:
    echo     拖拽 .docx 文件到此图标自动转换
    echo     输出路径: output\  （与输入同名）
    echo.
    echo     或命令行:
    echo     run_convert_cn.bat ^<docx文件^>
    echo     run_convert_cn.bat ^<docx^> ^<模板^> ^<输出^>
    echo   ========================================
    echo.
    echo 按任意键退出...
    pause >nul
    exit /b 0
)

REM --- 创建输出目录 ---
if not exist "output" mkdir "output"

REM --- 日志文件 ---
set LOGFILE=output\run_log.txt
echo ICD 转换日志 > "!LOGFILE!"
echo %date% %time% >> "!LOGFILE!"
echo. >> "!LOGFILE!"

REM --- 查找 Python 解释器 ---
set PY=
if exist "C:\Users\59445\AppData\Local\Programs\Python\Python38\python.exe" (
    set "PY=C:\Users\59445\AppData\Local\Programs\Python\Python38\python.exe"
)
if "!PY!"=="" (
    for %%p in (python.exe) do set "PY=%%~$PATH:p"
)
if "!PY!"=="" (
    echo [错误] 未找到 Python 解释器
    echo 请安装 Python 3.7+ 并执行: pip install python-docx openpyxl
    pause
    exit /b 1
)

REM --- 检查 convert_icd.py ---
if not exist "convert_icd.py" (
    echo [错误] 未找到 convert_icd.py
    pause
    exit /b 1
)

echo Python: !PY!
echo Python: !PY! >> "!LOGFILE!"

REM --- 执行转换 ---
echo.
echo 正在转换 ICD 文档...

if "%~3"=="" (
    REM 拖拽模式：单参数，自动推导模板和输出
    echo 拖拽模式: %~nx1
    "!PY!" convert_icd.py "%~1" >> "!LOGFILE!" 2>&1
) else (
    REM 三参数模式
    echo 输入: %~nx1
    echo 输出: %~nx3
    "!PY!" convert_icd.py "%~1" "%~2" "%~3" >> "!LOGFILE!" 2>&1
)

REM --- 显示结果 ---
if !ERRORLEVEL! EQU 0 (
    echo.
    echo ==============================
    echo  转换成功！
    echo  输出目录: %~dp0output\
    echo  详细日志: !LOGFILE!
    echo ==============================
) else (
    echo.
    echo ==============================
    echo  转换失败！错误码: !ERRORLEVEL!
    echo  请查看日志: !LOGFILE!
    echo ==============================
)

echo.
echo 按任意键退出...
pause >nul
endlocal
'''
    try:
        with open(bat_path, 'w', encoding='utf-8') as f:
            f.write(content.lstrip('\n'))
        log.info("已刷新中文启动脚本: %s", bat_path)
    except OSError as e:
        log.warning("无法写入启动脚本: %s", e)


if __name__ == '__main__':
    script_dir = os.path.dirname(os.path.abspath(__file__))

    if len(sys.argv) >= 4:
        docx_path, template_path, output_path = sys.argv[1], sys.argv[2], sys.argv[3]
    elif len(sys.argv) == 2:
        # 拖拽模式：仅传入输入文件，模板和输出路径自动推导
        docx_path = sys.argv[1]
        template_path = os.path.join(script_dir, "example", "example.xlsx")
        input_name = os.path.splitext(os.path.basename(docx_path))[0]
        output_path = os.path.join(script_dir, "output", input_name + ".xlsx")
        log.info("拖拽模式：输入=%s", docx_path)
    else:
        # PyCharm 直接运行：使用脚本所在目录的默认路径
        docx_path = os.path.join(script_dir, "origional", "test ICD.docx")
        template_path = os.path.join(script_dir, "example", "example.xlsx")
        output_path = os.path.join(script_dir, "output", "ICD_output.xlsx")
        log.info("使用默认路径（PyCharm 直接运行模式）")
        log.info("  DOCX: %s", docx_path)
        log.info("  模板: %s", template_path)
        log.info("  输出: %s", output_path)

    main(docx_path, template_path, output_path)
