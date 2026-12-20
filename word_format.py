#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Word 文档批量格式规范化工具（公司规范 / 公文体例）

规范内容（全部可通过 --config 或参数覆盖）：
  大标题    方正小标宋简体 二号(22磅) 居中，与正文之间空一行
  一级标题  黑体 三号(16磅) 首行缩进2字符，编号「一、」
  二级标题  黑体 三号(16磅) 首行缩进2字符，编号「（一）」
  三级标题  楷体_GB2312 三号(16磅) 首行缩进2字符，编号「1.」
  正文      仿宋_GB2312 三号(16磅) 首行缩进2字符
  段落      段前/段后 0 行，两端对齐，行距 = 固定值 30 磅
  表格      宋体 五号(10.5磅)，行距 = 最小值 12 磅，水平居中；
            先「根据内容自动调整表格」，再「根据窗口自动调整表格」
  标点      英文直引号 -> 中文全角引号（双引号 + 单引号）
  西文数字  Times New Roman

用法示例：
  # 只体检不改动：列出文件夹内文档的结构与标题层级
  python word_format.py "D:\\文档" --inspect
  # 批量规范（原地覆盖，原文件备份到 _backup 子文件夹）
  python word_format.py "D:\\文档"
  # 只规范指定文件，结果输出到新目录（原文件不动）
  python word_format.py "D:\\文档" --match "关于*的通知.docx" --outdir "D:\\已规范"
  # 供对话/脚本调用：输出 JSON 结果
  python word_format.py "D:\\文档" --json
"""

from __future__ import annotations

import argparse
import copy
import io
import json
import math
import os
import re
import shutil
import sys
import time
import traceback
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterator, List, Optional, Sequence, Tuple

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from docx.table import Table
from docx.text.paragraph import Paragraph

__version__ = "1.0.0"
__author__ = "不了的传说"            # 界面/公开信息一律使用网名
__contact__ = "抖音号 dyrkfcbeufuj　微信号 cn_sbl"
__promo__ = "更多信息见抖音号 dyrkfcbeufuj、微信号 cn_sbl"
__copyright__ = ("版权所有 © 2025 不了的传说　Apache-2.0 开源许可，"
                 "可自由使用、传播及商业使用，请保留本署名与出处")
__product__ = "一键Word公文格式规范"
__about__ = (f"{__product__} v{__version__}\n"
             f"作者：{__author__}\n{__copyright__}\n"
             f"{__promo__}\n"
             f"支持：公司一般规范 ／ 党政机关公文格式 GB/T 9704—2012")

# --------------------------------------------------------------------------
# 一、规范常量
# --------------------------------------------------------------------------

SIZE_ERHAO = 22.0       # 二号
SIZE_SANHAO = 16.0      # 三号
SIZE_SIHAO = 14.0       # 四号（页码）
SIZE_WUHAO = 10.5       # 五号

LINE_FIXED_BODY = 30.0          # 正文行距固定值 30 磅
LINE_TABLE_ATLEAST = 12.0       # 表格行距最小值 12 磅

FONT_TITLE = "方正小标宋简体"
FONT_HEI = "黑体"
FONT_KAI = "楷体_GB2312"
FONT_FANGSONG = "仿宋_GB2312"
FONT_SONG = "宋体"
FONT_LATIN = "Times New Roman"

TITLE_LEVEL = 0     # 大标题
SPACER_LEVEL = 8    # 大标题与正文之间的空行
BODY_LEVEL = 9      # 正文
SIGN_LEVEL = 10     # 落款：发文机关署名
DATE_LEVEL = 11     # 落款：成文日期

# 层级样式：0 大标题；1/2/3/4 = 「一、」「（一）」「1.」「（1）」；8 空行；
#          9 正文；10 署名；11 成文日期
# 注意：本表就是「公司一般规范」的基线（Options() 的默认值）。
#      二级「（一）」用仿宋_GB2312——这类段落常是「（二）明确分工。办公室牵头……」
#      的段首式正文，用楷体会让整段正文变成楷体。
#      GB/T 9704 档案在 PROFILES["gb9704"] 中把二级改为楷体_GB2312。
DEFAULT_LEVELS: Dict[int, Dict[str, Any]] = {
    0: {"font": FONT_TITLE, "size": SIZE_ERHAO, "indent_chars": 0,
        "align": "center", "bold": False},
    1: {"font": FONT_HEI, "size": SIZE_SANHAO, "indent_chars": 2,
        "align": "justify", "bold": False},
    2: {"font": FONT_FANGSONG, "size": SIZE_SANHAO, "indent_chars": 2,
        "align": "justify", "bold": False},
    3: {"font": FONT_KAI, "size": SIZE_SANHAO, "indent_chars": 2,
        "align": "justify", "bold": False},
    4: {"font": FONT_FANGSONG, "size": SIZE_SANHAO, "indent_chars": 2,
        "align": "justify", "bold": False},
    8: {"font": FONT_FANGSONG, "size": SIZE_SANHAO, "indent_chars": 0,
        "align": "justify", "bold": False},
    9: {"font": FONT_FANGSONG, "size": SIZE_SANHAO, "indent_chars": 2,
        "align": "justify", "bold": False},
    # 落款右缩进（字符数），右对齐 + 右缩进 = 距右边界空 N 字
    10: {"font": FONT_FANGSONG, "size": SIZE_SANHAO, "indent_chars": 0,
         "align": "right", "bold": False, "right_indent_chars": 2},
    11: {"font": FONT_FANGSONG, "size": SIZE_SANHAO, "indent_chars": 0,
         "align": "right", "bold": False, "right_indent_chars": 2},
}
DEFAULT_TABLE_STYLE: Dict[str, Any] = {
    "font": FONT_SONG, "size": SIZE_WUHAO, "indent_chars": 0,
    "align": "center", "bold": False,
}
DEFAULT_HEADER_STYLE: Dict[str, Any] = {
    "font": FONT_SONG, "size": SIZE_WUHAO, "indent_chars": 0,
    "align": "center", "bold": True,
}

# ==========================================================================
# 标准档案（Profile）：同一套引擎，运行时选择执行哪一套规范
#   company = 公司一般规范
#   gb9704  = 党政机关公文格式 GB/T 9704—2012
# ==========================================================================

# GB/T 9704—2012 依据：
#   5.2.1 页边与版心：天头37mm±1、订口28mm±1，版心156mm×225mm（下白边35、右白边26）
#   5.2.2 如无特殊说明，公文格式各要素一般用3号仿宋体字
#   5.2.3 每面排22行，每行排28字，并撑满版心
#   7.3.1 标题：2号小标宋体字，居中
#   7.3.3 正文：3号仿宋体字，每个自然段左空二字；结构层次序数“一、”“（一）”“1.”“（1）”，
#         第一层黑体字、第二层楷体字、第三层和第四层仿宋体字
#   7.3.5 成文日期一般右空四字编排（加盖印章时署名以成文日期为准居中；
#         不加盖印章时署名右空二字、成文日期首字比署名首字右移二字）
#   7.5   页码：4号半角宋体阿拉伯数字，数字左右各放一条一字线，
#         单页码居右空一字，双页码居左空一字


@dataclass
class Profile:
    key: str
    name: str
    note: str
    levels: Dict[int, Dict[str, Any]]
    table_style: Dict[str, Any]
    header_style: Dict[str, Any]
    line_pt: float                      # 正文行距（固定值，磅）
    table_line_pt: float                # 表格行距（最小值，磅）
    l3_space: str = "space"             # 三级标题「1.」后的空白
    numbering_levels: int = 4           # 支持到几级编号（4 = 含「（1）」）
    page_setup: Optional[Dict[str, float]] = None
    page_number: bool = True
    page_number_dash: bool = False      # 页码两侧加一字线
    page_number_indent_chars: float = 0.0   # 页码距版心边「空几字」
    signature_mode: str = "simple"      # simple | seal | no_seal
    signature_indent_chars: float = 2.0
    date_indent_chars: Optional[float] = None
    chars_per_line: int = 0             # >0 时压缩字符间距以严格每行 N 字
    heading_body_chars: int = 40        # 段首式标题按正文字体处理的字数阈值
    recipient_top: bool = False         # 主送机关居左顶格
    arabic_date: bool = True            # 成文日期改写为阿拉伯数字
    strip_spaces: bool = True           # 去掉段首段尾的（全角）空格假缩进
    convert_breaks: bool = True         # 手动换行符转段落标记


def _levels(overrides: Dict[int, Dict[str, Any]]) -> Dict[int, Dict[str, Any]]:
    out = {k: dict(v) for k, v in DEFAULT_LEVELS.items()}
    for k, v in overrides.items():
        out[k] = dict(out.get(k, {}), **v)
    # 补充未在 DEFAULT_LEVELS 中定义的层级（如四级编号）
    for lvl, v in ((4, {"font": FONT_FANGSONG, "size": SIZE_SANHAO,
                        "indent_chars": 2, "align": "justify", "bold": False}),):
        if lvl not in out:
            out[lvl] = dict(v)
    for k, v in overrides.items():
        out[k] = dict(out.get(k, {}), **v)
    return out


# 公司一般规范：层级字体与 DEFAULT_LEVELS 一致（二级＝仿宋_GB2312）
COMPANY_LEVELS = _levels({})

GB_LEVELS = _levels({
    0: {"font": FONT_TITLE, "size": SIZE_ERHAO, "indent_chars": 0, "align": "center"},
    1: {"font": FONT_HEI, "size": SIZE_SANHAO, "indent_chars": 2},
    2: {"font": FONT_KAI, "size": SIZE_SANHAO, "indent_chars": 2},
    3: {"font": FONT_FANGSONG, "size": SIZE_SANHAO, "indent_chars": 2},
    4: {"font": FONT_FANGSONG, "size": SIZE_SANHAO, "indent_chars": 2},
    9: {"font": FONT_FANGSONG, "size": SIZE_SANHAO, "indent_chars": 2},
})

PROFILES: Dict[str, Profile] = {
    # 顺序即界面上的显示顺序：党政机关公文格式在前、且为默认
    "gb9704": Profile(
        key="gb9704",
        name="党政机关公文格式（GB/T 9704—2012）",
        note="A4，上37/下35/左28/右26mm，版心156mm×225mm，页脚距边界28mm；"
             "标题2号小标宋居中；正文3号仿宋_GB2312，缩进2字；"
             "“一、”3号黑体、“（一）”3号楷体、“1.”“（1）”3号仿宋；"
             "行距固定值29磅（版心高225mm÷22行）；"
             "成文日期右空四字、署名以日期为准居中；"
             "页码4号半角宋体加一字线，单页码居右空一字、双页码居左空一字。",
        levels=GB_LEVELS,
        table_style={"font": FONT_FANGSONG, "size": SIZE_SANHAO,
                     "indent_chars": 0, "align": "center", "bold": False},
        header_style={"font": FONT_FANGSONG, "size": SIZE_SANHAO,
                      "indent_chars": 0, "align": "center", "bold": True},
        line_pt=28.95,                          # 225mm÷22行=28.99磅，取28.95磅才能真放满22行
        table_line_pt=16.0,                    # 最小值不小于三号字即等同单倍行距
        l3_space="space",
        numbering_levels=4,
        page_setup={"page_w_mm": 210.0, "page_h_mm": 297.0,
                    "top_mm": 37.0, "bottom_mm": 35.0,
                    "left_mm": 28.0, "right_mm": 26.0,
                    "footer_mm": 28.0},
        page_number=True,
        page_number_dash=True,
        page_number_indent_chars=1.0,
        signature_mode="no_seal",              # 默认不加盖印章：署名右空二字、日期首字右移二字
        signature_indent_chars=2.0,
        date_indent_chars=None,                # 不加盖印章时按文本宽度自动计算
        recipient_top=True,                    # 主送机关居左顶格（7.3.2）
        arabic_date=True,                      # 成文日期用阿拉伯数字（7.3.5.4）
    ),
    "company": Profile(
        key="company",
        name="公司一般规范",
        note="大标题方正小标宋二号居中并空一行；一级黑体三号、二级仿宋_GB2312 三号、"
             "三级楷体_GB2312 三号；正文仿宋_GB2312 三号；"
             "行距固定值30磅；表格宋体五号；页码4号宋体单页居右、双页居左；落款右缩进2字；"
             "不改动页面设置。",
        levels=COMPANY_LEVELS,
        table_style=dict(DEFAULT_TABLE_STYLE),
        header_style=dict(DEFAULT_HEADER_STYLE),
        line_pt=30.0,
        table_line_pt=12.0,
        l3_space="space",
        numbering_levels=4,
        page_setup=None,                       # 公司规范不动页面
        page_number=True,
        page_number_dash=False,
        page_number_indent_chars=0.0,
        signature_mode="simple",
        signature_indent_chars=2.0,
        date_indent_chars=2.0,
    ),
}
DEFAULT_PROFILE = "gb9704"


def _text_width_chars(text: str) -> float:
    """按字符数估算文本宽度：中文/全角标点算 1 字，半角字母数字算 0.5 字。"""
    width = 0.0
    for ch in text:
        if ch == "\u3000":
            width += 1.0
        elif ch.isascii() and (ch.isalnum() or ch in " .,:;%()[]/-+'\""):
            width += 0.5
        else:
            width += 1.0
    return width

# 编号正则（容忍全角/半角空格混排）
_SP = r"[\s\u3000]*"
RE_L1 = re.compile(r"^" + _SP + r"([一二三四五六七八九十百]{1,3})" + _SP + r"、")
RE_L2 = re.compile(r"^" + _SP + r"[（(]" + _SP + r"([一二三四五六七八九十百]{1,3})" + _SP + r"[）)]")
RE_L3 = re.compile(r"^" + _SP + r"(\d{1,3})" + _SP + r"[.．、](?!\d)")
RE_L4 = re.compile(r"^" + _SP + r"[（(]" + _SP + r"(\d{1,3})" + _SP + r"[）)]")
RE_TRAIL_WS = re.compile(r"[ \u3000\t]*")

# 成文日期整行匹配：二〇二五年一月一日 / 2025年1月1日 / ２０２５年１月１日
_D = r"[0-9０-９]"
_CN = r"[〇零一二三四五六七八九○]"
RE_DATE_LINE = re.compile(
    r"^[\s\u3000]*(?:" + _D + r"{4}|" + _CN + r"{2,4})[\s\u3000]*年"
    r"[\s\u3000]*(?:" + _D + r"{1,2}|[一二三四五六七八九十]{1,3})[\s\u3000]*月"
    r"[\s\u3000]*(?:" + _D + r"{1,2}|[一二三四五六七八九十]{1,3})[\s\u3000]*日"
    r"[\s\u3000]*$")

# 带分组，用于把中文数字日期改写为阿拉伯数字
RE_DATE_PARTS = re.compile(
    r"^([\s\u3000]*)((?:" + _D + r"{4})|(?:" + _CN + r"{2,4}))([\s\u3000]*)年"
    r"([\s\u3000]*)((?:" + _D + r"{1,2})|(?:[一二三四五六七八九十]{1,3}))([\s\u3000]*)月"
    r"([\s\u3000]*)((?:" + _D + r"{1,2})|(?:[一二三四五六七八九十]{1,3}))([\s\u3000]*)日"
    r"([\s\u3000]*)$")

_CN2DIGIT = {"〇": "0", "零": "0", "○": "0", "一": "1", "二": "2", "三": "3",
             "四": "4", "五": "5", "六": "6", "七": "7", "八": "8", "九": "9"}


def _halfwidth_digits(s: str) -> str:
    """全角数字转半角。"""
    return "".join(chr(ord(c) - 0xFEE0) if "０" <= c <= "９" else c for c in s)


def normalize_date_text(text: str) -> Tuple[str, bool, str]:
    """把成文日期改写为阿拉伯数字（GB/T 9704 7.3.5.4）：
    年份标全称、月日不编虚位。

    二〇二五年三月一日 -> 2025年3月1日；二零二五年十二月三十一日 -> 2025年12月31日。
    已是阿拉伯数字或无法确定年份时原样返回。
    返回 (新文本, 是否改动, 说明)。
    """
    m = RE_DATE_PARTS.match(text)
    if not m:
        return text, False, ""
    lead, year_s, y_gap, mgap1, month_s, mgap2, dgap1, day_s, dgap2, tail = m.groups()

    if all(c in "0123456789０１２３４５６７８９" for c in year_s):
        year = _halfwidth_digits(year_s)
    else:
        digits = "".join(_CN2DIGIT.get(c, "") for c in year_s)
        if len(digits) != 4:
            return text, False, f"年份「{year_s}」无法确定为四位全称，未改写"
        year = digits

    def to_int(s: str) -> Optional[int]:
        s = _halfwidth_digits(s)
        if s.isdigit():
            return int(s)
        return cn_to_int(s)

    month = to_int(month_s)
    day = to_int(day_s)
    if month is None or day is None or not (1 <= month <= 12) or not (1 <= day <= 31):
        return text, False, f"月日「{month_s}{day_s}」无法解析，未改写"

    # GB/T 9704 的写法不带内部空格：2025年3月1日
    new = f"{lead}{year}年{month}月{day}日{tail}"
    if new == text:
        return text, False, ""
    return new, True, f"{text.strip()} → {new.strip()}"

# 这些短句出现在日期之前时，不应被当成发文机关署名
NOT_SIGNATURE = (
    "特此通知", "特此报告", "特此请示", "特此函告", "特此公告", "特此批复",
    "此致敬礼", "此致", "敬礼", "请予批复", "妥否", "当否", "请批示", "以上意见",
)

CN_DIGITS = "零一二三四五六七八九"


def cn_numeral(n: int) -> str:
    """1 -> 一，12 -> 十二，25 -> 二十五"""
    if n <= 0:
        return str(n)
    if n < 10:
        return CN_DIGITS[n]
    if n == 10:
        return "十"
    if n < 20:
        return "十" + CN_DIGITS[n % 10]
    if n < 100:
        s = CN_DIGITS[n // 10] + "十"
        return s + (CN_DIGITS[n % 10] if n % 10 else "")
    return str(n)


def cn_to_int(s: str) -> Optional[int]:
    """一 -> 1，十二 -> 12，二十五 -> 25"""
    if not s:
        return None
    if s.isdigit():
        return int(s)
    units = {"十": 10, "百": 100}
    section = number = 0
    for ch in s:
        if ch in CN_DIGITS:
            number = CN_DIGITS.index(ch)
        elif ch in units:
            if number == 0:
                number = 1
            section += number * units[ch]
            number = 0
        else:
            return None
    return section + number or None


# --------------------------------------------------------------------------
# 二、底层 XML 工具
# --------------------------------------------------------------------------

_RUN_KEEP_TAGS = {qn("w:rPr"), qn("w:t")}
_PARAGRAPH_NEUTRAL_TAGS = {
    qn("w:pPr"), qn("w:r"), qn("w:bookmarkStart"), qn("w:bookmarkEnd"),
    qn("w:commentRangeStart"), qn("w:commentRangeEnd"), qn("w:proofErr"),
    qn("w:permStart"), qn("w:permEnd"),
}
# 需要清除的字符级直接格式（不含 rFonts / sz / lang）
_CLEAR_RPR_TAGS = [
    "w:b", "w:bCs", "w:i", "w:iCs", "w:u", "w:strike", "w:dstrike", "w:color",
    "w:highlight", "w:shd", "w:spacing", "w:w", "w:kern", "w:position", "w:vertAlign",
    "w:em", "w:caps", "w:smallCaps", "w:outline", "w:shadow", "w:emboss", "w:imprint",
    "w:effect", "w:eastAsianLayout", "w:fitText",
]
# w:tblPr 中必须排在 w:tblW 之后的元素
_TBLPR_AFTER_TBLW = (
    "w:jc", "w:tblCellSpacing", "w:tblInd", "w:tblBorders", "w:shd", "w:tblLayout",
    "w:tblCellMar", "w:tblLook", "w:tblCaption", "w:tblDescription", "w:tblPrChange",
)


def _get_or_add_tblW(tblPr):
    el = tblPr.find(qn("w:tblW"))
    if el is None:
        el = OxmlElement("w:tblW")
        tblPr.insert_element_before(el, *_TBLPR_AFTER_TBLW)
    return el


def _pPr_get_or_add_rPr(pPr):
    """段落标记的字符属性（CT_PPr 未提供 get_or_add_rPr，需按序插入）。"""
    el = pPr.find(qn("w:rPr"))
    if el is None:
        el = OxmlElement("w:rPr")
        pPr.insert_element_before(el, "w:sectPr", "w:pPrChange")
    return el


def _set_spacing(p: Paragraph, before: float = 0.0, after: float = 0.0,
                 line_pt: Optional[float] = None, rule: str = "exact") -> None:
    """段前/段后（0 = 0 行）与行距。"""
    pPr = p._p.get_or_add_pPr()
    sp = pPr.get_or_add_spacing()
    sp.set(qn("w:before"), str(int(round(before * 20))))
    sp.set(qn("w:after"), str(int(round(after * 20))))
    sp.set(qn("w:beforeLines"), "0")
    sp.set(qn("w:afterLines"), "0")
    sp.attrib.pop(qn("w:beforeAutospacing"), None)
    sp.attrib.pop(qn("w:afterAutospacing"), None)
    if line_pt is not None:
        sp.set(qn("w:line"), str(int(round(line_pt * 20))))
        sp.set(qn("w:lineRule"), rule)


def _set_indent(p: Paragraph, first_line_chars: Optional[int], size: float = SIZE_SANHAO,
                clear_left: bool = False,
                right_indent_chars: Optional[float] = None) -> None:
    """首行缩进（字符单位）+ 右缩进（字符单位，用于落款）。"""
    pPr = p._p.get_or_add_pPr()
    ind = pPr.get_or_add_ind()
    if first_line_chars:
        ind.set(qn("w:firstLineChars"), str(int(first_line_chars)))
        ind.set(qn("w:firstLine"),
                str(int(round(first_line_chars / 100.0 * size * 20))))
    else:
        ind.attrib.pop(qn("w:firstLineChars"), None)
        ind.attrib.pop(qn("w:hangingChars"), None)
        ind.attrib.pop(qn("w:hanging"), None)
        ind.set(qn("w:firstLine"), "0")
    ind.attrib.pop(qn("w:start"), None)
    ind.attrib.pop(qn("w:startChars"), None)
    if clear_left:
        ind.set(qn("w:left"), "0")
        ind.set(qn("w:leftChars"), "0")
    if right_indent_chars is not None:
        # 右缩进用磅值而不是字符单位：Word 对「右缩进 N 字符」的换算基准是文档默认字号
        # 而不是段落字号（实测 16 磅段落 + rightChars=200 被算成 22 磅），
        # 用 w:right 才能精确等于 N 个本段字号的宽度。
        ind.set(qn("w:right"), str(int(round(right_indent_chars * size * 20))))
        ind.attrib.pop(qn("w:rightChars"), None)


def _is_plain_paragraph(p: Paragraph) -> bool:
    """段落只含纯文本 run（无图片/域/超链接/公式/换行符）时可安全合并 run。"""
    for child in p._p:
        if child.tag not in _PARAGRAPH_NEUTRAL_TAGS:
            return False
        if child.tag == qn("w:r"):
            for sub in child:
                if sub.tag not in _RUN_KEEP_TAGS:
                    return False
    return True


def _merge_runs(p: Paragraph, text: str):
    """把整段文字写入第一个 run，删除其余纯文本 run（仅对 plain 段落调用）。"""
    runs = p.runs
    if not runs:
        return None
    first = runs[0]
    first.text = text
    for r in runs[1:]:
        r._element.getparent().remove(r._element)
    return first


def _replace_leading(p: Paragraph, n_chars: int, new_text: str) -> bool:
    """把段首 n_chars 个字符替换为 new_text（跨 run 安全）。n_chars=0 时为前缀插入。"""
    if n_chars < 0:
        return False
    first_target = None
    if n_chars == 0:
        for r in p.runs:
            if r.text:
                first_target = r
                break
        if first_target is None:
            if not p.runs:
                return False
            first_target = p.runs[0]
        first_target.text = new_text + first_target.text
        return True
    remaining = n_chars
    for r in p.runs:
        if remaining <= 0:
            break
        t = r.text
        if not t:
            continue
        take = min(len(t), remaining)
        if first_target is None:
            first_target = r
        r.text = t[take:]
        remaining -= take
    if first_target is None or remaining > 0:
        return False
    first_target.text = new_text + first_target.text
    return True


# --------------------------------------------------------------------------
# 三、字体与段落格式化
# --------------------------------------------------------------------------

def _set_fonts(rFonts, cn_font: str, latin_font: str) -> None:
    """显式指定中西文字体，并清除主题字体属性。

    关键：若保留 w:eastAsiaTheme / w:asciiTheme 等主题引用，Word 会优先按主题字体渲染，
    显式字体名会被忽略——那样在不同模板（主题为等线、Calibri 等）的文档里，
    方正小标宋简体、仿宋_GB2312 就会静默失效。
    """
    for tag in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        rFonts.attrib.pop(qn(tag), None)
    rFonts.set(qn("w:ascii"), latin_font)
    rFonts.set(qn("w:hAnsi"), latin_font)
    rFonts.set(qn("w:cs"), latin_font)
    rFonts.set(qn("w:eastAsia"), cn_font)
    # 去掉 hint=eastAsia，否则数字/字母会被中文字体渲染
    rFonts.attrib.pop(qn("w:hint"), None)


def format_run(run, cn_font: str, latin_font: str, size: float, bold: bool,
               char_spacing_twips: Optional[int] = None) -> None:
    rPr = run._element.get_or_add_rPr()
    _set_fonts(rPr.get_or_add_rFonts(), cn_font, latin_font)
    for tag in _CLEAR_RPR_TAGS:
        for el in rPr.findall(qn(tag)):
            rPr.remove(el)
    run.font.size = Pt(size)
    run.font.bold = bool(bold)
    run.font.italic = False
    if char_spacing_twips:
        # 字符间距（1/20 磅）：严格每行 N 字时按版心宽度压缩
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:val"), str(int(char_spacing_twips)))
        rPr.append(sp)


def format_paragraph(p: Paragraph, style: Dict[str, Any], latin_font: str = FONT_LATIN,
                     line_pt: float = LINE_FIXED_BODY, line_rule: str = "exact",
                     clear_left_indent: bool = False,
                     clear_char_format: bool = True,
                     char_spacing_twips: Optional[int] = None) -> None:
    """按层级样式套用段落格式（段落级 + 所有 run 的字符级）。"""
    align_map = {
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
    }
    p.paragraph_format.alignment = align_map.get(
        str(style.get("align", "justify")), WD_ALIGN_PARAGRAPH.JUSTIFY)
    indent_chars = int(style.get("indent_chars", 0) or 0)
    size = float(style.get("size", SIZE_SANHAO))
    right_chars = style.get("right_indent_chars")
    _set_indent(p, indent_chars * 100 if indent_chars else None,
                size=size, clear_left=clear_left_indent,
                right_indent_chars=right_chars)
    _set_spacing(p, 0.0, 0.0, line_pt=line_pt, rule=line_rule)
    p.paragraph_format.page_break_before = False
    for run in p.runs:
        if clear_char_format:
            format_run(run, style["font"], latin_font, size, bool(style.get("bold", False)),
                       char_spacing_twips)
        else:
            rPr = run._element.get_or_add_rPr()
            _set_fonts(rPr.get_or_add_rFonts(), style["font"], latin_font)
            run.font.size = Pt(size)
    # 段落标记（pilcrow）的字符格式必须一并设置：
    # 字符单位的缩进（首行缩进/右缩进）由 Word 按段落标记字号换算，
    # 不设置会被算成文档默认字号（11磅），导致「右缩进 2 字符」显示为 22 磅而非 32 磅。
    rPr = _pPr_get_or_add_rPr(p._p.get_or_add_pPr())
    _set_fonts(rPr.get_or_add_rFonts(), style["font"], latin_font)
    for tag in ("w:sz", "w:szCs"):
        for el in rPr.findall(qn(tag)):
            rPr.remove(el)
        el = OxmlElement(tag)
        el.set(qn("w:val"), str(int(round(size * 2))))
        rPr.append(el)


# --------------------------------------------------------------------------
# 四、标点（引号）全角化
# --------------------------------------------------------------------------

class QuoteConverter:
    """英文直引号 -> 中文全角引号；段落内成对配对，单引号跳过英文撇号。"""

    def __init__(self) -> None:
        self.count = 0

    def convert(self, text: str) -> str:
        if '"' not in text and "'" not in text:
            return text
        out: List[str] = []
        dq_open = sq_open = True
        for i, ch in enumerate(text):
            if ch == '"':
                out.append("\u201c" if dq_open else "\u201d")
                dq_open = not dq_open
                self.count += 1
            elif ch == "'":
                prev = text[i - 1] if i else ""
                nxt = text[i + 1] if i + 1 < len(text) else ""
                ascii_apostrophe = (
                    prev.isascii() and prev.isalpha() and nxt.isascii() and nxt.isalpha()
                ) or (prev.isdigit() and (not nxt or not nxt.isalnum()))
                if ascii_apostrophe:
                    out.append("\u2019")
                    continue
                out.append("\u2018" if sq_open else "\u2019")
                sq_open = not sq_open
                self.count += 1
            else:
                out.append(ch)
        return "".join(out)

    def convert_paragraph(self, p: Paragraph) -> int:
        before = self.count
        if not p.runs:
            return 0
        if _is_plain_paragraph(p):
            text = "".join(r.text for r in p.runs)
            new = self.convert(text)
            if new != text:
                _merge_runs(p, new)
        else:
            for run in p.runs:      # 含图片/域等，逐 run 保守处理
                t = run.text
                if t and ('"' in t or "'" in t):
                    run.text = self.convert(t)
        return self.count - before


# --------------------------------------------------------------------------
# 五、标题识别与编号规范化
# --------------------------------------------------------------------------

@dataclass
class HeadingInfo:
    index: int                      # body 段落序号
    level: int                      # 1/2/3
    number_text: str = ""           # 原文编号（含分隔符）
    number_value: Optional[int] = None
    match_len: int = 0              # 编号在段首占用的字符数
    source: str = "number"          # number | style | outline


def detect_heading(p: Paragraph, index: int, max_level: int = 4) -> Optional[HeadingInfo]:
    raw = p.text
    for level, rx in ((2, RE_L2), (4, RE_L4), (1, RE_L1), (3, RE_L3)):
        if level > max_level:
            continue
        m = rx.match(raw)
        if not m:
            continue
        val = int(m.group(1)) if level in (3, 4) else cn_to_int(m.group(1))
        if val is None:
            continue
        return HeadingInfo(index=index, level=level, number_text=m.group(0),
                           number_value=val, match_len=m.end(), source="number")
    return None


def has_level4_number(p: Paragraph) -> bool:
    return bool(RE_L4.match(p.text))


def style_heading_level(p: Paragraph) -> Optional[int]:
    """内置「标题 1/2/3」样式或 outlineLvl 兜底识别（默认只套格式，不改文字）。"""
    try:
        name = (p.style.name or "").strip()
    except Exception:
        name = ""
    m = re.search(r"(?:标题|Heading)\s*([1-9])", name, re.IGNORECASE)
    if m:
        return min(int(m.group(1)), 3)
    pPr = p._p.find(qn("w:pPr"))
    if pPr is not None:
        ol = pPr.find(qn("w:outlineLvl"))
        if ol is not None:
            v = ol.get(qn("w:val"))
            if v is not None and v.lstrip("-").isdigit():
                lvl = int(v) + 1
                if 1 <= lvl <= 3:
                    return lvl
    return None


def _looks_like_body_heading(text: str, limit: int) -> bool:
    """段首式标题判定：编号后面直接跟着正文句子。

    例如「（二）明确分工。办公室牵头，各部门配合……」——编号只是段内序号，
    整段属于正文，不能整段套标题字体（否则一大段正文会变成楷体）。
    判据：段落里出现句号，或段落明显偏长（超过 limit 字）。
    """
    t = text.strip()
    if not t:
        return False
    if "。" in t:
        return True
    return bool(limit) and len(t) > limit


def find_signature(body_paras: List[Paragraph], title_index: Optional[int],
                   heading_idx: set) -> Tuple[Optional[int], Optional[int]]:
    """识别落款：返回 (署名段序号, 成文日期段序号)。

    规则（保守，避免误判）：
      1. 成文日期必须是整行日期，且位于正文最后两个非空段落之内；
      2. 署名取日期之前紧邻的那一段，需为短句（≤30 字）、不以标点结尾、
         不是标题、且不是「特此通知」一类的结尾套语；
      3. 识别不到署名时只处理日期。
    """
    idxs = [i for i, p in enumerate(body_paras)
            if p.text.strip() and i != title_index]
    if not idxs:
        return None, None
    date_idx: Optional[int] = None
    for i in idxs[-2:]:
        if RE_DATE_LINE.match(body_paras[i].text):
            date_idx = i
    if date_idx is None:
        return None, None
    pos = idxs.index(date_idx)
    if pos == 0:
        return None, date_idx
    cand = idxs[pos - 1]
    text = body_paras[cand].text.strip()
    if cand in heading_idx or detect_heading(body_paras[cand], cand) is not None:
        return None, date_idx
    if len(text) > 30 or re.search(r"[。；，、！？：,;.!?]$", text):
        return None, date_idx
    if any(text.startswith(w) for w in NOT_SIGNATURE):
        return None, date_idx
    if RE_DATE_LINE.match(text):
        return None, date_idx
    return cand, date_idx


def replace_paragraph_text(p: Paragraph, new_text: str) -> bool:
    """整段替换文字（仅纯文本段落或单 run 段落，保证不破坏图片/域/超链接）。"""
    if _is_plain_paragraph(p):
        if not p.runs:
            return False
        _merge_runs(p, new_text)
        return True
    runs = [r for r in p.runs if r.text]
    if len(runs) == 1:
        runs[0].text = new_text
        return True
    return False


# 段首/段尾需要清理的空白（半角、全角、不换行空格）
_SPACE_CHARS = " \t\u3000\u00a0"


def strip_paragraph_spaces(p: Paragraph) -> bool:
    """去掉段首/段尾的空白字符（含全角空格）。

    很多文档用「全角空格顶格」来假装居中或缩进（如落款、主送机关）。
    本工具改用真正的对齐与缩进，必须先把这些假缩进清掉，
    否则右对齐的落款会被前导空格推回左边，看起来"没有靠右"。
    整段只有空格的段落（空行）保持原样。
    """
    runs = p.runs
    if not runs:
        return False
    full = "".join(r.text or "" for r in runs)
    if not full or not full.strip(_SPACE_CHARS):
        return False
    stripped = full.strip(_SPACE_CHARS)
    if stripped == full:
        return False
    if _is_plain_paragraph(p):
        _merge_runs(p, stripped)
        return True
    # 含图片/域/超链接的复杂段落：只裁剪首尾两个 run 的空白
    leading = len(full) - len(full.lstrip(_SPACE_CHARS))
    trailing = len(full) - len(full.rstrip(_SPACE_CHARS))
    remain = leading
    for r in runs:
        if remain <= 0:
            break
        t = r.text or ""
        take = min(len(t), remain)
        r.text = t[take:]
        remain -= take
    remain = trailing
    for r in reversed(runs):
        if remain <= 0:
            break
        t = r.text or ""
        take = min(len(t), remain)
        r.text = t[:len(t) - take]
        remain -= take
    return True


def _split_run_by_breaks(run_el) -> Tuple[list, int]:
    """把一个 w:r 按内部的手动换行符拆成若干段。

    返回 ([第一段元素, 第二段元素, ...], 处理掉的换行数)。
    每段都复制一份 w:rPr，保证字体格式不丢。
    """
    rPr = run_el.find(qn("w:rPr"))
    segments: list = [[]]
    handled = 0
    for child in list(run_el):
        if child.tag == qn("w:rPr"):
            continue
        if child.tag == qn("w:br"):
            br_type = child.get(qn("w:type"))
            if br_type in ("page", "column"):
                # 分页符/分栏符不是手动换行，原样保留
                segments[-1].append(child)
                continue
            segments.append([])
            handled += 1
            continue
        segments[-1].append(child)
    if handled == 0:
        return [list(run_el)], 0
    out = []
    for seg in segments:
        new_run = OxmlElement("w:r")
        if rPr is not None:
            new_run.append(copy.deepcopy(rPr))
        for el in seg:
            new_run.append(el if el.getparent() is None else copy.deepcopy(el))
        out.append([new_run])
    return out, handled


def convert_manual_breaks(p: Paragraph) -> Tuple[int, int]:
    """把段落里的手动换行符（Shift+Enter，w:br）转成段落标记。

    公文规范要求用段落标记分段；手动换行符在公文里属于不规范用法，
    而且会让「每面 22 行」「首行缩进」等排版失效。
    返回 (新拆出的段落数, 未能处理的换行数——位于超链接/域内的）。
    """
    p_el = p._p
    brs = [b for b in p_el.iter(qn("w:br"))
           if (b.get(qn("w:type")) or "textWrapping") == "textWrapping"]
    if not brs:
        return 0, 0

    pPr = p_el.find(qn("w:pPr"))
    segments: list = [[]]
    handled = 0
    for child in list(p_el):
        if child.tag == qn("w:pPr"):
            continue
        if child.tag == qn("w:r"):
            runs, n = _split_run_by_breaks(child)
            if n == 0:
                segments[-1].append(child)
            else:
                handled += n
                segments[-1].append(runs[0][0])
                for extra in runs[1:]:
                    segments.append(extra)
            continue
        # 超链接、书签、域等：原样搬到当前段（其中的换行无法安全拆分）
        segments[-1].append(child)

    unhandled = len(brs) - handled
    if handled == 0:
        return 0, unhandled

    # 第一段留在原段落，其余段依次插入为新段落
    for seg in segments[1:]:
        new_p = OxmlElement("w:p")
        if pPr is not None:
            new_p.append(copy.deepcopy(pPr))
        for el in seg:
            new_p.append(el if el.getparent() is None else copy.deepcopy(el))
        # 原段落里已被搬走的元素要删掉
        p_el.addnext(new_p)
        p_el = new_p
    # 清理原段落中已复制的元素：重建第一段
    first = segments[0]
    for child in list(p._p):
        if child.tag != qn("w:pPr"):
            p._p.remove(child)
    for el in first:
        p._p.append(el if el.getparent() is None else copy.deepcopy(el))
    return len(segments) - 1, unhandled


def convert_breaks_in_document(doc) -> Tuple[int, int]:
    """把正文与表格里的手动换行符统一转成段落标记。返回 (转换数, 未处理数)。"""
    targets: List[Paragraph] = []
    for p in doc.paragraphs:
        targets.append(p)
    for tbl in all_tables(doc):
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    targets.append(p)
    created = unhandled = 0
    for p in targets:
        try:
            n, u = convert_manual_breaks(p)
        except Exception:
            continue
        created += n
        unhandled += u
    return created, unhandled


def canonical_number(level: int, value: int, l3_space: str = "none") -> str:
    if level == 1:
        return f"{cn_numeral(value)}、"
    if level == 2:
        return f"（{cn_numeral(value)}）"
    if level == 3:
        return f"{value}." + {"none": "", "space": " ", "full": "\u3000"}.get(l3_space, "")
    if level == 4:
        return f"（{value}）"
    return ""


def plan_renumber(active: Sequence[HeadingInfo],
                  max_level: int = 4) -> Tuple[bool, Dict[int, int]]:
    """检查编号是否乱序/重复/跳号；返回 (是否需要重排, {active序号: 新编号})。"""
    counters = [0] * max_level
    broken = False
    for h in active:
        if not 1 <= h.level <= max_level:
            continue
        for j in range(h.level, max_level):
            counters[j] = 0
        counters[h.level - 1] += 1
        if h.number_value is not None and h.number_value != counters[h.level - 1]:
            broken = True
    if not broken:
        return False, {}
    counters = [0] * max_level
    plan: Dict[int, int] = {}
    for i, h in enumerate(active):
        if not 1 <= h.level <= max_level:
            continue
        for j in range(h.level, max_level):
            counters[j] = 0
        counters[h.level - 1] += 1
        plan[i] = counters[h.level - 1]
    return True, plan


def numbering_replacement(p: Paragraph, h: HeadingInfo, value: int,
                          l3_space: str) -> Tuple[int, str]:
    """返回 (需消耗的段首字符数, 替换文本)。无编号标题消耗 0 字符（前缀插入）。"""
    if h.number_value is None:
        return 0, canonical_number(h.level, value, l3_space)
    tail = RE_TRAIL_WS.match(p.text[h.match_len:]).group(0)
    consume = h.match_len + len(tail)
    if h.level == 3 and l3_space == "none":
        return consume, f"{value}." + tail.replace("\t", " ")
    return consume, canonical_number(h.level, value, l3_space)


# --------------------------------------------------------------------------
# 六、表格处理
# --------------------------------------------------------------------------

def _available_width_twips(doc, tbl_el) -> int:
    sect = None
    for sib in tbl_el.itersiblings(preceding=True):
        if sib.tag == qn("w:p"):
            pPr = sib.find(qn("w:pPr"))
            if pPr is not None:
                s = pPr.find(qn("w:sectPr"))
                if s is not None:
                    sect = s
                    break
    if sect is None:
        sect = doc.element.body.find(qn("w:sectPr"))
    pg_w = left = right = None
    if sect is not None:
        pg = sect.find(qn("w:pgSz"))
        mar = sect.find(qn("w:pgMar"))
        if pg is not None:
            v = pg.get(qn("w:w"))
            pg_w = int(v) if v and v.isdigit() else None
        if mar is not None:
            v = mar.get(qn("w:left"))
            left = int(v) if v and v.lstrip("-").isdigit() else None
            v = mar.get(qn("w:right"))
            right = int(v) if v and v.lstrip("-").isdigit() else None
    pg_w = pg_w or 11906                      # 兜底 A4 纵向
    left = 1440 if left is None else left
    right = 1440 if right is None else right
    return max(pg_w - left - right, 2880)


def table_autofit_content(tbl: Table) -> None:
    """第 1 步：根据内容自动调整表格。"""
    tblPr = tbl._tbl.tblPr
    tblPr.autofit = True
    tblW = _get_or_add_tblW(tblPr)
    tblW.set(qn("w:type"), "auto")
    tblW.set(qn("w:w"), "0")
    tblPr.get_or_add_tblLayout().set(qn("w:type"), "autofit")


def table_autofit_window(tbl: Table, doc) -> None:
    """第 2 步：根据窗口自动调整表格（宽度 100%，并按可用宽度等比缩放列宽）。"""
    tblPr = tbl._tbl.tblPr
    tblW = _get_or_add_tblW(tblPr)
    tblW.set(qn("w:type"), "pct")
    tblW.set(qn("w:w"), "5000")
    tblPr.get_or_add_tblLayout().set(qn("w:type"), "autofit")

    avail = _available_width_twips(doc, tbl._tbl)
    grid = tbl._tbl.find(qn("w:tblGrid"))
    cols = [] if grid is None else grid.findall(qn("w:gridCol"))
    widths = [int(c.get(qn("w:w")) or 0) for c in cols]
    total = sum(widths)
    if cols and total > 0:
        scaled = [max(240, int(round(w * avail / total))) for w in widths]
        scaled[-1] = max(240, scaled[-1] + (avail - sum(scaled)))
        for c, w in zip(cols, scaled):
            c.set(qn("w:w"), str(w))
    for row in tbl.rows:
        for cell in row.cells:
            tcW = cell._tc.get_or_add_tcPr().get_or_add_tcW()
            tcW.set(qn("w:type"), "auto")
            tcW.set(qn("w:w"), "0")


def iter_tables(tbl: Table) -> Iterator[Table]:
    yield tbl
    for row in tbl.rows:
        for cell in row.cells:
            for nested in cell.tables:
                yield from iter_tables(nested)


def all_tables(doc) -> List[Table]:
    out: List[Table] = []
    for t in doc.tables:
        out.extend(iter_tables(t))
    return out


# w:trPr 中必须排在 w:tblHeader 之后的元素
_TRPR_AFTER_TBLHEADER = ("w:tblCellSpacing", "w:jc", "w:hidden",
                         "w:ins", "w:del", "w:trPrChange")


def _set_repeat_header(row) -> None:
    """设置跨页重复标题行（Word：表格工具 → 布局 → 重复标题行）。"""
    trPr = row._tr.get_or_add_trPr()
    el = trPr.find(qn("w:tblHeader"))
    if el is None:
        el = OxmlElement("w:tblHeader")
        trPr.insert_element_before(el, *_TRPR_AFTER_TBLHEADER)
    el.set(qn("w:val"), "true")


def format_table(tbl: Table, doc, style: Dict[str, Any], stats: Dict[str, int],
                 latin_font: str, clear_char_format: bool = True,
                 header_style: Optional[Dict[str, Any]] = None,
                 header_rows: int = 1, header_repeat: bool = True,
                 line_pt: float = LINE_TABLE_ATLEAST) -> None:
    stats["tables"] = stats.get("tables", 0) + 1
    table_autofit_content(tbl)
    table_autofit_window(tbl, doc)

    rows = tbl.rows
    # 表头定位：首行若是「跨列合并的表格标题行」（如「表1 各部门职责」），
    # 跳过它，把下一行当作真正的表头（否则加粗会加在标题行上，看着像表头没加粗）
    start = 0
    try:
        n_cols = len(tbl.columns)
    except Exception:
        n_cols = 0
    if len(rows) > 1 and n_cols > 1:
        first_tcs: List[Any] = []
        for c in rows[0].cells:
            if not any(c._tc is t for t in first_tcs):
                first_tcs.append(c._tc)
        if len(first_tcs) == 1:            # 整行只有一个单元格 → 跨列合并的表题行
            start = 1
            stats["title_rows"] = stats.get("title_rows", 0) + 1
    remaining = len(rows) - start
    n_header = header_rows if (remaining > 1 or (start and remaining >= 1)) else 0
    if n_header and not any(c.text.strip() for c in rows[start].cells):
        n_header = 0
    if n_header and header_repeat:
        _set_repeat_header(rows[start])
        stats["header_repeat"] = stats.get("header_repeat", 0) + 1

    seen_tcs: List[Any] = []        # 强引用去重：合并单元格在同一行/跨行会重复出现
    for r, row in enumerate(rows):
        is_header = bool(n_header) and start <= r < start + n_header and header_style
        row_style = header_style if is_header else style
        for cell in row.cells:
            tc = cell._tc
            # 注意：不能用 id()/哈希去重——lxml 元素代理被回收后 id 会被复用，
            # 会导致某些单元格被误判为"已处理"而整格跳过（表头不加粗、字体不生效）。
            if any(tc is s for s in seen_tcs):
                continue
            seen_tcs.append(tc)
            for p in cell.paragraphs:
                format_paragraph(p, row_style, latin_font=latin_font,
                                 line_pt=line_pt, line_rule="atLeast",
                                 clear_left_indent=True,
                                 clear_char_format=clear_char_format)
                stats["table_paragraphs"] = stats.get("table_paragraphs", 0) + 1
            # 单元格内容上下居中
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            stats["cells_valigned"] = stats.get("cells_valigned", 0) + 1
    if n_header:
        stats["header_rows"] = stats.get("header_rows", 0) + 1


# --------------------------------------------------------------------------
# 六之二、页码（4 号半角宋体阿拉伯数字，单页码居右、双页码居左）
# --------------------------------------------------------------------------

def _set_run_font_only(run, font: str, size: float, bold: bool = False) -> None:
    """只设字体/字号，不清除其他字符格式（用于页脚域）。"""
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    for tag in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(tag), font)
    rFonts.attrib.pop(qn("w:hint"), None)
    run.font.size = Pt(size)
    run.font.bold = bold


def _append_page_field(p, font: str, size: float, dash: bool) -> None:
    """插入 PAGE 域（拆成多个 run，与 Word 自身产出的结构一致）。"""
    if dash:
        r = p.add_run("— ")
        _set_run_font_only(r, font, size)
    parts = (("w:fldChar", {"w:fldCharType": "begin"}, None),
             ("w:instrText", {"xml:space": "preserve"}, " PAGE "),
             ("w:fldChar", {"w:fldCharType": "separate"}, None),
             ("w:t", None, "1"),
             ("w:fldChar", {"w:fldCharType": "end"}, None))
    for tag, attrs, text in parts:
        run = p.add_run()
        el = OxmlElement(tag)
        for k, v in (attrs or {}).items():
            el.set(qn(k), v)
        if text is not None:
            el.text = text
        run._element.append(el)
        _set_run_font_only(run, font, size)
    if dash:
        r = p.add_run(" —")
        _set_run_font_only(r, font, size)


def _ensure_page_number(footer, align: int, font: str, size: float,
                        dash: bool, indent_pt: float = 0.0) -> str:
    """保证页脚里有居右/居左的页码域；已有内容不删除，只调整格式与对齐。

    indent_pt：页码距版心边「空几字」对应的磅值（GB/T 9704 为 1 字）。
    """
    target = None
    for p in footer.paragraphs:
        if "PAGE" in p._p.xml:
            target = p
            break
    status = "updated"
    if target is None:
        empty = [p for p in footer.paragraphs
                 if not p.text.strip() and not p.runs]
        if empty:
            target = empty[0]
        else:
            target = footer.add_paragraph()
        _append_page_field(target, font, size, dash)
        status = "created"
    target.paragraph_format.alignment = align
    _set_spacing(target, 0.0, 0.0, line_pt=None)
    pPr = target._p.get_or_add_pPr()
    ind = pPr.get_or_add_ind()
    for tag in ("w:firstLineChars", "w:firstLine", "w:hanging", "w:hangingChars",
                "w:leftChars", "w:left", "w:rightChars", "w:right"):
        ind.attrib.pop(qn(tag), None)
    if indent_pt:
        tw = str(int(round(indent_pt * 20)))
        if align == WD_ALIGN_PARAGRAPH.RIGHT:
            ind.set(qn("w:right"), tw)
        elif align == WD_ALIGN_PARAGRAPH.LEFT:
            ind.set(qn("w:left"), tw)
    for run in target.runs:
        _set_run_font_only(run, font, size)
    return status


def apply_page_setup(doc, opts: "Options") -> Optional[Dict[str, float]]:
    """按标准档案设置纸张与页边距（公司规范默认不改动页面）。"""
    if not opts.page_setup:
        return None
    ps = opts.page_setup
    for section in doc.sections:
        section.page_width = Mm(ps.get("page_w_mm", 210.0))
        section.page_height = Mm(ps.get("page_h_mm", 297.0))
        section.top_margin = Mm(ps.get("top_mm", 37.0))
        section.bottom_margin = Mm(ps.get("bottom_mm", 35.0))
        section.left_margin = Mm(ps.get("left_mm", 28.0))
        section.right_margin = Mm(ps.get("right_mm", 26.0))
        if ps.get("footer_mm"):
            section.footer_distance = Mm(ps["footer_mm"])
    return dict(ps)


def apply_page_number(doc, opts: "Options") -> Dict[str, Any]:
    """页码：单页码居右（奇/默认页脚）、双页码居左（偶数页页脚）。"""
    out: Dict[str, Any] = {"sections": 0, "created": 0, "updated": 0, "inherited": 0}
    settings = doc.settings.element
    settings.get_or_add_evenAndOddHeaders()          # 奇数页/偶数页不同
    for si, section in enumerate(doc.sections):
        out["sections"] += 1
        targets = [("footer", WD_ALIGN_PARAGRAPH.RIGHT),
                   ("even_page_footer", WD_ALIGN_PARAGRAPH.LEFT)]
        if section.different_first_page_header_footer:
            targets.append(("first_page_footer", WD_ALIGN_PARAGRAPH.RIGHT))
        for attr, align in targets:
            footer = getattr(section, attr)
            # 后续节的页脚若"同前节"，直接继承上一节已设好的页码，
            # 不去创建本节页脚定义，避免丢掉继承的页脚内容。
            if si > 0 and footer.is_linked_to_previous:
                out["inherited"] += 1
                continue
            try:
                st = _ensure_page_number(footer, align, FONT_SONG,
                                         opts.page_number_size, opts.page_number_dash,
                                         opts.page_number_indent_chars * opts.page_number_size)
            except Exception as exc:      # 页脚异常不应影响正文处理
                out.setdefault("errors", []).append(str(exc))
                continue
            out[st] = out.get(st, 0) + 1
    return out


# --------------------------------------------------------------------------
# 七、文档处理
# --------------------------------------------------------------------------

@dataclass
class Options:
    profile: str = "gb9704"             # company | gb9704（默认党政机关公文格式）
    numbering: str = "normalize"        # none | detect | normalize
    fill_missing: bool = False
    l3_space: str = "space"             # none | space | full（三级标题「1.」后加半角空格）
    skip_toc: bool = True
    clear_left_indent: bool = False
    clear_char_format: bool = True
    max_heading_chars: int = 0          # >0 时超长编号段落降级为正文
    heading_body_chars: int = 40        # 段首式标题（含句号/超长）按正文字体处理；0=关闭
    do_title: bool = True
    do_blank_line: bool = True
    convert_doc: bool = True
    convert_breaks: bool = True         # 手动换行符 -> 段落标记
    latin_font: str = FONT_LATIN
    # 版面与行距
    line_pt: float = LINE_FIXED_BODY
    table_line_pt: float = LINE_TABLE_ATLEAST
    page_setup: Optional[Dict[str, float]] = None
    chars_per_line: int = 0             # >0 时压缩字符间距，严格每行 N 字
    numbering_levels: int = 4
    # 落款
    do_signature: bool = True
    recipient_top: bool = False         # 主送机关居左顶格（GB/T 9704 7.3.2）
    arabic_date: bool = True            # 成文日期改写为阿拉伯数字（GB/T 9704 7.3.5.4）
    strip_spaces: bool = True           # 去掉段首段尾空格假缩进
    signature_mode: str = "simple"      # simple | seal | no_seal
    signature_indent_chars: float = 2.0     # 发文机关署名右缩进（字符）
    date_indent_chars: Optional[float] = None  # 成文日期右缩进，默认同署名
    # 表格表头
    header_rows: int = 1
    header_bold: bool = True
    header_repeat: bool = True
    # 页码
    page_number: bool = True
    page_number_size: float = SIZE_SIHAO   # 四号
    page_number_dash: bool = False         # 是否用一字线（— 1 —）
    page_number_indent_chars: float = 0.0  # 页码距版心边空几字
    levels: Dict[int, Dict[str, Any]] = field(
        default_factory=lambda: {k: dict(v) for k, v in DEFAULT_LEVELS.items()})
    table_style: Dict[str, Any] = field(default_factory=lambda: dict(DEFAULT_TABLE_STYLE))
    header_style: Dict[str, Any] = field(default_factory=lambda: dict(DEFAULT_HEADER_STYLE))

    def level(self, key: int) -> Dict[str, Any]:
        return self.levels.get(key, self.levels[BODY_LEVEL])

    @classmethod
    def from_profile(cls, key: str) -> "Options":
        """按标准档案生成一套默认参数。"""
        prof = PROFILES.get(key) or PROFILES[DEFAULT_PROFILE]
        return cls(
            profile=prof.key,
            l3_space=prof.l3_space,
            numbering_levels=prof.numbering_levels,
            line_pt=prof.line_pt,
            table_line_pt=prof.table_line_pt,
            page_setup=dict(prof.page_setup) if prof.page_setup else None,
            chars_per_line=prof.chars_per_line,
            heading_body_chars=prof.heading_body_chars,
            signature_mode=prof.signature_mode,
            signature_indent_chars=prof.signature_indent_chars,
            date_indent_chars=prof.date_indent_chars,
            recipient_top=prof.recipient_top,
            arabic_date=prof.arabic_date,
            strip_spaces=prof.strip_spaces,
            convert_breaks=prof.convert_breaks,
            page_number=prof.page_number,
            page_number_dash=prof.page_number_dash,
            page_number_indent_chars=prof.page_number_indent_chars,
            levels={k: dict(v) for k, v in prof.levels.items()},
            table_style=dict(prof.table_style),
            header_style=dict(prof.header_style),
        )

    def profile_note(self) -> str:
        prof = PROFILES.get(self.profile)
        return prof.note if prof else ""


def _iter_block_items(doc) -> Iterator[Any]:
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            yield Table(child, doc)


def _is_toc(p: Paragraph) -> bool:
    try:
        name = (p.style.name or "").lower()
    except Exception:
        name = ""
    if "toc" in name or "目录" in name:
        return True
    pPr = p._p.find(qn("w:pPr"))
    if pPr is not None:
        st = pPr.find(qn("w:pStyle"))
        if st is not None and "toc" in (st.get(qn("w:val")) or "").lower():
            return True
    return False


def _has_auto_numbering(p: Paragraph) -> bool:
    """段落在使用 Word 自动编号（编号列表 / 项目符号）时返回 True。"""
    pPr = p._p.find(qn("w:pPr"))
    if pPr is None:
        return False
    return pPr.find(qn("w:numPr")) is not None


def process_document(path: Path, opts: Options, out_path: Optional[Path] = None,
                     dry_run: bool = False) -> Dict[str, Any]:
    """处理单个 .docx / .docm 文件，返回处理报告。"""
    report: Dict[str, Any] = {
        "file": str(path), "status": "ok", "action": "modified", "title": "",
        "headings": {1: 0, 2: 0, 3: 0, 4: 0}, "body_paragraphs": 0, "tables": 0,
        "table_paragraphs": 0, "quotes_converted": 0, "number_fixed": 0,
        "renumbered": False, "blank_line_inserted": False, "toc_skipped": 0,
        "warnings": [], "bytes_before": 0, "bytes_after": 0,
        "signature": "", "date": "", "header_tables": 0, "header_repeat": 0,
        "page_number": {}, "date_converted": "", "heading_as_body": 0,
        "breaks_converted": 0,
    }
    data = path.read_bytes()
    report["bytes_before"] = len(data)
    try:
        doc = Document(io.BytesIO(data))
    except Exception as exc:
        report["status"] = "error"
        report["action"] = "failed"
        report["warnings"].append(f"无法打开文档：{exc}")
        return report

    levels = opts.levels
    qc = QuoteConverter()
    stats: Dict[str, int] = {}
    max_level = max(3, min(4, opts.numbering_levels))
    line_pt = opts.line_pt
    # 严格每行 N 字：按版心宽度压缩字符间距（1/20 磅）
    char_spacing = None
    if opts.chars_per_line and opts.page_setup:
        ps = opts.page_setup
        body_w_pt = (ps.get("page_w_mm", 210.0) - ps.get("left_mm", 28.0)
                     - ps.get("right_mm", 26.0)) * 72.0 / 25.4
        per_char = body_w_pt / opts.chars_per_line
        delta = (per_char - SIZE_SANHAO) * 20.0
        # 向下取整（压缩时更紧一点），确保 N 个字确实排得下
        char_spacing = int(math.floor(delta)) if delta <= -1 else \
            (int(math.ceil(delta)) if delta >= 1 else None)

    # ---------- 0. 手动换行符 -> 段落标记（公文要求用段落标记分段） ----------
    if opts.convert_breaks:
        br_created, br_unhandled = convert_breaks_in_document(doc)
        if br_created:
            report["breaks_converted"] = br_created
        if br_unhandled:
            report["warnings"].append(
                f"有 {br_unhandled} 处手动换行符位于超链接/域内，未能转换为段落标记")

    # ---------- 0. 页面设置（仅标准档案要求时） ----------
    ps_applied = apply_page_setup(doc, opts)
    if ps_applied:
        report["page_setup"] = ps_applied

    # ---------- 0. 分类：正文段落 / 目录段落 ----------
    body_paras: List[Paragraph] = []
    toc_count = 0
    for b in _iter_block_items(doc):
        if isinstance(b, Paragraph):
            if opts.skip_toc and _is_toc(b):
                toc_count += 1
            else:
                body_paras.append(b)
    report["toc_skipped"] = toc_count

    # ---------- 1. 标点全角化（正文 + 表格，含嵌套表） ----------
    for p in body_paras:
        qc.convert_paragraph(p)
    for tbl in all_tables(doc):
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    qc.convert_paragraph(p)

    # ---------- 1.5 去掉段首段尾空格（假缩进） ----------
    # 必须在识别落款、计算右缩进之前完成：否则「用空格顶出来的落款」
    # 在改成右对齐后，前导空格会把文字推回左边，看起来没有靠右。
    if opts.strip_spaces:
        stripped = 0
        for p in body_paras:
            if strip_paragraph_spaces(p):
                stripped += 1
        for tbl in all_tables(doc):
            for row in tbl.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        if strip_paragraph_spaces(p):
                            stripped += 1
        report["spaces_stripped"] = stripped

    # ---------- 2. 大标题识别 ----------
    non_empty = [i for i, p in enumerate(body_paras) if p.text.strip()]
    title_index: Optional[int] = None
    if opts.do_title and non_empty:
        first = non_empty[0]
        p0 = body_paras[first]
        text0 = p0.text.strip()
        if detect_heading(p0, first, max_level) is None and style_heading_level(p0) is None \
                and len(text0) <= 60:
            title_index = first
        elif style_heading_level(p0) is None and len(text0) <= 40:
            title_index = first
        else:
            report["warnings"].append(f"首段疑似不是大标题，未按大标题处理：{text0[:24]}")

    # ---------- 3. 标题识别 ----------
    headings: List[HeadingInfo] = []
    auto_num_count = 0
    l4_count = 0
    for i, p in enumerate(body_paras):
        if i == title_index or not p.text.strip():
            continue
        if _has_auto_numbering(p):
            auto_num_count += 1
        h = detect_heading(p, i, max_level)
        if h is None:
            if has_level4_number(p):
                l4_count += 1
            lvl = style_heading_level(p)
            if lvl:
                h = HeadingInfo(index=i, level=lvl, source="style")
            else:
                continue
        if opts.max_heading_chars and len(p.text.strip()) > opts.max_heading_chars:
            report["warnings"].append(
                f"第{i + 1}段 {len(p.text.strip())} 字，超过阈值按正文处理：{p.text.strip()[:20]}")
            continue
        headings.append(h)

    # ---------- 4. 编号规范化 / 乱号重排 ----------
    active = [h for h in headings if h.number_value is not None]
    if opts.fill_missing:
        active = list(headings)
    if opts.numbering == "normalize" and active:
        broken, plan = plan_renumber(active, max_level)
        renumber = broken or opts.fill_missing
        report["renumbered"] = bool(broken and not opts.fill_missing)
        for k, h in enumerate(active):
            value = plan.get(k, h.number_value) if renumber else h.number_value
            if value is None:
                continue
            consume, repl = numbering_replacement(body_paras[h.index], h, int(value),
                                                  opts.l3_space)
            old = body_paras[h.index].text[:consume]
            if old == repl and consume:
                continue
            if _replace_leading(body_paras[h.index], consume, repl):
                report["number_fixed"] += 1
            else:
                report["warnings"].append(f"第{h.index + 1}段编号改写失败（结构复杂，已保留原文）")
        if broken and opts.fill_missing:
            report["warnings"].append("编号存在乱序，已按层级重新编号并补齐缺失编号")
        elif broken:
            report["warnings"].append("编号存在重复/跳号，已按层级重新编号")

    # ---------- 4.5 落款识别（署名 / 成文日期） ----------
    sign_idx: Optional[int] = None
    date_idx: Optional[int] = None
    if opts.do_signature:
        sign_idx, date_idx = find_signature(body_paras, title_index,
                                            {h.index for h in headings})

    # ---------- 4.55 成文日期改为阿拉伯数字（GB/T 9704 7.3.5.4） ----------
    # 必须在计算落款缩进之前完成，否则用的是旧文本宽度
    if opts.arabic_date and date_idx is not None:
        old_text = body_paras[date_idx].text
        new_text, changed, note = normalize_date_text(old_text)
        if changed:
            if replace_paragraph_text(body_paras[date_idx], new_text):
                report["date_converted"] = note
            else:
                report["warnings"].append(
                    f"成文日期改为阿拉伯数字失败（段落结构复杂）：{old_text.strip()}")
        elif note:
            report["warnings"].append(f"成文日期未改写：{note}")

    # ---------- 4.6 主送机关识别（GB/T 9704 7.3.2：标题下空一行、居左顶格） ----------
    recipient_idx: set = set()
    if opts.recipient_top and title_index is not None:
        for i in range(title_index + 1, min(title_index + 5, len(body_paras))):
            text = body_paras[i].text.strip()
            if not text:
                continue
            if len(text) <= 60 and text.endswith(("：", ":")) \
                    and i not in {h.index for h in headings}:
                recipient_idx.add(i)
            else:
                break
        if recipient_idx:
            report["recipients"] = len(recipient_idx)

    # ---------- 5. 格式套用（先格式化，再插入空行，避免段落索引错位） ----------
    if title_index is not None:
        tp = body_paras[title_index]
        report["title"] = tp.text.strip()
        format_paragraph(tp, levels[TITLE_LEVEL], latin_font=opts.latin_font,
                         line_pt=line_pt, clear_left_indent=True,
                         clear_char_format=opts.clear_char_format,
                         char_spacing_twips=char_spacing)

    # 落款：右对齐 + 右空 N 字
    #   simple  = 署名、日期各按配置字数（公司规范）
    #   seal    = 成文日期右空四字，发文机关署名以成文日期为准居中（GB/T 9704 7.3.5.1）
    #   no_seal = 署名右空二字、日期首字比署名首字右移二字（GB/T 9704 7.3.5.2）
    sign_chars = opts.signature_indent_chars
    date_chars = opts.date_indent_chars if opts.date_indent_chars is not None else sign_chars
    if opts.signature_mode in ("seal", "no_seal") and (sign_idx is not None or date_idx is not None):
        w_d = _text_width_chars(body_paras[date_idx].text.strip()) if date_idx is not None else 0.0
        w_s = _text_width_chars(body_paras[sign_idx].text.strip()) if sign_idx is not None else 0.0
        base = opts.signature_indent_chars
        if opts.signature_mode == "seal":
            r_d = opts.date_indent_chars if opts.date_indent_chars is not None else 4.0
            date_chars = r_d
            sign_chars = max(0.0, r_d + (w_d - w_s) / 2.0)
        elif w_d <= w_s:
            sign_chars = base
            date_chars = max(0.0, w_s - w_d)
        else:
            date_chars = base
            sign_chars = base + (w_d - w_s) + base
        report["signature_indent"] = round(sign_chars, 2)
        report["date_indent"] = round(date_chars, 2)
    sign_style = dict(levels[SIGN_LEVEL], right_indent_chars=sign_chars)
    date_style = dict(levels[DATE_LEVEL], right_indent_chars=date_chars)

    heading_map = {h.index: h for h in headings}
    for i, p in enumerate(body_paras):
        if i == title_index:
            continue
        if i in (sign_idx, date_idx):
            style = sign_style if i == sign_idx else date_style
            format_paragraph(p, style, latin_font=opts.latin_font,
                             line_pt=line_pt, clear_left_indent=True,
                             clear_char_format=opts.clear_char_format,
                             char_spacing_twips=char_spacing)
            if i == sign_idx:
                report["signature"] = p.text.strip()
            else:
                report["date"] = p.text.strip()
                if not re.search(r"[0-9０-９]", p.text):
                    report["warnings"].append(
                        f"成文日期「{p.text.strip()}」仍含中文数字，"
                        f"GB/T 9704 7.3.5.4 要求用阿拉伯数字将年、月、日标全")
            continue
        if not p.text.strip():
            format_paragraph(p, dict(levels[BODY_LEVEL], indent_chars=0),
                             latin_font=opts.latin_font, line_pt=line_pt,
                             clear_left_indent=opts.clear_left_indent,
                             clear_char_format=opts.clear_char_format)
            continue
        if i in recipient_idx:
            # 主送机关：居左顶格，回行也顶格
            format_paragraph(p, dict(levels[BODY_LEVEL], indent_chars=0),
                             latin_font=opts.latin_font, line_pt=line_pt,
                             clear_left_indent=True,
                             clear_char_format=opts.clear_char_format,
                             char_spacing_twips=char_spacing)
            report["body_paragraphs"] += 1
            continue
        h = heading_map.get(i)
        if h is not None:
            style = levels.get(h.level, levels[BODY_LEVEL])
            # 段首式标题（「（二）明确分工。办公室牵头……」）整段是正文，
            # 字体按正文处理，避免一大段正文被套成楷体；编号仍照常规范化。
            if opts.heading_body_chars and _looks_like_body_heading(
                    p.text, opts.heading_body_chars):
                style = levels[BODY_LEVEL]
                stats["heading_as_body"] = stats.get("heading_as_body", 0) + 1
            format_paragraph(p, style, latin_font=opts.latin_font, line_pt=line_pt,
                             clear_left_indent=True,
                             clear_char_format=opts.clear_char_format,
                             char_spacing_twips=char_spacing)
            report["headings"][h.level] = report["headings"].get(h.level, 0) + 1
            if h.number_value is None:
                note = "（可用 --fill-missing 自动补号）" if not opts.fill_missing else ""
                report["warnings"].append(
                    f"第{i + 1}段按「{h.source}」识别为{h.level}级标题但无编号{note}："
                    f"{p.text.strip()[:20]}")
            elif h.level > 1 and not any(
                    hh.level == h.level - 1 and hh.index < i for hh in headings):
                report["warnings"].append(
                    f"第{i + 1}段为{h.level}级标题，但其前面没有{h.level - 1}级标题（层级跳跃）")
        else:
            format_paragraph(p, levels[BODY_LEVEL], latin_font=opts.latin_font,
                             line_pt=line_pt,
                             clear_left_indent=opts.clear_left_indent,
                             clear_char_format=opts.clear_char_format,
                             char_spacing_twips=char_spacing)
            report["body_paragraphs"] += 1

    # ---------- 6. 大标题后的空行（最后插入，不影响上面的索引） ----------
    if title_index is not None and opts.do_blank_line:
        tp = body_paras[title_index]
        nxt = body_paras[title_index + 1] if title_index + 1 < len(body_paras) else None
        if nxt is None or nxt.text.strip():
            new_el = OxmlElement("w:p")
            tp._p.addnext(new_el)
            spacer = Paragraph(new_el, tp._parent)
            format_paragraph(spacer, levels[SPACER_LEVEL], latin_font=opts.latin_font,
                             line_pt=line_pt, clear_left_indent=True,
                             clear_char_format=opts.clear_char_format)
            report["blank_line_inserted"] = True

    # ---------- 7. 表格（含表头加粗、跨页重复标题行） ----------
    header_style = opts.header_style if opts.header_bold else opts.table_style
    for tbl in doc.tables:
        format_table(tbl, doc, opts.table_style, stats, opts.latin_font,
                     clear_char_format=opts.clear_char_format,
                     header_style=header_style,
                     header_rows=opts.header_rows,
                     header_repeat=opts.header_repeat,
                     line_pt=opts.table_line_pt)
    report["tables"] = stats.get("tables", 0)
    report["table_paragraphs"] = stats.get("table_paragraphs", 0)
    report["header_tables"] = stats.get("header_rows", 0)
    report["header_repeat"] = stats.get("header_repeat", 0)
    report["heading_as_body"] = stats.get("heading_as_body", 0)
    report["quotes_converted"] = qc.count

    # ---------- 7.5 页码：4 号半角宋体，单页码居右、双页码居左 ----------
    if opts.page_number:
        pn = apply_page_number(doc, opts)
        report["page_number"] = pn
        if pn.get("errors"):
            report["warnings"].append(f"页码设置部分失败：{pn['errors'][0]}")

    if auto_num_count:
        report["warnings"].append(
            f"发现 {auto_num_count} 段使用 Word 自动编号（项目符号/编号列表），未做改动，"
            f"如需转为固定编号请联系维护者确认规则")
    if l4_count and max_level < 4:
        report["warnings"].append(
            f"发现 {l4_count} 段四级编号「（1）」，本档案未定义其格式，已按正文处理")

    # ---------- 8. 保存 ----------
    if dry_run:
        report["action"] = "dry-run"
        return report
    target = Path(out_path) if out_path else path
    buf = io.BytesIO()
    doc.save(buf)
    report["bytes_after"] = buf.tell()
    if not out_path or Path(out_path) != path:
        target.parent.mkdir(parents=True, exist_ok=True)
    tmp = target.with_name(target.name + ".tmp")
    tmp.write_bytes(buf.getvalue())
    # Windows 上杀毒软件/索引器可能短暂占用刚写好的文件，替换失败时重试
    last: Optional[Exception] = None
    for attempt in range(5):
        try:
            os.replace(tmp, target)
            last = None
            break
        except OSError as exc:
            last = exc
            time.sleep(0.2 * (attempt + 1))
    if last is not None:
        try:
            tmp.unlink()
        except OSError:
            pass
        raise last
    return report


# --------------------------------------------------------------------------
# 八、.doc 转换与文件夹批处理
# --------------------------------------------------------------------------

def convert_doc_to_docx(src: Path, dst: Path) -> bool:
    """用本机 Word 把 .doc 转为 .docx（需要安装 Word）。"""
    try:
        import win32com.client as win32  # type: ignore
    except Exception:
        return False
    word = None
    try:
        word = win32.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        d = word.Documents.Open(str(src), ReadOnly=True, AddToRecentFiles=False)
        d.SaveAs2(str(dst), FileFormat=12)      # 12 = wdFormatXMLDocument (.docx)
        d.Close(False)
        return True
    except Exception:
        return False
    finally:
        try:
            if word is not None:
                word.Quit()
        except Exception:
            pass


def collect_files(folder: Path, recursive: bool, match: Optional[str],
                  exclude: Optional[str], skip_dirs: Sequence[Path]) -> List[Path]:
    files: List[Path] = []
    for pat in ("*.docx", "*.docm"):
        it = folder.rglob(pat) if recursive else folder.glob(pat)
        files.extend(it)
    skips = {d.resolve() for d in skip_dirs}
    keep: List[Path] = []
    for f in files:
        if f.name.startswith("~$"):
            continue
        rp = f.resolve()
        if any(s == rp.parent or s in rp.parents for s in skips):
            continue
        if match and not f.match(match):
            continue
        if exclude and f.match(exclude):
            continue
        keep.append(f)
    return sorted(set(keep))


def inspect_one(f: Path) -> Dict[str, Any]:
    """单个文档的结构体检（不改动文件）。"""
    item: Dict[str, Any] = {"file": str(f), "name": f.name, "status": "ok"}
    try:
        doc = Document(io.BytesIO(f.read_bytes()))
        paras = list(doc.paragraphs)
        heads: Dict[int, List[str]] = {1: [], 2: [], 3: [], 4: []}
        for i, p in enumerate(paras):
            h = detect_heading(p, i)
            if h and h.level in heads:
                heads[h.level].append(p.text.strip()[:40])
        item.update({
            "paragraphs": len(paras),
            "tables": len(doc.tables),
            "title": next((p.text.strip() for p in paras if p.text.strip()), ""),
            "level1": heads[1][:30], "level2": heads[2][:30],
            "level3": heads[3][:30], "level4": heads[4][:30],
            "counts": {k: len(v) for k, v in heads.items()},
        })
    except Exception as exc:
        item["status"] = "error"
        item["error"] = str(exc)
    return item


def inspect_folder(folder: Path, recursive: bool = False) -> List[Dict[str, Any]]:
    """只体检不修改：列出文档结构、标题层级与疑似问题。"""
    return [inspect_one(f)
            for f in collect_files(folder, recursive, None, None, [folder / "_backup"])]


def format_files(files: Sequence[Path], *, opts: Optional[Options] = None,
                 outdir: Optional[str | Path] = None, backup: bool = True,
                 dry_run: bool = False, progress=None,
                 write_report: bool = False) -> Dict[str, Any]:
    """按文件清单批量规范（GUI 里选一个或多个文件时使用）。"""
    opts = opts or Options.from_profile(DEFAULT_PROFILE)
    out_dir = Path(outdir) if outdir else None
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    profile_name = PROFILES[opts.profile].name if opts.profile in PROFILES else opts.profile
    result: Dict[str, Any] = {
        "folder": "（按文件选择）", "time": stamp, "profile": opts.profile,
        "profile_name": profile_name,
        "mode": "dry-run" if dry_run else "write",
        "backup": None, "outdir": str(out_dir) if out_dir else None,
        "total": 0, "ok": 0, "error": 0, "reports": [],
        "doc_converted": [], "doc_failed": [],
        "options": _options_dict(opts),
    }
    todo: List[Path] = []
    for raw in files:
        f = Path(raw)
        if not f.is_file():
            result["doc_failed"].append({"file": str(f), "reason": "文件不存在"})
            continue
        if f.suffix.lower() == ".doc":
            if not opts.convert_doc:
                result["doc_failed"].append({"file": str(f), "reason": "已关闭 .doc 转换"})
                continue
            target_docx = f.with_suffix(".docx")
            if target_docx.exists():
                todo.append(target_docx)
                continue
            if dry_run:
                result["doc_converted"].append(str(target_docx) + "（演练，未实际转换）")
                continue
            if not convert_doc_to_docx(f, target_docx):
                result["doc_failed"].append(
                    {"file": str(f), "reason": "转换失败：未安装 Word 或文件受损/加密"})
                continue
            if backup:
                bak_dir = f.parent / "_backup"
                bak_dir.mkdir(parents=True, exist_ok=True)
                shutil.copy2(f, bak_dir / f.name)
            result["doc_converted"].append(str(target_docx))
            todo.append(target_docx)
        elif f.suffix.lower() in (".docx", ".docm"):
            todo.append(f)
        else:
            result["doc_failed"].append({"file": str(f), "reason": "不支持的文件类型"})

    todo = sorted(set(todo))
    result["total"] = len(todo)
    folders: List[str] = []
    for i, f in enumerate(todo, 1):
        if progress:
            progress(i, len(todo), f)
        if not dry_run and backup and not out_dir:
            bak_dir = f.parent / "_backup"
            bak_dir.mkdir(parents=True, exist_ok=True)
            if not (bak_dir / f.name).exists():
                shutil.copy2(f, bak_dir / f.name)
            if str(bak_dir) not in folders:
                folders.append(str(bak_dir))
        target = (out_dir / f.name) if out_dir else None
        try:
            rpt = process_document(f, opts, out_path=target, dry_run=dry_run)
        except Exception as exc:
            rpt = {"file": str(f), "status": "error", "action": "failed",
                   "warnings": [f"处理异常：{exc}"], "traceback": traceback.format_exc()}
        result["reports"].append(rpt)
        if rpt.get("status") == "ok":
            result["ok"] += 1
        else:
            result["error"] += 1
    if folders:
        result["backup"] = folders[0] if len(folders) == 1 else f"{len(folders)} 个 _backup 文件夹"

    if not dry_run and result["total"] and write_report:
        base = out_dir if out_dir else Path(todo[0]).parent
        base.mkdir(parents=True, exist_ok=True)
        rpt_path = base / f"_format_report_{stamp}.json"
        rpt_path.write_text(json.dumps(result, ensure_ascii=False, indent=2),
                            encoding="utf-8")
        result["report_file"] = str(rpt_path)
    return result


def _options_dict(opts: Options) -> Dict[str, Any]:
    """把参数整理成可写入报告的字典。"""
    return {
        "profile": opts.profile,
        "profile_name": PROFILES[opts.profile].name if opts.profile in PROFILES else opts.profile,
        "numbering": opts.numbering, "fill_missing": opts.fill_missing,
        "l3_space": opts.l3_space, "skip_toc": opts.skip_toc,
        "clear_left_indent": opts.clear_left_indent,
        "clear_char_format": opts.clear_char_format,
        "max_heading_chars": opts.max_heading_chars,
        "do_title": opts.do_title, "do_blank_line": opts.do_blank_line,
        "do_signature": opts.do_signature, "convert_doc": opts.convert_doc,
        "latin_font": opts.latin_font,
        "line_fixed_pt": opts.line_pt, "table_line_atleast_pt": opts.table_line_pt,
        "page_setup": opts.page_setup, "chars_per_line": opts.chars_per_line,
        "convert_breaks": opts.convert_breaks, "heading_body_chars": opts.heading_body_chars,
        "recipient_top": opts.recipient_top, "arabic_date": opts.arabic_date,
        "signature_mode": opts.signature_mode,
        "signature_indent_chars": opts.signature_indent_chars,
        "date_indent_chars": opts.date_indent_chars,
        "header_rows": opts.header_rows, "header_bold": opts.header_bold,
        "header_repeat": opts.header_repeat,
        "page_number": opts.page_number, "page_number_size": opts.page_number_size,
        "page_number_dash": opts.page_number_dash,
        "page_number_indent_chars": opts.page_number_indent_chars,
        "levels": {str(k): v for k, v in opts.levels.items()},
        "table_style": opts.table_style,
        "header_style": opts.header_style,
    }


def format_folder(folder: str | Path, *, recursive: bool = False,
                  match: Optional[str] = None, exclude: Optional[str] = None,
                  outdir: Optional[str | Path] = None, backup: bool = True,
                  dry_run: bool = False, opts: Optional[Options] = None,
                  progress=None, write_report: bool = False) -> Dict[str, Any]:
    """批量规范一个文件夹下的 Word 文档，返回结构化报告。"""
    folder = Path(folder)
    if not folder.is_dir():
        raise NotADirectoryError(f"不是有效文件夹：{folder}")
    opts = opts or Options.from_profile(DEFAULT_PROFILE)
    backup_dir = folder / "_backup"
    out_dir = Path(outdir) if outdir else None
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    files = collect_files(folder, recursive, match, exclude,
                          [backup_dir] + ([out_dir] if out_dir else []))
    doc_files: List[Path] = []
    if opts.convert_doc:
        it = folder.rglob("*.doc") if recursive else folder.glob("*.doc")
        doc_files = [f for f in it if not f.name.startswith("~$")
                     and "_backup" not in f.parts]

    profile_name = PROFILES[opts.profile].name if opts.profile in PROFILES else opts.profile
    result: Dict[str, Any] = {
        "folder": str(folder), "time": stamp,
        "profile": opts.profile,
        "profile_name": profile_name,
        "mode": "dry-run" if dry_run else "write",
        "backup": str(backup_dir) if (backup and not dry_run and not out_dir) else None,
        "outdir": str(out_dir) if out_dir else None,
        "total": 0, "ok": 0, "error": 0, "reports": [],
        "doc_converted": [], "doc_failed": [],
        "options": _options_dict(opts),
    }

    # .doc -> .docx（需要本机 Word）
    for d in doc_files:
        target_docx = d.with_suffix(".docx")
        if target_docx.exists():
            result["doc_failed"].append(
                {"file": str(d), "reason": "同名 .docx 已存在，未转换"})
            continue
        if dry_run:
            result["doc_converted"].append(str(target_docx) + "（演练，未实际转换）")
            continue
        if not convert_doc_to_docx(d, target_docx):
            result["doc_failed"].append(
                {"file": str(d), "reason": "转换失败：未安装 Word 或文件受损/加密"})
            continue
        if backup:
            backup_dir.mkdir(parents=True, exist_ok=True)
            shutil.copy2(d, backup_dir / d.name)
        result["doc_converted"].append(str(target_docx))
        files.append(target_docx)

    files = sorted(set(files))
    result["total"] = len(files)
    for i, f in enumerate(files, 1):
        if progress:
            progress(i, len(files), f)
        if not dry_run and backup and not out_dir:
            backup_dir.mkdir(parents=True, exist_ok=True)
            bak = backup_dir / f.name
            if not bak.exists():
                shutil.copy2(f, bak)
        target = (out_dir / f.relative_to(folder)) if out_dir else None
        try:
            rpt = process_document(f, opts, out_path=target, dry_run=dry_run)
        except Exception as exc:
            rpt = {"file": str(f), "status": "error", "action": "failed",
                   "warnings": [f"处理异常：{exc}"],
                   "traceback": traceback.format_exc()}
        result["reports"].append(rpt)
        if rpt.get("status") == "ok":
            result["ok"] += 1
        else:
            result["error"] += 1

    if not dry_run and result["total"] and write_report:
        rpt_path = folder / f"_format_report_{stamp}.json"
        rpt_path.write_text(json.dumps(result, ensure_ascii=False, indent=2),
                            encoding="utf-8")
        result["report_file"] = str(rpt_path)
    return result


# --------------------------------------------------------------------------
# 九、命令行
# --------------------------------------------------------------------------

def _read_config(path: Optional[str]) -> Dict[str, Any]:
    """读取配置文件（utf-8-sig：兼容 Windows 记事本 / PowerShell 保存的带 BOM 的 JSON）。"""
    if not path:
        return {}
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def _apply_config(cfg: Dict[str, Any], opts: Options) -> Options:
    """把配置写入参数；profile 不在其中（由命令行/界面决定选择哪套档案）。"""
    for k, v in cfg.items():
        if k.startswith("_") or k == "profile":
            continue
        if k == "levels":
            for lvl, st in v.items():
                key = int(lvl)
                merged = dict(opts.levels.get(key, {}))
                merged.update(st)          # 只覆盖配置里写了的字段
                opts.levels[key] = merged
        elif k in ("table_style", "header_style"):
            merged = dict(getattr(opts, k))
            merged.update(v)
            setattr(opts, k, merged)
        elif hasattr(opts, k):
            setattr(opts, k, v)
    return opts


def _load_config(path: Optional[str], opts: Options) -> Options:
    return _apply_config(_read_config(path), opts)


def summary_text(result: Dict[str, Any], dry_run: bool = False) -> str:
    """生成中文处理摘要（命令行打印与图形界面共用）。"""
    out: List[str] = []
    p = out.append
    p("=" * 70)
    p(f"标准档案：{result.get('profile_name', '')}")
    p(f"对象：{result.get('folder', '')}")
    mode = "仅体检（未写入）" if dry_run else "已写入"
    if result.get("mode") == "dry-run":
        mode = "演练（未写入）"
    if result.get("backup"):
        mode += f"　备份目录：{result['backup']}"
    if result.get("outdir"):
        mode += f"　输出目录：{result['outdir']}"
    p(f"模式：{mode}")
    p(f"文件：{result['total']} 个　成功 {result['ok']}　失败 {result['error']}")
    if result.get("doc_converted"):
        p(f".doc 已转换：{len(result['doc_converted'])} 个")
    for x in result.get("doc_failed", []):
        p(f"  × {Path(x['file']).name}：{x['reason']}")
    p("-" * 70)
    for r in result["reports"]:
        flag = "OK " if r.get("status") == "ok" else "ERR"
        p(f"[{flag}] {Path(r['file']).name}")
        if r.get("status") != "ok":
            for w in r.get("warnings", []):
                p(f"       ! {w}")
            continue
        h = r.get("headings", {})
        p(f"       大标题：{r.get('title') or '（未识别）'}"
          f"　空行：{'已插入' if r.get('blank_line_inserted') else '无需'}")
        p(f"       标题 一/（一）/1./（1） = "
          f"{h.get(1, 0)}/{h.get(2, 0)}/{h.get(3, 0)}/{h.get(4, 0)}"
          f"　正文段 {r.get('body_paragraphs', 0)}"
          f"　表格 {r.get('tables', 0)}（{r.get('table_paragraphs', 0)} 段）")
        sign_line = (f"       落款：{r.get('signature') or '（未识别）'}"
                     f"　成文日期：{r.get('date') or '（未识别）'}")
        if r.get("date_converted"):
            sign_line += f"（已转为阿拉伯数字）"
        if r.get("signature_indent") is not None:
            sign_line += (f"　右空：署名 {r['signature_indent']} 字"
                          f"／日期 {r['date_indent']} 字")
        p(sign_line)
        pn = r.get("page_number") or {}
        p(f"       引号 {r.get('quotes_converted', 0)} 处"
          f"　编号修正 {r.get('number_fixed', 0)} 处"
          f"　乱号重排：{'是' if r.get('renumbered') else '否'}"
          f"　跳过目录 {r.get('toc_skipped', 0)} 段")
        if r.get("breaks_converted"):
            p(f"       手动换行符（Shift+Enter）已转段落标记：{r['breaks_converted']} 处")
        if r.get("heading_as_body"):
            p(f"       段首式标题（编号后直接跟正文）{r['heading_as_body']} 段"
              f"已按正文字体处理（编号仍已规范化）")
        if pn:
            p(f"       页码：新建 {pn.get('created', 0)} 个页脚"
              f"　沿用并改格式 {pn.get('updated', 0)} 个"
              f"　继承上一节 {pn.get('inherited', 0)} 个"
              f"　节数 {pn.get('sections', 0)}")
        if r.get("page_setup"):
            ps = r["page_setup"]
            p(f"       页面：A4 {ps.get('page_w_mm')}×{ps.get('page_h_mm')}mm"
              f"　页边距 上{ps.get('top_mm')}/下{ps.get('bottom_mm')}"
              f"/左{ps.get('left_mm')}/右{ps.get('right_mm')}mm")
        if r.get("header_tables"):
            o = result.get("options", {})
            p(f"       表头：{r['header_tables']} 个表已处理"
              f"（加粗={'是' if o.get('header_bold') else '否'}"
              f"　跨页重复={'是' if o.get('header_repeat') else '否'}"
              f"　重复生效 {r.get('header_repeat', 0)} 个）")
        for w in r.get("warnings", [])[:8]:
            p(f"       ! {w}")
        if len(r.get("warnings", [])) > 8:
            p(f"       ! …另有 {len(r['warnings']) - 8} 条提示，详见报告文件")
    if result.get("report_file"):
        p("-" * 70)
        p(f"完整报告：{result['report_file']}")
    p("-" * 70)
    p(f"{__product__} v{__version__}　作者：{__author__}")
    p(f"{__copyright__}　{__promo__}")
    return "\n".join(out)


def _print_summary(result: Dict[str, Any], dry_run: bool) -> None:
    print(summary_text(result, dry_run))


def build_options(args) -> Options:
    """优先级：标准档案默认值 < 配置文件 < 命令行显式参数。

    档案选择：--profile 显式给出时以命令行为准，否则用配置文件里的 profile，最后默认 company。
    """
    cfg = _read_config(getattr(args, "config", None))
    key = getattr(args, "profile", None) or cfg.get("profile") or DEFAULT_PROFILE
    if key not in PROFILES:
        raise ValueError(f"未知的标准档案：{key}（可选：{'、'.join(PROFILES)}）")
    opts = _apply_config(cfg, Options.from_profile(key))

    def take(name, attr=None):
        v = getattr(args, name, None)
        if v is not None:
            setattr(opts, attr or name, v)

    take("numbering")
    take("l3_space")
    take("max_heading_chars")
    take("heading_body_chars")
    take("signature_indent", "signature_indent_chars")
    take("date_indent", "date_indent_chars")
    take("header_rows")
    take("page_number_size")
    take("signature_mode")
    take("chars_per_line")
    take("latin_font")
    for arg, attr in (("no_skip_toc", "skip_toc"), ("no_title", "do_title"),
                      ("no_blank_line", "do_blank_line"),
                      ("no_convert_doc", "convert_doc"),
                      ("no_signature", "do_signature"),
                      ("no_arabic_date", "arabic_date"),
                      ("keep_spaces", "strip_spaces"),
                      ("keep_breaks", "convert_breaks"),
                      ("no_header_bold", "header_bold"),
                      ("no_header_repeat", "header_repeat"),
                      ("no_page_number", "page_number")):
        if getattr(args, arg, False):
            setattr(opts, attr, False)
    if args.fill_missing:
        opts.fill_missing = True
    if args.clear_left_indent:
        opts.clear_left_indent = True
    if args.keep_char_format:
        opts.clear_char_format = False
    if args.page_number_dash:
        opts.page_number_dash = True
    return opts


def main(argv: Optional[Sequence[str]] = None) -> int:
    ap = argparse.ArgumentParser(
        description="Word 文档批量格式规范化（公司规范 / 公文体例）",
        formatter_class=argparse.RawTextHelpFormatter)
    ap.add_argument("folder", nargs="?", help="待处理文件夹")
    ap.add_argument("--profile", choices=list(PROFILES.keys()), default=None,
                    help="标准档案：company 公司一般规范（默认）／gb9704 党政机关公文格式 GB/T 9704—2012")
    ap.add_argument("--list-profiles", action="store_true", help="列出可用标准档案后退出")
    ap.add_argument("--inspect", action="store_true", help="只体检不改动，输出结构清单")
    ap.add_argument("--json", action="store_true", help="以 JSON 输出结果（供对话/脚本调用）")
    ap.add_argument("--dry-run", action="store_true", help="演练：分析但不写入")
    ap.add_argument("--recursive", action="store_true", help="递归处理子文件夹")
    ap.add_argument("--match", help="只处理匹配的文件名通配符，例如：关于*的通知.docx")
    ap.add_argument("--exclude", help="排除匹配的文件名通配符")
    ap.add_argument("--outdir", help="输出到新目录（原文件不动）")
    ap.add_argument("--no-backup", action="store_true", help="不备份原文件（默认备份到 _backup）")
    ap.add_argument("--config", help="JSON 配置文件，可覆盖字体/字号/层级映射/表格样式")
    ap.add_argument("--numbering", choices=["none", "detect", "normalize"],
                    default="normalize",
                    help="编号处理：none 只套格式；detect 只识别；normalize 规范编号并修正乱号（默认）")
    ap.add_argument("--fill-missing", action="store_true",
                    help="为「标题N」样式但无编号的段落自动补编号（默认关闭）")
    ap.add_argument("--l3-space", choices=["none", "space", "full"], default=None,
                    help="三级标题「1.」之后的空白：space 半角空格（默认）／full 全角空格／none 保持原样")
    ap.add_argument("--max-heading-chars", type=int, default=None,
                    help="编号段落超过该字数时降级为正文（0 = 不限制）")
    ap.add_argument("--heading-body-chars", type=int, default=None,
                    help="段首式标题（编号后直接跟正文，含句号或超过 N 字）按正文字体处理，"
                         "默认 40；设为 0 关闭该兜底")
    ap.add_argument("--clear-left-indent", action="store_true",
                    help="同时清除段落左缩进（默认保留，避免破坏落款等排版）")
    ap.add_argument("--keep-char-format", action="store_true",
                    help="保留原有加粗/颜色/下划线等字符级格式（默认清除）")
    ap.add_argument("--no-skip-toc", action="store_true", help="目录段落也一并规范（默认跳过）")
    ap.add_argument("--no-title", action="store_true", help="不识别、不处理大标题")
    ap.add_argument("--no-blank-line", action="store_true", help="不自动在大标题后插入空行")
    ap.add_argument("--no-convert-doc", action="store_true", help="不处理 .doc 旧格式")
    # 落款
    ap.add_argument("--no-signature", action="store_true",
                    help="不识别、不处理落款（署名与成文日期）")
    ap.add_argument("--no-arabic-date", action="store_true",
                    help="不把中文数字的成文日期改写为阿拉伯数字（默认改写）")
    ap.add_argument("--keep-spaces", action="store_true",
                    help="保留段首段尾的空格（默认清除，以免「用空格顶出来」的落款右对齐后不靠右）")
    ap.add_argument("--keep-breaks", action="store_true",
                    help="保留手动换行符（Shift+Enter，默认转换为段落标记）")
    ap.add_argument("--report", action="store_true",
                    help="在目标文件夹生成 _format_report_*.json 详细报告（默认不生成）")
    ap.add_argument("--signature-mode", choices=["simple", "seal", "no_seal"], default=None,
                    help="落款规则：simple 固定右缩进（公司规范）／seal 加盖印章（日期右空四字、署名居中）"
                         "／no_seal 不加盖印章（署名右空二字、日期首字右移二字）")
    ap.add_argument("--signature-indent", type=float, default=None,
                    help="发文机关署名右缩进字符数（默认随标准档案）")
    ap.add_argument("--date-indent", type=float, default=None,
                    help="成文日期右缩进字符数（默认随标准档案）")
    # 表格表头
    ap.add_argument("--header-rows", type=int, default=None,
                    help="表头行数，默认 1；设为 0 表示不处理表头")
    ap.add_argument("--no-header-bold", action="store_true", help="表头不加粗")
    ap.add_argument("--no-header-repeat", action="store_true", help="表头不跨页重复")
    # 页码
    ap.add_argument("--no-page-number", action="store_true", help="不设置页码")
    ap.add_argument("--page-number-size", type=float, default=None,
                    help="页码字号（磅），默认 14（四号）")
    ap.add_argument("--page-number-dash", action="store_true",
                    help="页码两侧加一字线（— 1 —，国标样式）")
    # 版式
    ap.add_argument("--chars-per-line", type=int, default=None,
                    help="严格每行 N 字（压缩字符间距），如 28；默认不压缩")
    ap.add_argument("--latin-font", default=None, help="西文/数字字体，默认 Times New Roman")
    ap.add_argument("--version", action="version", version=__about__)
    args = ap.parse_args(argv)

    if args.list_profiles:
        for key, prof in PROFILES.items():
            print(f"[{key}] {prof.name}")
            print(f"      {prof.note}")
        return 0

    folder = Path(args.folder)
    try:
        opts = build_options(args)
    except Exception as exc:
        print(f"配置文件读取失败：{args.config}\n  {exc}", file=sys.stderr)
        return 2

    if args.inspect:
        data = inspect_folder(folder, args.recursive)
        if args.json:
            print(json.dumps(data, ensure_ascii=False, indent=2))
        else:
            print(f"共 {len(data)} 个文档（仅体检，未修改）：\n" + "-" * 70)
            for d in data:
                if d.get("status") != "ok":
                    print(f"[ERR] {d['name']}：{d.get('error')}")
                    continue
                c = d["counts"]
                print(f"{d['name']}")
                print(f"    段落 {d['paragraphs']}　表格 {d['tables']}"
                      f"　编号标题 一/（一）/1. = {c[1]}/{c[2]}/{c[3]}")
                print(f"    首段（疑似大标题）：{d['title'][:40]}")
                for lvl, label in ((1, "一、"), (2, "（一）"), (3, "1.")):
                    if d[f"level{lvl}"]:
                        print(f"    {label} {d[f'level{lvl}'][0]}")
        return 0

    def progress(i, n, f):
        print(f"  [{i}/{n}] {f.name}", flush=True)

    try:
        result = format_folder(
            folder, recursive=args.recursive, match=args.match, exclude=args.exclude,
            outdir=args.outdir, backup=not args.no_backup, dry_run=args.dry_run,
            opts=opts, progress=None if args.json else progress,
            write_report=args.report)
    except Exception as exc:
        print(f"处理失败：{exc}", file=sys.stderr)
        return 2

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        _print_summary(result, args.dry_run)
    return 1 if result["error"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
