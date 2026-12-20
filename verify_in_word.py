#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
用本机 Word 独立校验 word_format.py 的处理结果

部分校验（selftest.py）只看 OOXML；本脚本让 Word 真正打开处理后的文档，
读取 Word 自己解析出来的字体、字号、行距、缩进、对齐、表格宽度类型，
以此确认 Word 的显示效果与规范一致。

用法：python verify_in_word.py
"""

from __future__ import annotations

import shutil
import sys
import tempfile
from pathlib import Path

from docx import Document
from docx.shared import Cm, Pt

import word_format as wf

# Word 常量
WD_ALIGN_PARAGRAPH_LEFT = 0
WD_ALIGN_PARAGRAPH_CENTER = 1
WD_ALIGN_PARAGRAPH_RIGHT = 2
WD_ALIGN_PARAGRAPH_JUSTIFY = 3
WD_LINE_SPACE_AT_LEAST = 3
WD_LINE_SPACE_EXACTLY = 4
WD_PREFERRED_WIDTH_PERCENT = 2
WD_HEADER_FOOTER_PRIMARY = 1          # 默认页脚（奇数页）
WD_HEADER_FOOTER_EVEN = 3             # 偶数页页脚
WD_FIELD_PAGE = 33                    # PAGE 域

FAILS: list[str] = []
CHECKS = 0


def check(name: str, cond: bool, detail: str = "") -> None:
    global CHECKS
    CHECKS += 1
    print(f"  [{'PASS' if cond else 'FAIL'}] {name}" + ("" if cond else f"  {detail}"))
    if not cond:
        FAILS.append(f"{name} {detail}")


def near(a, b, tol=0.35) -> bool:
    try:
        return abs(float(a) - float(b)) <= tol
    except Exception:
        return False


def find_para(doc, text: str):
    """在文档中查找包含指定文字的段落（Word 段落序号从 1 开始）。"""
    for i in range(1, doc.Paragraphs.Count + 1):
        p = doc.Paragraphs(i)
        if text in p.Range.Text:
            return p
    return None


def make_sample(path: Path) -> None:
    """A4 + 公文页边距的样例，含大标题、三级标题、正文、落款、3x3 表格。"""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.top_margin, sec.bottom_margin = Cm(3.7), Cm(3.5)
    sec.left_margin, sec.right_margin = Cm(2.8), Cm(2.6)

    doc.add_paragraph("关于印发《文档格式管理规定》的通知")
    doc.add_paragraph("各部门、各直属单位：")
    doc.add_paragraph("为统一公司文档格式，现将有关事项通知如下。要坚持\"谁起草谁负责\"原则。")
    doc.add_paragraph("一、总体要求")
    doc.add_paragraph("严格执行本规定。")
    doc.add_paragraph("1.高度重视格式规范工作")
    doc.add_paragraph("纳入日常管理。")
    doc.add_paragraph("二、工作要求")
    doc.add_paragraph("各部门抓好落实。")

    lo = doc.add_paragraph("综合管理部")
    lo.paragraph_format.left_indent = Cm(8)
    doc.add_paragraph("2025年1月1日").paragraph_format.left_indent = Cm(8)

    tbl = doc.add_table(rows=3, cols=3)
    for i, row in enumerate([["序号", "事项", "责任部门"],
                             ["1", "格式自查", "各部门"],
                             ["2", "整改落实", "综合管理部"]]):
        for j, text in enumerate(row):
            tbl.cell(i, j).text = text
    doc.save(str(path))


def main() -> int:
    try:
        import win32com.client as win32  # type: ignore
    except Exception as exc:
        print(f"未安装 pywin32，无法用 Word 校验：{exc}")
        return 0

    tmp = Path(tempfile.mkdtemp(prefix="wf_word_"))
    try:
        d = tmp / "文档"
        d.mkdir()
        make_sample(d / "样例.docx")
        print(f"样例：{d / '样例.docx'}")
        print("\n[1] 批量规范")
        res = wf.format_folder(d, opts=wf.Options.from_profile("company"))
        check("处理成功", res["ok"] == 1 and res["error"] == 0, str(res["error"]))

        out = d / "样例.docx"
        print("\n[2] 用 Word 打开并读取渲染属性")
        word = None
        try:
            word = win32.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(str(out), ReadOnly=True, AddToRecentFiles=False)
            try:
                check("Word 未报告文档损坏（RevisionCount 可读）",
                      isinstance(doc.Revisions.Count, int))

                p1 = doc.Paragraphs(1)
                check("大标题：中文字体 = 方正小标宋简体",
                      p1.Range.Font.NameFarEast == "方正小标宋简体",
                      str(p1.Range.Font.NameFarEast))
                check("大标题：西文/数字字体 = Times New Roman",
                      p1.Range.Font.NameAscii == "Times New Roman",
                      str(p1.Range.Font.NameAscii))
                check("大标题：字号 = 22 磅", near(p1.Range.Font.Size, 22),
                      str(p1.Range.Font.Size))
                check("大标题：居中",
                      p1.Alignment == WD_ALIGN_PARAGRAPH_CENTER, str(p1.Alignment))
                check("大标题后第 2 段为空行",
                      doc.Paragraphs(2).Range.Text.strip("\r\n \u3000") == "",
                      repr(doc.Paragraphs(2).Range.Text))

                body = doc.Paragraphs(4)
                check("正文：中文字体 = 仿宋_GB2312",
                      body.Range.Font.NameFarEast == "仿宋_GB2312",
                      str(body.Range.Font.NameFarEast))
                check("正文：字号 = 16 磅（三号）", near(body.Range.Font.Size, 16),
                      str(body.Range.Font.Size))
                check("正文：行距 = 固定值", body.LineSpacingRule == WD_LINE_SPACE_EXACTLY,
                      str(body.LineSpacingRule))
                check("正文：行距值 = 30 磅", near(body.LineSpacing, 30),
                      str(body.LineSpacing))
                check("正文：段前 = 0", near(body.SpaceBefore, 0), str(body.SpaceBefore))
                check("正文：段后 = 0", near(body.SpaceAfter, 0), str(body.SpaceAfter))
                check("正文：首行缩进 = 2 字符（32 磅）",
                      near(body.FirstLineIndent, 32), str(body.FirstLineIndent))
                check("正文：两端对齐",
                      body.Alignment == WD_ALIGN_PARAGRAPH_JUSTIFY, str(body.Alignment))

                # 一级标题（第 5 段）
                h1 = doc.Paragraphs(5)
                check("一级标题：中文字体 = 黑体",
                      h1.Range.Font.NameFarEast == "黑体", str(h1.Range.Font.NameFarEast))
                check("一级标题：首行缩进 32 磅", near(h1.FirstLineIndent, 32),
                      str(h1.FirstLineIndent))

                # 三级标题（第 7 段）
                h3 = doc.Paragraphs(7)
                check("三级标题：中文字体 = 楷体_GB2312",
                      h3.Range.Font.NameFarEast == "楷体_GB2312",
                      str(h3.Range.Font.NameFarEast))
                check("三级标题：编号规范为「1.」",
                      h3.Range.Text.strip().startswith("1."), repr(h3.Range.Text))

                # 表格
                t = doc.Tables(1)
                check("表格：首选宽度类型 = 百分比",
                      t.PreferredWidthType == WD_PREFERRED_WIDTH_PERCENT,
                      str(t.PreferredWidthType))
                check("表格：宽度 = 100%", near(t.PreferredWidth, 100, 0.6),
                      str(t.PreferredWidth))
                c = t.Cell(1, 1).Range
                check("表格：中文字体 = 宋体", c.Font.NameFarEast == "宋体",
                      str(c.Font.NameFarEast))
                check("表格：字号 = 10.5 磅（五号）", near(c.Font.Size, 10.5),
                      str(c.Font.Size))
                check("表格：行距 = 最小值", c.Paragraphs(1).LineSpacingRule == WD_LINE_SPACE_AT_LEAST,
                      str(c.Paragraphs(1).LineSpacingRule))
                check("表格：行距值 = 12 磅", near(c.Paragraphs(1).LineSpacing, 12),
                      str(c.Paragraphs(1).LineSpacing))
                check("表格：内容居中",
                      c.Paragraphs(1).Alignment == WD_ALIGN_PARAGRAPH_CENTER,
                      str(c.Paragraphs(1).Alignment))
                check("表格：单元格文字上下居中（VerticalAlignment=Center）",
                      t.Cell(2, 2).VerticalAlignment == 1,
                      str(t.Cell(2, 2).VerticalAlignment))
                check("表格：段前 = 0",
                      near(c.Paragraphs(1).SpaceBefore, 0),
                      str(c.Paragraphs(1).SpaceBefore))
                check("表格：段后 = 0",
                      near(c.Paragraphs(1).SpaceAfter, 0),
                      str(c.Paragraphs(1).SpaceAfter))
                check("表格：首行无缩进",
                      near(c.Paragraphs(1).FirstLineIndent, 0),
                      str(c.Paragraphs(1).FirstLineIndent))

                # 全角引号
                q = next((doc.Paragraphs(i) for i in range(1, doc.Paragraphs.Count + 1)
                          if "谁起草谁负责" in doc.Paragraphs(i).Range.Text), None)
                check("引号已转为中文全角", q is not None and "\u201c谁起草谁负责\u201d" in q.Range.Text,
                      q.Range.Text if q is not None else "未找到")

                # 落款
                sign = find_para(doc, "综合管理部")
                date = find_para(doc, "2025年1月1日")
                check("落款署名右对齐",
                      sign.Alignment == WD_ALIGN_PARAGRAPH_RIGHT, str(sign.Alignment))
                check("落款署名右缩进 32 磅（2 字）", near(sign.RightIndent, 32),
                      str(sign.RightIndent))
                check("落款署名左缩进已清除", near(sign.LeftIndent, 0), str(sign.LeftIndent))
                check("落款署名仍为仿宋_GB2312 三号",
                      sign.Range.Font.NameFarEast == "仿宋_GB2312"
                      and near(sign.Range.Font.Size, 16),
                      f"{sign.Range.Font.NameFarEast}/{sign.Range.Font.Size}")
                check("成文日期右对齐",
                      date.Alignment == WD_ALIGN_PARAGRAPH_RIGHT, str(date.Alignment))
                check("成文日期右缩进 32 磅（2 字）", near(date.RightIndent, 32),
                      str(date.RightIndent))

                # 表头
                check("表头行加粗", bool(t.Rows(1).Range.Font.Bold) is True,
                      str(t.Rows(1).Range.Font.Bold))
                check("表头跨页重复（重复标题行）", bool(t.Rows(1).HeadingFormat) is True,
                      str(t.Rows(1).HeadingFormat))
                check("数据行不加粗", bool(t.Rows(2).Range.Font.Bold) is False,
                      str(t.Rows(2).Range.Font.Bold))

                # 页码
                sec = doc.Sections(1)
                check("已启用奇偶页不同",
                      bool(sec.PageSetup.OddAndEvenPagesHeaderFooter) is True,
                      str(sec.PageSetup.OddAndEvenPagesHeaderFooter))
                odd = sec.Footers(WD_HEADER_FOOTER_PRIMARY)
                even = sec.Footers(WD_HEADER_FOOTER_EVEN)
                check("奇数页页脚有 PAGE 域",
                      odd.Range.Fields.Count >= 1 and odd.Range.Fields(1).Type == WD_FIELD_PAGE,
                      f"fields={odd.Range.Fields.Count}")
                check("偶数页页脚有 PAGE 域",
                      even.Range.Fields.Count >= 1 and even.Range.Fields(1).Type == WD_FIELD_PAGE,
                      f"fields={even.Range.Fields.Count}")
                check("单页码居右",
                      odd.Range.ParagraphFormat.Alignment == WD_ALIGN_PARAGRAPH_RIGHT,
                      str(odd.Range.ParagraphFormat.Alignment))
                check("双页码居左",
                      even.Range.ParagraphFormat.Alignment == WD_ALIGN_PARAGRAPH_LEFT,
                      str(even.Range.ParagraphFormat.Alignment))
                check("页码字体 = 宋体", odd.Range.Font.NameAscii == "宋体",
                      str(odd.Range.Font.NameAscii))
                check("页码字号 = 14 磅（四号）", near(odd.Range.Font.Size, 14),
                      str(odd.Range.Font.Size))
                check("页码无首行缩进", near(odd.Range.ParagraphFormat.FirstLineIndent, 0),
                      str(odd.Range.ParagraphFormat.FirstLineIndent))
                result = odd.Range.Fields(1).Result.Text.strip()
                check("页码域结果为数字", result.isdigit(), repr(result))
            finally:
                doc.Close(False)
        finally:
            try:
                if word is not None:
                    word.Quit()
            except Exception:
                pass

        print("\n" + "=" * 60)
        print(f"共 {CHECKS} 项检查，通过 {CHECKS - len(FAILS)} 项，失败 {len(FAILS)} 项")
        for f in FAILS:
            print(f"  × {f}")
        return 1 if FAILS else 0
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    raise SystemExit(main())
