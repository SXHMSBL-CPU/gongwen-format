#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
GB/T 9704—2012《党政机关公文格式》专项校验

造一份符合公文要素结构的样例，用 gb9704 标准档案处理，
再让本机 Word 真正打开，逐项核对国标要求的版面与要素格式：

  5.2.1 页边与版心：上37、下35、左28、右26mm，版心156mm×225mm
  5.2.3 每面排22行
  7.3.1 标题2号小标宋居中
  7.3.3 正文3号仿宋，缩进2字；一/二/三/四层分别黑体/楷体/仿宋/仿宋
  7.3.5 成文日期右空四字、署名以日期为准居中
  7.5   页码4号半角宋体加一字线，单页码居右空一字、双页码居左空一字

用法：python verify_gb_in_word.py
"""

from __future__ import annotations

import shutil
import sys
import tempfile
from pathlib import Path

from docx import Document

import word_format as wf

WD_ALIGN_PARAGRAPH_LEFT = 0
WD_ALIGN_PARAGRAPH_CENTER = 1
WD_ALIGN_PARAGRAPH_RIGHT = 2
WD_LINE_SPACE_EXACTLY = 4
WD_HEADER_FOOTER_PRIMARY = 1
WD_HEADER_FOOTER_EVEN = 3
WD_FIELD_PAGE = 33
WD_ACTIVE_END_PAGE_NUMBER = 3

MM2PT = 72.0 / 25.4
FAILS: list[str] = []
CHECKS = 0


def check(name: str, cond: bool, detail: str = "") -> None:
    global CHECKS
    CHECKS += 1
    print(f"  [{'PASS' if cond else 'FAIL'}] {name}" + ("" if cond else f"  {detail}"))
    if not cond:
        FAILS.append(f"{name} {detail}")


def near(a, b, tol=1.0) -> bool:
    try:
        return abs(float(a) - float(b)) <= tol
    except Exception:
        return False


def make_sample(path: Path) -> None:
    doc = Document()
    doc.add_paragraph("关于印发《文档格式管理规定》的通知")
    doc.add_paragraph("各部门、各直属单位：")
    doc.add_paragraph("为统一公司文档格式，现将有关事项通知如下。")
    doc.add_paragraph("一、总体要求")
    doc.add_paragraph("严格执行本规定。")
    doc.add_paragraph("（一）明确责任分工")
    doc.add_paragraph("由办公室牵头，各部门配合。")
    doc.add_paragraph("1.加强业务培训")
    doc.add_paragraph("每年至少组织一次培训。")
    doc.add_paragraph("（1）新员工入职培训")
    doc.add_paragraph("入职一周内完成。")
    doc.add_paragraph("二、工作要求")
    doc.add_paragraph("各部门抓好落实。")
    # 恰好 28 个字一行（用于校验每行 28 字）
    line28 = "格式规范检查字数校验一二三四五六七八九十甲乙丙丁戊己庚辛"
    assert len(line28) == 28, len(line28)
    doc.add_paragraph(line28)
    doc.add_paragraph(("字" * 92))       # 长段落，用于数第二行能放多少字
    doc.add_paragraph("特此通知")
    doc.add_paragraph("综合管理部")
    doc.add_paragraph("二〇二五年三月一日")        # 中文数字，应自动转成 2025年3月1日

    tbl = doc.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "项目"
    tbl.cell(0, 1).text = "要求"
    tbl.cell(1, 0).text = "格式"
    tbl.cell(1, 1).text = "统一"
    doc.save(str(path))


def make_long_sample(path: Path) -> None:
    """每段一行的长文档，用于校验「每面排 22 行」。"""
    doc = Document()
    doc.add_paragraph("关于开展文档格式自查工作的通知")
    for i in range(1, 41):
        doc.add_paragraph(f"第{i}条　格式规范自查内容。")
    doc.save(str(path))


def main() -> int:
    try:
        import win32com.client as win32  # type: ignore
    except Exception as exc:
        print(f"未安装 pywin32，无法用 Word 校验：{exc}")
        return 0

    tmp = Path(tempfile.mkdtemp(prefix="wf_gb_"))
    word = None
    try:
        d = tmp / "文档"
        d.mkdir()
        make_sample(d / "公文.docx")
        make_long_sample(d / "长文.docx")

        print("[1] 用 gb9704 标准档案批量规范")
        res = wf.format_folder(d, opts=wf.Options.from_profile("gb9704"))
        check("处理成功", res["ok"] == 2 and res["error"] == 0, str(res["error"]))

        print("\n[2] 用 Word 打开并核对国标要求")
        word = win32.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0

        doc = word.Documents.Open(str(d / "公文.docx"), ReadOnly=True,
                                  AddToRecentFiles=False)
        try:
            ps = doc.Sections(1).PageSetup
            check("纸张 A4 宽 210mm", near(ps.PageWidth, 210 * MM2PT, 2), str(ps.PageWidth))
            check("纸张 A4 高 297mm", near(ps.PageHeight, 297 * MM2PT, 2), str(ps.PageHeight))
            check("上白边 37mm", near(ps.TopMargin, 37 * MM2PT, 2), str(ps.TopMargin))
            check("下白边 35mm", near(ps.BottomMargin, 35 * MM2PT, 2), str(ps.BottomMargin))
            check("左白边 28mm", near(ps.LeftMargin, 28 * MM2PT, 2), str(ps.LeftMargin))
            check("右白边 26mm", near(ps.RightMargin, 26 * MM2PT, 2), str(ps.RightMargin))
            body_w = ps.PageWidth - ps.LeftMargin - ps.RightMargin
            body_h = ps.PageHeight - ps.TopMargin - ps.BottomMargin
            check("版心宽 156mm", near(body_w, 156 * MM2PT, 2), f"{body_w / MM2PT:.1f}mm")
            check("版心高 225mm", near(body_h, 225 * MM2PT, 2), f"{body_h / MM2PT:.1f}mm")
            check("页脚距边界 28mm（一字线上距版心下边缘7mm）",
                  near(ps.FooterDistance, 28 * MM2PT, 2), str(ps.FooterDistance))

            def para_by_text(t):
                for i in range(1, doc.Paragraphs.Count + 1):
                    p = doc.Paragraphs(i)
                    if t in p.Range.Text:
                        return p
                return None

            title = para_by_text("关于印发")
            check("标题：中文字体 方正小标宋简体",
                  title.Range.Font.NameFarEast == "方正小标宋简体",
                  str(title.Range.Font.NameFarEast))
            check("标题：字号 22 磅（二号）", near(title.Range.Font.Size, 22),
                  str(title.Range.Font.Size))
            check("标题：居中", title.Alignment == WD_ALIGN_PARAGRAPH_CENTER,
                  str(title.Alignment))

            body = para_by_text("为统一公司文档格式")
            check("正文：中文字体 仿宋_GB2312",
                  body.Range.Font.NameFarEast == "仿宋_GB2312",
                  str(body.Range.Font.NameFarEast))
            check("正文：字号 16 磅（三号）", near(body.Range.Font.Size, 16),
                  str(body.Range.Font.Size))
            check("正文：首行缩进 2 字（32 磅）", near(body.FirstLineIndent, 32),
                  str(body.FirstLineIndent))
            check("正文：行距 固定值", body.LineSpacingRule == WD_LINE_SPACE_EXACTLY,
                  str(body.LineSpacingRule))
            check("正文：行距 28.95 磅（225mm÷22行）", near(body.LineSpacing, 28.95),
                  str(body.LineSpacing))
            check("正文：两端对齐", body.Alignment == WD_ALIGN_PARAGRAPH_JUSTIFY,
                  str(body.Alignment))

            recip = para_by_text("各部门")
            check("主送机关：居左顶格（无首行缩进）",
                  near(recip.FirstLineIndent, 0), str(recip.FirstLineIndent))
            check("主送机关：仿宋_GB2312 三号",
                  recip.Range.Font.NameFarEast == "仿宋_GB2312"
                  and near(recip.Range.Font.Size, 16),
                  f"{recip.Range.Font.NameFarEast}/{recip.Range.Font.Size}")

            for text, font, label in (("一、总体要求", "黑体", "第一层（一、）黑体"),
                                      ("（一）明确责任分工", "楷体_GB2312", "第二层（（一））楷体"),
                                      ("1. 加强业务培训", "仿宋_GB2312", "第三层（1.）仿宋"),
                                      ("（1）新员工入职培训", "仿宋_GB2312", "第四层（（1））仿宋")):
                p = para_by_text(text)
                check(f"{label}",
                      p is not None and p.Range.Font.NameFarEast == font,
                      f"{font} vs " + (str(p.Range.Font.NameFarEast) if p else "未找到"))
                if p is not None:
                    check(f"    {label} 缩进 2 字", near(p.FirstLineIndent, 32),
                          str(p.FirstLineIndent))

            check("第三层编号已规范为「1. 」", para_by_text("1. 加强业务培训") is not None)

            sign = para_by_text("综合管理部")
            date = para_by_text("2025年3月1日")
            check("中文数字成文日期已转为阿拉伯数字（7.3.5.4）", date is not None,
                  "未找到 2025年3月1日")
            check("成文日期：右对齐", date.Alignment == WD_ALIGN_PARAGRAPH_RIGHT,
                  str(date.Alignment))
            # 默认「不加盖印章」：署名右空二字、日期首字比署名首字右移二字
            # 署名 5 字、日期 6 字（2025年3月1日：4×0.5+1+0.5+1+0.5+1）
            w_d, w_s = 6.0, 5.0
            check("不加盖印章：日期右空二字（32 磅）", near(date.RightIndent, 32),
                  str(date.RightIndent))
            check("不加盖印章：署名右空五字（80 磅，日期首字恰右移二字）",
                  near(sign.RightIndent, 80), str(sign.RightIndent))
            check("署名：右对齐", sign.Alignment == WD_ALIGN_PARAGRAPH_RIGHT,
                  str(sign.Alignment))

            sec = doc.Sections(1)
            check("已启用奇偶页不同",
                  bool(sec.PageSetup.OddAndEvenPagesHeaderFooter) is True)
            odd = sec.Footers(WD_HEADER_FOOTER_PRIMARY)
            even = sec.Footers(WD_HEADER_FOOTER_EVEN)
            check("页码为 PAGE 域",
                  odd.Range.Fields.Count >= 1
                  and odd.Range.Fields(1).Type == WD_FIELD_PAGE)
            check("页码：4 号（14 磅）", near(odd.Range.Font.Size, 14),
                  str(odd.Range.Font.Size))
            check("页码：宋体（半角阿拉伯数字）", odd.Range.Font.NameAscii == "宋体",
                  str(odd.Range.Font.NameAscii))
            check("单页码居右空一字（右缩进 14 磅）",
                  odd.Range.ParagraphFormat.Alignment == WD_ALIGN_PARAGRAPH_RIGHT
                  and near(odd.Range.ParagraphFormat.RightIndent, 14),
                  f"{odd.Range.ParagraphFormat.Alignment}/{odd.Range.ParagraphFormat.RightIndent}")
            check("双页码居左空一字（左缩进 14 磅）",
                  even.Range.ParagraphFormat.Alignment == WD_ALIGN_PARAGRAPH_LEFT
                  and near(even.Range.ParagraphFormat.LeftIndent, 14),
                  f"{even.Range.ParagraphFormat.Alignment}/{even.Range.ParagraphFormat.LeftIndent}")
            check("页码两侧有一字线",
                  "—" in odd.Range.Text and odd.Range.Text.count("—") >= 2,
                  repr(odd.Range.Text))
        finally:
            doc.Close(False)

        print("\n[3] 每面排 22 行")
        ldoc = word.Documents.Open(str(d / "长文.docx"), ReadOnly=True,
                                   AddToRecentFiles=False)
        try:
            first_page = 0
            for i in range(1, ldoc.Paragraphs.Count + 1):
                p = ldoc.Paragraphs(i)
                if p.Range.Information(WD_ACTIVE_END_PAGE_NUMBER) == 1:
                    first_page += 1
            check("首页排满 22 行（标题1行+空行1行+正文20行）", first_page == 22,
                  f"实际 {first_page} 行")
        finally:
            ldoc.Close(False)

        print("\n[4] 严格每行 28 字（勾选字符间距压缩前后对比）")

        def line2_chars(chars_per_line: int) -> int:
            """返回长段落中「第二行」容纳的字数（按页内行号分组，跨页也成立）。"""
            o = wf.Options.from_profile("gb9704")
            o.chars_per_line = chars_per_line
            wf.format_folder(d, opts=o, match="公文.docx")
            wd = word.Documents.Open(str(d / "公文.docx"), ReadOnly=True,
                                     AddToRecentFiles=False)
            try:
                for i in range(1, wd.Paragraphs.Count + 1):
                    p = wd.Paragraphs(i)
                    if "字字字字字" not in p.Range.Text:
                        continue
                    n = min(p.Range.Characters.Count - 1, 80)
                    groups: list[list] = []
                    seen = []
                    for k in range(1, n + 1):
                        ch = p.Range.Characters(k)
                        key = (ch.Information(WD_ACTIVE_END_PAGE_NUMBER),
                               ch.Information(WD_FIRST_CHAR_LINE))
                        if key not in seen:
                            seen.append(key)
                            groups.append([])
                        groups[seen.index(key)].append(ch)
                    return len(groups[1]) if len(groups) > 1 else 0
                return -1
            finally:
                wd.Close(False)

        n_no = line2_chars(0)
        n_yes = line2_chars(28)
        check(f"不压缩时第二行 {n_no} 字", 25 <= n_no <= 27, str(n_no))
        check(f"压缩后第二行 {n_yes} 字，达到国标每行 28 字", n_yes >= 28, str(n_yes))
        check("压缩确有成效（多排 1 字以上）", n_yes > n_no, f"{n_no} → {n_yes}")

        print("\n" + "=" * 60)
        print(f"共 {CHECKS} 项检查，通过 {CHECKS - len(FAILS)} 项，失败 {len(FAILS)} 项")
        for f in FAILS:
            print(f"  × {f}")
        return 1 if FAILS else 0
    finally:
        try:
            if word is not None:
                word.Quit()
        except Exception:
            pass
        shutil.rmtree(tmp, ignore_errors=True)


WD_ALIGN_PARAGRAPH_JUSTIFY = 3
WD_FIRST_CHAR_LINE = 10        # wdFirstCharacterLineNumber

if __name__ == "__main__":
    raise SystemExit(main())
