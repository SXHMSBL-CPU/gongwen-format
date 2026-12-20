#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
word_format.py 自检脚本

生成一份「故意违规」的样例文档，跑一遍批量规范，再逐项断言 OOXML 结果：
大标题字体/字号/居中、标题与正文的字体字号、首行缩进 2 字符、段前段后 0 行、
行距固定值 30 磅、两端对齐、引号全角、编号规范化、表格字体与自动调整。

用法：python selftest.py
"""

from __future__ import annotations

import io
import shutil
import sys
import tempfile
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

import word_format as wf

FAILS = []
CHECKS = 0


def check(name: str, cond: bool, detail: str = "") -> None:
    global CHECKS
    CHECKS += 1
    if cond:
        print(f"  [PASS] {name}")
    else:
        print(f"  [FAIL] {name}  {detail}")
        FAILS.append(f"{name} {detail}")


def make_sample(path: Path) -> None:
    doc = Document()
    # 大标题：故意用宋体小字、左对齐
    t = doc.add_paragraph()
    r = t.add_run("关于进一步加强公司文档格式管理工作的通知")
    r.font.name = "宋体"
    r.font.size = Pt(10.5)
    t.alignment = WD_ALIGN_PARAGRAPH.LEFT

    doc.add_paragraph("为规范文档格式，现就有关事项通知如下。要落实\"三审三校\"制度。")

    p = doc.add_paragraph()
    r = p.add_run("一 、总体要求")
    r.font.bold = True
    r.font.color.rgb = None

    doc.add_paragraph("各单位应严格执行，不得使用'don't'这类写法，并落实“责任人”制度。")

    doc.add_paragraph("（一）明确责任分工")
    doc.add_paragraph("由办公室牵头，各部门配合。")

    doc.add_paragraph("2.加强业务培训")          # 三级编号错序，应为 1.
    doc.add_paragraph("每年至少组织一次培训。")

    doc.add_paragraph("二、保障措施")
    doc.add_paragraph("（二）强化考核")          # 二级编号错序，应为 （一）
    doc.add_paragraph("将格式规范纳入年度考核。")

    doc.add_paragraph("三、其他事项")
    doc.add_paragraph("本通知自发布之日起施行。")

    # 落款：署名 + 成文日期（故意用左缩进模拟人工排版）
    lo = doc.add_paragraph("综合管理部")
    lo.paragraph_format.left_indent = Pt(120)
    dt = doc.add_paragraph("2025年1月1日")
    dt.paragraph_format.left_indent = Pt(120)

    # 目录段落（应跳过）
    toc = doc.add_paragraph("一、总体要求 …… 1")
    toc._p.get_or_add_pPr().get_or_add_pStyle().set(qn("w:val"), "TOC1")

    # 表格
    tbl = doc.add_table(rows=3, cols=3)
    data = [["序号", "事项", "责任部门"],
            ["1", "格式自查", "办公室"],
            ["2", "整改落实", "各部门"]]
    for i, row in enumerate(data):
        for j, text in enumerate(row):
            cell = tbl.cell(i, j)
            cell.text = text
            cell.paragraphs[0].runs[0].font.name = "楷体_GB2312"
            cell.paragraphs[0].runs[0].font.size = Pt(14)

    doc.save(str(path))


def make_complex_sample(path: Path) -> None:
    """含图片、超链接、域、合并单元格的文档，用于验证复杂内容不被破坏。"""
    import base64
    from docx.opc.constants import RELATIONSHIP_TYPE as RT

    png = base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFAAH/q842iQAAAABJRU5ErkJggg==")
    img = path.parent / "_px.png"
    img.write_bytes(png)

    doc = Document()
    doc.add_paragraph("复杂内容测试通知")
    doc.add_paragraph("正文段落，含\"引号\"。")

    # 图片段
    pic_p = doc.add_paragraph()
    pic_p.add_run("见下图：")
    pic_p.add_run().add_picture(str(img))

    # 超链接段
    link_p = doc.add_paragraph()
    link_p.add_run("参见")
    r_id = doc.part.relate_to("https://example.com", RT.HYPERLINK, is_external=True)
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), r_id)
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "官方网站"
    r.append(t)
    link.append(r)
    link_p._p.append(link)
    link_p.add_run("的说明。")

    # 域段（PAGE 域）
    fld_p = doc.add_paragraph()
    fld_p.add_run("第")
    for tag, attrs, text in (("w:fldChar", {"w:fldCharType": "begin"}, None),
                             ("w:instrText", {"xml:space": "preserve"}, " PAGE "),
                             ("w:fldChar", {"w:fldCharType": "end"}, None)):
        el = OxmlElement(tag)
        for k, v in attrs.items():
            el.set(qn(k), v)
        if text:
            el.text = text
        rr = OxmlElement("w:r")
        rr.append(el)
        fld_p._p.append(rr)
    fld_p.add_run("页")

    # 合并单元格表格
    tbl = doc.add_table(rows=2, cols=3)
    tbl.cell(0, 0).merge(tbl.cell(0, 1))
    tbl.cell(0, 0).text = "合并表头"
    tbl.cell(0, 2).text = "备注"
    tbl.cell(1, 0).text = "甲"
    tbl.cell(1, 1).text = "乙"
    tbl.cell(1, 2).text = "丙"
    doc.save(str(path))


# ---------- 读取 XML 的小工具 ----------

def para_xml(p) -> str:
    return p._p.xml


def first_run_props(p):
    r = p.runs[0]
    rPr = r._element.find(qn("w:rPr"))
    rf = rPr.find(qn("w:rFonts"))
    sz = rPr.find(qn("w:sz"))
    return {
        "eastAsia": rf.get(qn("w:eastAsia")),
        "ascii": rf.get(qn("w:ascii")),
        "hint": rf.get(qn("w:hint")),
        "sz": int(sz.get(qn("w:val"))) / 2 if sz is not None else None,
    }


def spacing(p):
    sp = p._p.find(qn("w:pPr")).find(qn("w:spacing"))
    return {k: sp.get(qn("w:" + k)) for k in
            ("before", "after", "beforeLines", "afterLines", "line", "lineRule")}


def indent(p):
    ind = p._p.find(qn("w:pPr")).find(qn("w:ind"))
    if ind is None:
        return {}
    return {k: ind.get(qn("w:" + k)) for k in
            ("firstLineChars", "firstLine", "left", "leftChars",
             "right", "rightChars", "hanging")}


def jc(p):
    j = p._p.find(qn("w:pPr")).find(qn("w:jc"))
    return j.get(qn("w:val")) if j is not None else None


def main() -> int:
    # resolve() 必须加：CI runner 的 TEMP 是 8.3 短名（C:\Users\RUNNER~1\...），
    # 而 gui.config_candidates() 会用 resolve() 把短名展开成长名（runneradmin），
    # 不先归一化就会把同一个路径判成两个不同的路径。
    tmp = Path(tempfile.mkdtemp(prefix="wf_selftest_")).resolve()
    try:
        sample_dir = tmp / "文档"
        sample_dir.mkdir()
        make_sample(sample_dir / "样例通知.docx")
        print(f"样例目录：{sample_dir}")

        print("\n[1] 体检模式")
        info = wf.inspect_folder(sample_dir)
        check("体检能读到文档", len(info) == 1 and info[0]["status"] == "ok",
              str(info))
        check("体检识别出一级标题（含目录行）", info[0]["counts"][1] == 4, str(info[0]["counts"]))

        print("\n[2] 演练模式不写入")
        before = (sample_dir / "样例通知.docx").read_bytes()
        wf.format_folder(sample_dir, dry_run=True)
        check("演练未改动文件", (sample_dir / "样例通知.docx").read_bytes() == before)
        check("演练未产生备份", not (sample_dir / "_backup").exists())

        print("\n[3] 正式批量规范")
        result = wf.format_folder(sample_dir, opts=wf.Options.from_profile("company"))
        check("处理成功", result["ok"] == 1 and result["error"] == 0, str(result["error"]))
        check("生成备份", (sample_dir / "_backup" / "样例通知.docx").exists())
        check("备份与原件一致", (sample_dir / "_backup" / "样例通知.docx").read_bytes() == before)
        check("默认不生成 JSON 报告文件（避免给目标文件夹添乱）",
              not result.get("report_file")
              and not list(sample_dir.glob("_format_report_*.json")),
              str(result.get("report_file")))

        doc = Document(io.BytesIO((sample_dir / "样例通知.docx").read_bytes()))
        paras = doc.paragraphs
        texts = [p.text for p in paras]

        print("\n[4] 大标题")
        title = paras[0]
        tr = first_run_props(title)
        check("大标题字体=方正小标宋简体", tr["eastAsia"] == "方正小标宋简体", str(tr))
        check("大标题西文=Times New Roman", tr["ascii"] == "Times New Roman", str(tr))
        check("大标题字号=二号(44 半磅)", tr["sz"] == 22.0, str(tr))
        check("大标题居中", jc(title) == "center", str(jc(title)))
        check("大标题无首行缩进", indent(title).get("firstLine") == "0", str(indent(title)))
        check("大标题后空一行", texts[1].strip() == "", repr(texts[1]))
        sp = spacing(title)
        check("大标题段前段后 0", sp["before"] == "0" and sp["after"] == "0", str(sp))
        check("大标题行距固定值30磅", sp["line"] == "600" and sp["lineRule"] == "exact", str(sp))
        check("空行段落行距固定值30磅",
              spacing(paras[1])["line"] == "600", str(spacing(paras[1])))

        print("\n[5] 标题与正文")
        h1 = next(p for p in paras if p.text.strip().startswith("一、"))
        r1 = first_run_props(h1)
        check("一级标题字体=黑体", r1["eastAsia"] == "黑体", str(r1))
        check("一级标题字号=三号(32 半磅)", r1["sz"] == 16.0, str(r1))
        check("一级标题首行缩进2字符", indent(h1).get("firstLineChars") == "200", str(indent(h1)))
        check("一级标题首行缩进=640缇(32磅)", indent(h1).get("firstLine") == "640", str(indent(h1)))
        check("一级标题两端对齐", jc(h1) == "both", str(jc(h1)))
        check("一级标题行距固定值30磅", spacing(h1)["line"] == "600", str(spacing(h1)))
        check("一级标题已清除加粗", h1.runs[0].font.bold is False, str(h1.runs[0].font.bold))

        h2 = next(p for p in paras if p.text.strip().startswith("（一）"))
        r2 = first_run_props(h2)
        check("二级标题字体=仿宋_GB2312（公司规范：二级不得用楷体）",
              r2["eastAsia"] == "仿宋_GB2312", str(r2))
        check("二级标题字号=三号", r2["sz"] == 16.0, str(r2))
        check("二级标题首行缩进2字符", indent(h2).get("firstLineChars") == "200", str(indent(h2)))

        h3 = next(p for p in paras if p.text.strip().startswith("1."))
        r3 = first_run_props(h3)
        check("三级标题字体=楷体_GB2312", r3["eastAsia"] == "楷体_GB2312", str(r3))
        check("三级标题字号=三号", r3["sz"] == 16.0, str(r3))
        check("三级标题首行缩进2字符", indent(h3).get("firstLineChars") == "200", str(indent(h3)))
        check("三级标题编号后为半角空格", h3.text.startswith("1. "), repr(h3.text))

        body = next(p for p in paras if p.text.strip().startswith("为规范文档格式"))
        rb = first_run_props(body)
        check("正文字体=仿宋_GB2312", rb["eastAsia"] == "仿宋_GB2312", str(rb))
        check("正文字号=三号", rb["sz"] == 16.0, str(rb))
        check("正文首行缩进2字符", indent(body).get("firstLineChars") == "200", str(indent(body)))
        check("正文两端对齐", jc(body) == "both", str(jc(body)))
        sb = spacing(body)
        check("正文段前段后0行",
              sb["before"] == "0" and sb["after"] == "0"
              and sb["beforeLines"] == "0" and sb["afterLines"] == "0", str(sb))
        check("正文行距固定值30磅", sb["line"] == "600" and sb["lineRule"] == "exact", str(sb))

        print("\n[6] 编号规范化")
        check("乱序三级编号 2. 已重排为 1.", any(t.strip() == "1. 加强业务培训" for t in texts),
              str([t for t in texts if t.strip().startswith(("1.", "2."))]))
        check("乱序二级编号 （二）已重排为 （一）",
              sum(1 for t in texts if t.strip() == "（一）强化考核") == 1,
              str([t for t in texts if t.strip().startswith("（")]))
        check("一级编号分隔符规范为「一、」", "一、总体要求" in texts,
              str([t for t in texts if t.strip().startswith("一")]))

        print("\n[7] 标点全角化")
        q = next(p for p in paras if "三审三校" in p.text)
        check("双引号转为全角", "“三审三校”" in q.text, q.text)
        s = next(p for p in paras if "don" in p.text)
        check("英文撇号保留", "don’t" in s.text, s.text)
        check("单引号成对转全角", "‘" in s.text or "’" in s.text, s.text)

        print("\n[8] 目录跳过")
        toc_p = next(p for p in paras if "……" in p.text)
        check("目录段落未被改动",
              toc_p._p.find(qn("w:pPr")).find(qn("w:ind")) is None, para_xml(toc_p)[:200])

        print("\n[9] 表格")
        tbl = doc.tables[0]
        cr = first_run_props(tbl.cell(0, 0).paragraphs[0])
        check("表格字体=宋体", cr["eastAsia"] == "宋体", str(cr))
        check("表格字号=五号(21 半磅)", cr["sz"] == 10.5, str(cr))
        tsp = spacing(tbl.cell(0, 0).paragraphs[0])
        check("表格行距=最小值12磅", tsp["line"] == "240" and tsp["lineRule"] == "atLeast", str(tsp))
        check("表格内容居中", jc(tbl.cell(0, 0).paragraphs[0]) == "center",
              str(jc(tbl.cell(0, 0).paragraphs[0])))
        check("表格无首行缩进",
              indent(tbl.cell(0, 0).paragraphs[0]).get("firstLine") == "0",
              str(indent(tbl.cell(0, 0).paragraphs[0])))
        # 表头
        check("表头行加粗", tbl.cell(0, 0).paragraphs[0].runs[0].font.bold is True,
              str(tbl.cell(0, 0).paragraphs[0].runs[0].font.bold))
        check("表头字号仍为五号", cr["sz"] == 10.5, str(cr))
        check("数据行不加粗", tbl.cell(1, 0).paragraphs[0].runs[0].font.bold is False,
              str(tbl.cell(1, 0).paragraphs[0].runs[0].font.bold))
        trPr0 = tbl.rows[0]._tr.find(qn("w:trPr"))
        trPr1 = tbl.rows[1]._tr.find(qn("w:trPr"))
        check("表头设置跨页重复（w:tblHeader）",
              trPr0 is not None and trPr0.find(qn("w:tblHeader")) is not None,
              str(trPr0 is not None))
        check("数据行未设置重复标题行",
              trPr1 is None or trPr1.find(qn("w:tblHeader")) is None)
        tblPr = tbl._tbl.tblPr
        tblW = tblPr.find(qn("w:tblW"))
        layout = tblPr.find(qn("w:tblLayout"))
        check("表格按窗口调整(tblW=100%)",
              tblW.get(qn("w:type")) == "pct" and tblW.get(qn("w:w")) == "5000",
              str(tblW.attrib) if tblW is not None else "None")
        check("表格自动调整(tblLayout=autofit)",
              layout is not None and layout.get(qn("w:type")) == "autofit")
        grid = tbl._tbl.find(qn("w:tblGrid")).findall(qn("w:gridCol"))
        total = sum(int(c.get(qn("w:w"))) for c in grid)
        sect = doc.element.body.find(qn("w:sectPr"))
        pg = int(sect.find(qn("w:pgSz")).get(qn("w:w")))
        mar = sect.find(qn("w:pgMar"))
        expect = pg - int(mar.get(qn("w:left"))) - int(mar.get(qn("w:right")))
        check(f"列宽按可用宽度缩放(={expect}缇)", total == expect, str(total))
        tcW = tbl.cell(0, 0)._tc.tcPr.find(qn("w:tcW"))
        check("单元格宽度=auto", tcW.get(qn("w:type")) == "auto",
              str(tcW.attrib) if tcW is not None else "None")

        print("\n[9b] 落款（署名 / 成文日期）")
        sign = next(p for p in paras if p.text.strip() == "综合管理部")
        date = next(p for p in paras if p.text.strip() == "2025年1月1日")
        check("署名右对齐", jc(sign) == "right", str(jc(sign)))
        check("署名右缩进=640缇(2个三号字=32磅)", indent(sign).get("right") == "640",
              str(indent(sign)))
        check("未使用 Word 右缩进字符单位（换算基准为文档默认字号，不准确）",
              indent(sign).get("rightChars") is None, str(indent(sign)))
        check("署名左缩进已清除", indent(sign).get("left") == "0", str(indent(sign)))
        check("署名无首行缩进", indent(sign).get("firstLine") == "0", str(indent(sign)))
        check("署名仍为仿宋_GB2312三号",
              first_run_props(sign)["eastAsia"] == "仿宋_GB2312"
              and first_run_props(sign)["sz"] == 16.0, str(first_run_props(sign)))
        check("署名行距固定值30磅", spacing(sign)["line"] == "600", str(spacing(sign)))
        check("成文日期右对齐", jc(date) == "right", str(jc(date)))
        check("成文日期右缩进=640缇(2个三号字=32磅)", indent(date).get("right") == "640",
              str(indent(date)))
        check("成文日期不是标题",
              not date.text.strip().startswith(("一、", "（一）", "1.")), date.text)

        # 反例：正文以「特此通知」结尾且无署名时，不应把套语当成署名
        edge = sample_dir / "落款边界"
        edge.mkdir()
        ed = Document()
        ed.add_paragraph("关于某事项的通知")
        ed.add_paragraph("请遵照执行。")
        ed.add_paragraph("特此通知")
        ed.add_paragraph("2025年1月1日")
        ed.save(str(edge / "边界.docx"))
        wf.format_folder(edge, opts=wf.Options.from_profile("company"))
        edoc = Document(io.BytesIO((edge / "边界.docx").read_bytes()))
        e_txt = {p.text.strip(): p for p in edoc.paragraphs}
        check("「特此通知」未被当作署名",
              jc(e_txt["特此通知"]) != "right", str(jc(e_txt["特此通知"])))
        check("仅日期按落款处理", jc(e_txt["2025年1月1日"]) == "right",
              str(jc(e_txt["2025年1月1日"])))

        print("\n[9c] 页码")
        settings = doc.settings.element
        check("已启用奇偶页不同",
              settings.find(qn("w:evenAndOddHeaders")) is not None)
        sec = doc.sections[0]
        odd = [p for p in sec.footer.paragraphs if "PAGE" in p._p.xml]
        even = [p for p in sec.even_page_footer.paragraphs if "PAGE" in p._p.xml]
        check("奇数页页脚有 PAGE 域", len(odd) == 1, str(len(odd)))
        check("偶数页页脚有 PAGE 域", len(even) == 1, str(len(even)))
        check("单页码居右", jc(odd[0]) == "right" if odd else False,
              str(jc(odd[0])) if odd else "无")
        check("双页码居左", jc(even[0]) == "left" if even else False,
              str(jc(even[0])) if even else "无")
        pnr = odd[0].runs[0]
        rf = pnr._element.find(qn("w:rPr")).find(qn("w:rFonts"))
        szv = pnr._element.find(qn("w:rPr")).find(qn("w:sz"))
        check("页码字体=宋体", rf.get(qn("w:ascii")) == "宋体"
              and rf.get(qn("w:eastAsia")) == "宋体", str(rf.attrib))
        check("页码字号=四号(14磅)", int(szv.get(qn("w:val"))) == 28,
              str(szv.get(qn("w:val"))))
        check("页码含 PAGE 指令", "PAGE" in odd[0]._p.xml)

        # 多节文档：第 1 节页脚已有公司名称，第 2 节页脚"同前节"
        from docx.enum.section import WD_SECTION
        sec_dir = sample_dir / "多节"
        sec_dir.mkdir()
        sd = Document()
        sd.add_paragraph("第一节正文")
        sd.sections[0].footer.paragraphs[0].text = "某某公司"
        sd.add_section(WD_SECTION.NEW_PAGE)
        sd.add_paragraph("第二节正文")
        sd.save(str(sec_dir / "多节.docx"))
        wf.format_folder(sec_dir, opts=wf.Options.from_profile("company"))
        sdoc = Document(io.BytesIO((sec_dir / "多节.docx").read_bytes()))
        s1, s2 = sdoc.sections[0], sdoc.sections[1]
        f1_text = "".join(p.text for p in s1.footer.paragraphs)
        check("多节：第 1 节页脚原有内容未被删除", "某某公司" in f1_text, repr(f1_text))
        check("多节：第 1 节页脚已加页码",
              any("PAGE" in p._p.xml for p in s1.footer.paragraphs))
        check("多节：第 2 节页脚仍为「同前节」", s2.footer.is_linked_to_previous,
              str(s2.footer.is_linked_to_previous))
        check("多节：第 2 节继承到的页脚也含页码",
              any("PAGE" in p._p.xml for p in s2.footer.paragraphs))

        print("\n[10] 幂等性（再跑一次不应变化）")
        first_pass = (sample_dir / "样例通知.docx").read_bytes()
        wf.format_folder(sample_dir, opts=wf.Options.from_profile("company"))
        second_pass = (sample_dir / "样例通知.docx").read_bytes()
        doc2 = Document(io.BytesIO(second_pass))
        check("二次处理后大标题后仍只有一个空行",
              doc2.paragraphs[1].text.strip() == ""
              and doc2.paragraphs[2].text.strip() != "",
              repr([p.text for p in doc2.paragraphs[:3]]))
        check("二次处理后编号未再变动",
              sum(1 for p in doc2.paragraphs if p.text.strip() == "1. 加强业务培训") == 1)
        check("二次处理后页码域未重复",
              sum(1 for p in doc2.sections[0].footer.paragraphs if "PAGE" in p._p.xml) == 1,
              str(len(doc2.sections[0].footer.paragraphs)))
        check("二次处理后落款右缩进未叠加",
              indent(next(p for p in doc2.paragraphs
                          if p.text.strip() == "综合管理部")).get("right") == "640")

        print("\n[11] 复杂内容保护（图片/超链接/域/合并单元格）")
        cx_dir = tmp / "复杂"
        cx_dir.mkdir()
        make_complex_sample(cx_dir / "复杂内容.docx")
        r_cx = wf.format_folder(cx_dir, opts=wf.Options.from_profile("company"))
        check("复杂文档处理成功", r_cx["ok"] == 1 and r_cx["error"] == 0, str(r_cx["error"]))
        d2 = Document(io.BytesIO((cx_dir / "复杂内容.docx").read_bytes()))
        check("图片仍在", len(d2.inline_shapes) == 1, str(len(d2.inline_shapes)))
        xml_all = d2.element.body.xml
        check("超链接仍在", "w:hyperlink" in xml_all and "https://example.com" not in xml_all)
        check("超链接文本未被吞掉", "官方网站" in xml_all)
        check("超链接关系仍在",
              any("example.com" in (rel.target_ref or "")
                  for rel in d2.part.rels.values()))
        check("域仍在（PAGE）", "fldChar" in xml_all and "PAGE" in xml_all)
        check("图片段文字仍完整", any("见下图" in p.text for p in d2.paragraphs),
              str([p.text for p in d2.paragraphs]))
        check("超链接段文字顺序正确",
              any(p.text.strip().startswith("参见") and p.text.strip().endswith("的说明。")
                  for p in d2.paragraphs), str([p.text for p in d2.paragraphs]))
        check("域段文字仍完整", any(p.text.strip().startswith("第") and "页" in p.text
                                    for p in d2.paragraphs),
              str([p.text for p in d2.paragraphs]))
        check("无编号段落未被误加编号",
              all(not p.text.strip().startswith(("一、", "1."))
                  for p in d2.paragraphs if p.text.strip()),
              str([p.text for p in d2.paragraphs]))
        cx_tbl = d2.tables[0]
        check("合并单元格仍在", len(cx_tbl.rows[0].cells) == 3
              and cx_tbl.cell(0, 0)._tc is cx_tbl.cell(0, 1)._tc)
        check("表格文字完好", cx_tbl.cell(0, 0).text.strip() == "合并表头",
              repr(cx_tbl.cell(0, 0).text))
        cr2 = first_run_props(cx_tbl.cell(1, 0).paragraphs[0])
        check("合并单元格所在表仍套用宋体五号",
              cr2["eastAsia"] == "宋体" and cr2["sz"] == 10.5, str(cr2))

        print("\n[12] GB/T 9704—2012 标准档案")
        from docx.oxml.ns import qn as _qn

        def mm_twips(mm: float) -> int:
            return int(round(mm * 1440 / 25.4))

        gb_dir = tmp / "GB"
        gb_dir.mkdir()
        gd = Document()
        gd.add_paragraph("关于印发《文档格式管理规定》的通知")
        gd.add_paragraph("各部门：")
        gd.add_paragraph("为统一文档格式，现将有关事项通知如下。")
        gd.add_paragraph("一、总体要求")
        gd.add_paragraph("严格执行本规定。")
        gd.add_paragraph("（一）明确责任")
        gd.add_paragraph("由办公室牵头。")
        gd.add_paragraph("1.加强培训")
        gd.add_paragraph("每年至少一次。")
        gd.add_paragraph("（1）新员工培训")
        gd.add_paragraph("入职一周内完成。")
        gd.add_paragraph("综合管理部")
        gd.add_paragraph("二〇二五年三月一日")      # 中文数字，应自动转阿拉伯数字
        gd.save(str(gb_dir / "公文.docx"))

        r_gb = wf.format_folder(gb_dir, opts=wf.Options.from_profile("gb9704"))
        check("GB 档案处理成功", r_gb["ok"] == 1 and r_gb["error"] == 0, str(r_gb["error"]))
        gdoc = Document(io.BytesIO((gb_dir / "公文.docx").read_bytes()))
        gparas = gdoc.paragraphs

        sect = gdoc.element.body.find(_qn("w:sectPr"))
        pgsz = sect.find(_qn("w:pgSz"))
        pgmar = sect.find(_qn("w:pgMar"))
        check("GB：A4 纸张 210×297mm",
              int(pgsz.get(_qn("w:w"))) == mm_twips(210)
              and int(pgsz.get(_qn("w:h"))) == mm_twips(297),
              f"{pgsz.get(_qn('w:w'))}×{pgsz.get(_qn('w:h'))}")
        check("GB：页边距 上37/下35/左28/右26mm",
              int(pgmar.get(_qn("w:top"))) == mm_twips(37)
              and int(pgmar.get(_qn("w:bottom"))) == mm_twips(35)
              and int(pgmar.get(_qn("w:left"))) == mm_twips(28)
              and int(pgmar.get(_qn("w:right"))) == mm_twips(26),
              str({k: pgmar.get(_qn("w:" + k)) for k in ("top", "bottom", "left", "right")}))
        check("GB：页脚距边界 28mm",
              int(pgmar.get(_qn("w:footer"))) == mm_twips(28), pgmar.get(_qn("w:footer")))

        g_body = next(p for p in gparas if p.text.startswith("为统一文档格式"))
        check("GB：正文行距固定值 579缇（28.95磅＝225mm÷22行）",
              spacing(g_body).get("line") == "579"
              and spacing(g_body).get("lineRule") == "exact", str(spacing(g_body)))
        check("GB：正文字体 仿宋_GB2312 三号",
              first_run_props(g_body)["eastAsia"] == "仿宋_GB2312"
              and first_run_props(g_body)["sz"] == 16.0, str(first_run_props(g_body)))
        check("GB：正文首行缩进 2 字", indent(g_body).get("firstLine") == "640",
              str(indent(g_body)))

        g_recip = next(p for p in gparas if p.text.strip() == "各部门：")
        check("GB：主送机关居左顶格（无首行缩进）",
              indent(g_recip).get("firstLine") == "0", str(indent(g_recip)))
        check("GB：主送机关仍为仿宋_GB2312 三号",
              first_run_props(g_recip)["eastAsia"] == "仿宋_GB2312", str(first_run_props(g_recip)))

        for text, font, label in (("一、总体要求", "黑体", "第一层黑体"),
                                  ("（一）明确责任", "楷体_GB2312", "第二层楷体"),
                                  ("1. 加强培训", "仿宋_GB2312", "第三层仿宋"),
                                  ("（1）新员工培训", "仿宋_GB2312", "第四层仿宋")):
            gp = next((p for p in gparas if p.text.strip() == text), None)
            check(f"GB：{label}＝{font}",
                  gp is not None and first_run_props(gp)["eastAsia"] == font,
                  str(first_run_props(gp)) if gp is not None else "未找到")
        check("GB：四级编号「（1）」被识别并计数", r_gb["reports"][0]["headings"].get(4) == 1,
              str(r_gb["reports"][0]["headings"]))

        g_sign = next(p for p in gparas if p.text.strip() == "综合管理部")
        g_date = next((p for p in gparas if p.text.strip() == "2025年3月1日"), None)
        check("GB：中文数字成文日期自动转阿拉伯数字", g_date is not None,
              str([p.text.strip() for p in gparas][-3:]))
        check("GB：报告记录了日期转换",
              "二〇二五年三月一日" in (r_gb["reports"][0].get("date_converted") or ""),
              str(r_gb["reports"][0].get("date_converted")))
        # 默认「不加盖印章」：署名右空二字 → 基础 2 字；日期长于署名 → 日期右空2字、署名再加(6-5)+2
        check("GB：默认不加盖印章", wf.Options.from_profile("gb9704").signature_mode == "no_seal")
        check("GB：日期右空二字（640缇＝32磅）",
              indent(g_date).get("right") == "640", str(indent(g_date)))
        check("GB：署名右空五字（1600缇＝80磅，使日期首字比署名首字右移二字）",
              indent(g_sign).get("right") == "1600", str(indent(g_sign)))
        check("GB：署名与日期均右对齐",
              jc(g_sign) == "right" and jc(g_date) == "right",
              f"{jc(g_sign)}/{jc(g_date)}")

        # 切换到「加盖印章」：日期右空四字、署名以日期为准居中
        o_seal = wf.Options.from_profile("gb9704")
        o_seal.signature_mode = "seal"
        wf.format_folder(gb_dir, opts=o_seal)
        d_seal = Document(io.BytesIO((gb_dir / "公文.docx").read_bytes()))
        s_sign = next(p for p in d_seal.paragraphs if p.text.strip() == "综合管理部")
        s_date = next(p for p in d_seal.paragraphs if p.text.strip() == "2025年3月1日")
        check("GB：加盖印章模式－日期右空四字（1280缇＝64磅）",
              indent(s_date).get("right") == "1280", str(indent(s_date)))
        check("GB：加盖印章模式－署名以日期为准居中（1440缇＝4.5字）",
              indent(s_sign).get("right") == "1440", str(indent(s_sign)))

        # 复位成默认档案，供后面的每行 28 字检查使用
        wf.format_folder(gb_dir, opts=wf.Options.from_profile("gb9704"))

        g_odd = gdoc.sections[0].footer.paragraphs
        g_even = gdoc.sections[0].even_page_footer.paragraphs
        odd_xml = "".join(p._p.xml for p in g_odd)
        check("GB：页码含一字线", "—" in odd_xml and odd_xml.count("—") >= 2)
        odd_p = next(p for p in g_odd if "PAGE" in p._p.xml)
        even_p = next(p for p in g_even if "PAGE" in p._p.xml)
        check("GB：单页码居右空一字（右缩进280缇＝14磅）",
              jc(odd_p) == "right" and indent(odd_p).get("right") == "280",
              f"{jc(odd_p)}/{indent(odd_p)}")
        check("GB：双页码居左空一字（左缩进280缇＝14磅）",
              jc(even_p) == "left" and indent(even_p).get("left") == "280",
              f"{jc(even_p)}/{indent(even_p)}")

        # 严格每行 28 字
        o28 = wf.Options.from_profile("gb9704")
        o28.chars_per_line = 28
        r28 = wf.format_folder(gb_dir, opts=o28)
        d28 = Document(io.BytesIO((gb_dir / "公文.docx").read_bytes()))
        p28 = next(p for p in d28.paragraphs if p.text.startswith("为统一文档格式"))
        sp = p28.runs[0]._element.find(_qn("w:rPr")).find(_qn("w:spacing"))
        check("GB：勾选后字符间距压缩（-5/20磅）",
              sp is not None and int(sp.get(_qn("w:val"))) <= -5,
              sp.get(_qn("w:val")) if sp is not None else "无")

        # 公司档案不设页面、页码无一字线
        check("公司档案：不改动页面设置",
              wf.Options.from_profile("company").page_setup is None)
        check("公司档案：页码无一字线",
              wf.Options.from_profile("company").page_number_dash is False)
        check("两套档案确实不同：行距 30磅 vs 28.95磅",
              wf.Options.from_profile("company").line_pt == 30.0
              and wf.Options.from_profile("gb9704").line_pt == 28.95)
        check("两套档案确实不同：表格 宋体五号 vs 仿宋三号",
              wf.Options.from_profile("company").table_style["font"] == "宋体"
              and wf.Options.from_profile("gb9704").table_style["font"] == "仿宋_GB2312")
        check("两套档案二级标题字体各自正确（公司＝仿宋_GB2312，GB/T 9704＝楷体_GB2312）",
              wf.Options.from_profile("company").levels[2]["font"] == "仿宋_GB2312"
              and wf.Options.from_profile("gb9704").levels[2]["font"] == "楷体_GB2312",
              f"{wf.Options.from_profile('company').levels[2]['font']}"
              f"/{wf.Options.from_profile('gb9704').levels[2]['font']}")
        check("两套档案一级标题均为黑体三号",
              wf.Options.from_profile("gb9704").levels[1]["font"] == "黑体"
              and wf.Options.from_profile("gb9704").levels[1]["size"] == 16.0)

        print("\n[13] 落款靠右 / 假缩进清理 / 表格上下居中 / 不产生多余文件")
        sp_dir = tmp / "空格落款"
        sp_dir.mkdir()
        sd = Document()
        sd.add_paragraph("关于印发《文档格式管理规定》的通知")
        sd.add_paragraph("各部门：")
        sd.add_paragraph("　　为统一文档格式，现将有关事项通知如下。")   # 用全角空格假缩进
        sd.add_paragraph("特此通知")
        sd.add_paragraph("　　　　　　　综合管理部")                    # 空格顶出来的落款
        sd.add_paragraph("　　　　　　二〇二五年三月一日")
        st_tbl = sd.add_table(rows=2, cols=2)
        st_tbl.cell(0, 0).text = "项目"
        st_tbl.cell(0, 1).text = "要求"
        st_tbl.cell(1, 0).text = "格式"
        st_tbl.cell(1, 1).text = "统一"
        sd.save(str(sp_dir / "公文.docx"))

        r_sp = wf.format_folder(sp_dir, opts=wf.Options.from_profile("company"))
        check("处理成功", r_sp["ok"] == 1 and r_sp["error"] == 0, str(r_sp["error"]))
        check("默认不生成 JSON 报告文件",
              not list(sp_dir.glob("_format_report_*.json"))
              and not r_sp.get("report_file"), str(list(sp_dir.glob("*.json"))))
        sdoc = Document(io.BytesIO((sp_dir / "公文.docx").read_bytes()))
        s_sign = next(p for p in sdoc.paragraphs if "综合管理部" in p.text)
        s_date = next(p for p in sdoc.paragraphs if "2025年3月1日" in p.text)
        check("署名：段首空格已清除（否则右对齐也不靠右）",
              s_sign.text == "综合管理部", repr(s_sign.text))
        check("成文日期：段首空格已清除且已转阿拉伯数字",
              s_date.text == "2025年3月1日", repr(s_date.text))
        check("署名与日期均右对齐并带右缩进",
              jc(s_sign) == "right" and jc(s_date) == "right"
              and indent(s_sign).get("right") == "640"
              and indent(s_date).get("right") == "640",
              f"{jc(s_sign)}/{indent(s_sign)} | {jc(s_date)}/{indent(s_date)}")
        s_body = next(p for p in sdoc.paragraphs if "为统一文档格式" in p.text)
        check("正文：假缩进（全角空格）已清除",
              s_body.text == "为统一文档格式，现将有关事项通知如下。", repr(s_body.text))
        check("正文：改为真正的首行缩进 2 字",
              indent(s_body).get("firstLine") == "640", str(indent(s_body)))

        s_cell = sdoc.tables[0].cell(0, 0)
        va = s_cell._tc.tcPr.find(_qn("w:vAlign"))
        check("表格内容上下居中（w:vAlign=center）",
              va is not None and va.get(_qn("w:val")) == "center",
              va.get(_qn("w:val")) if va is not None else "无")
        csp = s_cell.paragraphs[0]._p.find(_qn("w:pPr")).find(_qn("w:spacing"))
        check("表格内容段前段后为 0 行",
              csp.get(_qn("w:before")) == "0" and csp.get(_qn("w:after")) == "0"
              and csp.get(_qn("w:beforeLines")) == "0"
              and csp.get(_qn("w:afterLines")) == "0",
              str(csp.attrib))
        check("表格内容行距=最小值",
              csp.get(_qn("w:lineRule")) == "atLeast", csp.get(_qn("w:lineRule")))

        r_rep = wf.format_folder(sp_dir, opts=wf.Options.from_profile("company"),
                                 write_report=True)
        check("显式要求时才会写 JSON 报告",
              bool(r_rep.get("report_file"))
              and list(sp_dir.glob("_format_report_*.json")),
              str(r_rep.get("report_file")))
        for f in sp_dir.glob("_format_report_*.json"):
            f.unlink()

        check("公司档案落款默认为固定右缩进 2 字",
              wf.Options.from_profile("company").signature_mode == "simple"
              and wf.Options.from_profile("company").signature_indent_chars == 2.0)

        print("\n[14] 表格：跨列合并的表题行 + 真表头识别（公司规范）")
        tb_dir = tmp / "表头"
        tb_dir.mkdir()
        td = Document()
        td.add_paragraph("关于表格规范的通知")
        td.add_paragraph("各部门：")
        td.add_paragraph("现就表格规范事项通知如下。")
        t14 = td.add_table(rows=3, cols=3)
        t14.cell(0, 0).merge(t14.cell(0, 2))          # 跨列合并的表题行
        t14.cell(0, 0).text = "表1 各部门检查项目"
        for j, v in enumerate(("序号", "检查项", "责任部门")):
            t14.cell(1, j).text = v
        for j, v in enumerate(("1", "字体字号", "各部门")):
            t14.cell(2, j).text = v
        td.save(str(tb_dir / "表头.docx"))

        r14 = wf.format_folder(tb_dir, opts=wf.Options.from_profile("company"))
        d14 = Document(io.BytesIO((tb_dir / "表头.docx").read_bytes()))
        t14 = d14.tables[0]
        check("表题行（跨列合并）未被误当作表头",
              t14.cell(0, 0).paragraphs[0].runs[0].font.bold is False,
              str(t14.cell(0, 0).paragraphs[0].runs[0].font.bold))
        check("真正的表头行已加粗",
              t14.cell(1, 0).paragraphs[0].runs[0].font.bold is True,
              str(t14.cell(1, 0).paragraphs[0].runs[0].font.bold))
        trPr1 = t14.rows[1]._tr.find(_qn("w:trPr"))
        check("跨页重复标题行设在真正的表头行上",
              trPr1 is not None and trPr1.find(_qn("w:tblHeader")) is not None)
        for ri, label in ((1, "表头"), (2, "数据")):
            props = first_run_props(t14.cell(ri, 1).paragraphs[0])
            check(f"{label}：宋体五号",
                  props["eastAsia"] == "宋体" and props["sz"] == 10.5, str(props))
        check("三行内容均上下居中",
              all(t14.cell(r, 1)._tc.tcPr.find(_qn("w:vAlign")) is not None
                  and t14.cell(r, 1)._tc.tcPr.find(_qn("w:vAlign")).get(_qn("w:val")) == "center"
                  for r in range(3)))

        print("\n[15] 段首式标题按正文字体（避免整段正文变楷体）")
        kd_dir = tmp / "楷体"
        kd_dir.mkdir()
        kd = Document()
        kd.add_paragraph("关于印发文档格式管理规定的通知")
        kd.add_paragraph("一、总体要求")
        kd.add_paragraph("各单位要高度重视。")
        kd.add_paragraph("（一）加强组织领导")                       # 独立短标题
        kd.add_paragraph("主要负责人要亲自抓。")
        kd.add_paragraph("（二）明确责任分工。办公室牵头，各部门配合，共同做好自查工作。")
        kd.add_paragraph("1.加强业务培训")                          # 独立短标题
        kd.add_paragraph("每年至少组织一次培训。")
        kd.add_paragraph("2.落实整改。各部门要在三月底前完成整改并报送总结，逾期通报。")
        kd.save(str(kd_dir / "公文.docx"))
        r_kd = wf.format_folder(kd_dir, opts=wf.Options.from_profile("company"))
        kdoc = Document(io.BytesIO((kd_dir / "公文.docx").read_bytes()))

        def font_of(text_start: str):
            p = next((x for x in kdoc.paragraphs if x.text.strip().startswith(text_start)),
                     None)
            return first_run_props(p)["eastAsia"] if p is not None else None

        check("公司：二级「（一）」独立短标题＝仿宋_GB2312",
              font_of("（一）加强组织领导") == "仿宋_GB2312", str(font_of("（一）加强组织领导")))
        check("公司：二级「（二）」段首式（含正文）＝仿宋_GB2312",
              font_of("（二）明确责任分工") == "仿宋_GB2312", str(font_of("（二）明确责任分工")))
        check("公司：正文＝仿宋_GB2312",
              font_of("主要负责人") == "仿宋_GB2312", str(font_of("主要负责人")))
        check("公司：三级「1.」独立短标题仍为楷体_GB2312",
              font_of("1. 加强业务培训") == "楷体_GB2312", str(font_of("1. 加强业务培训")))
        check("公司：三级「2.」段首式（含正文）改按仿宋_GB2312",
              font_of("2. 落实整改") == "仿宋_GB2312", str(font_of("2. 落实整改")))
        check("公司：不再出现整段正文被套楷体的情况",
              not any((p.runs and first_run_props(p)["eastAsia"] == "楷体_GB2312"
                       and len(p.text.strip()) > 25) for p in kdoc.paragraphs),
              str([p.text.strip()[:20] for p in kdoc.paragraphs
                   if p.runs and first_run_props(p)["eastAsia"] == "楷体_GB2312"]))
        check("公司：段首式标题编号仍被规范化",
              any(p.text.strip().startswith("2. 落实整改") for p in kdoc.paragraphs))
        check("报告记录了段首式标题段数",
              r_kd["reports"][0].get("heading_as_body", 0) >= 2,
              str(r_kd["reports"][0].get("heading_as_body")))

        print("\n[16] 主题字体属性必须清除（否则显式字体会被主题覆盖）")
        th_dir = tmp / "主题"
        th_dir.mkdir()
        td2 = Document()
        td2.add_paragraph("关于主题字体覆盖的通知")
        p_theme = td2.add_paragraph("本段故意带有主题字体属性。")
        # 人为注入主题字体引用（模拟用其他模板创建的文档）
        for run in p_theme.runs:
            rf = run._element.get_or_add_rPr().get_or_add_rFonts()
            rf.set(_qn("w:eastAsiaTheme"), "minorEastAsia")
            rf.set(_qn("w:asciiTheme"), "minorHAnsi")
            rf.set(_qn("w:hAnsiTheme"), "minorHAnsi")
        th = td2.add_table(rows=2, cols=2)
        th.cell(0, 0).text = "项目"
        th.cell(0, 1).text = "要求"
        th.cell(1, 0).text = "格式"
        th.cell(1, 1).text = "统一"
        for row in th.rows:
            for cell in row.cells:
                for run in cell.paragraphs[0].runs:
                    rf = run._element.get_or_add_rPr().get_or_add_rFonts()
                    rf.set(_qn("w:eastAsiaTheme"), "minorEastAsia")
        td2.save(str(th_dir / "主题.docx"))

        wf.format_folder(th_dir, opts=wf.Options.from_profile("company"))
        d16 = Document(io.BytesIO((th_dir / "主题.docx").read_bytes()))
        left_theme = []
        for p in d16.paragraphs:
            for run in p.runs:
                rf = run._element.find(_qn("w:rPr"))
                rf = rf.find(_qn("w:rFonts")) if rf is not None else None
                if rf is not None and any(rf.get(_qn(t)) for t in
                                          ("w:eastAsiaTheme", "w:asciiTheme", "w:hAnsiTheme")):
                    left_theme.append(p.text.strip()[:16])
        for t16 in d16.tables:
            for row in t16.rows:
                for cell in row.cells:
                    for run in cell.paragraphs[0].runs:
                        rf = run._element.find(_qn("w:rPr"))
                        rf = rf.find(_qn("w:rFonts")) if rf is not None else None
                        if rf is not None and rf.get(_qn("w:eastAsiaTheme")):
                            left_theme.append(cell.text.strip()[:16])
        check("正文与表格里都不再残留主题字体属性", not left_theme, str(left_theme))
        p16 = next(p for p in d16.paragraphs if "本段故意" in p.text)
        check("带主题属性的段落已改为仿宋_GB2312",
              first_run_props(p16)["eastAsia"] == "仿宋_GB2312", str(first_run_props(p16)))

        print("\n[17] 默认档案、手动换行符、配色记忆")
        check("默认档案为 GB/T 9704", wf.DEFAULT_PROFILE == "gb9704", wf.DEFAULT_PROFILE)
        check("档案顺序：GB/T 9704 在前",
              list(wf.PROFILES)[0] == "gb9704", str(list(wf.PROFILES)))
        check("Options() 默认档案字段也是 gb9704",
              wf.Options().profile == "gb9704", wf.Options().profile)
        check("不带 opts 调用时用 GB 档案（行距 28.95 磅）",
              wf.Options.from_profile(wf.DEFAULT_PROFILE).line_pt == 28.95)

        br_dir = tmp / "换行符"
        br_dir.mkdir()
        bd = Document()
        bd.add_paragraph("关于手动换行符的通知")
        bd.add_paragraph("各部门：")
        bd.add_paragraph("一、总体要求")
        bp = bd.add_paragraph()
        br = bp.add_run("（一）加强领导")
        br.add_break()                                   # 手动换行符（Shift+Enter）
        bp.add_run("各单位要高度重视，主要负责人亲自抓。")
        bp2 = bd.add_paragraph()
        br2 = bp2.add_run("1.第一行")
        br2.add_break()
        bp2.add_run("2.第二行")
        bd.save(str(br_dir / "公文.docx"))

        r_br = wf.format_folder(br_dir, opts=wf.Options.from_profile("company"))
        bdoc = Document(io.BytesIO((br_dir / "公文.docx").read_bytes()))
        left_br = sum(1 for p in bdoc.paragraphs for _ in p._p.iter(_qn("w:br")))
        check("手动换行符已全部转为段落标记", left_br == 0, f"剩余 {left_br} 个")
        texts_br = [p.text.strip() for p in bdoc.paragraphs if p.text.strip()]
        check("换行后的内容成为独立段落",
              "（一）加强领导" in texts_br and "各单位要高度重视，主要负责人亲自抓。" in texts_br
              and "1. 第一行" in texts_br and "2. 第二行" in texts_br, str(texts_br))
        check("报告记录了转换数量",
              r_br["reports"][0].get("breaks_converted", 0) == 2,
              str(r_br["reports"][0].get("breaks_converted")))
        br_body = next(p for p in bdoc.paragraphs
                       if p.text.strip().startswith("各单位要高度重视"))
        check("拆出的新段落同样套用了正文格式",
              first_run_props(br_body)["eastAsia"] == "仿宋_GB2312"
              and first_run_props(br_body)["sz"] == 16.0
              and spacing(br_body).get("line") == "600",
              str(first_run_props(br_body)))
        check("拆出的新段落有首行缩进 2 字",
              indent(br_body).get("firstLineChars") == "200", str(indent(br_body)))

        import gui as gui_mod
        real_exe = sys.executable
        try:
            sys.frozen = True                     # type: ignore[attr-defined]
            sys.executable = str(tmp / "一键Word公文格式规范.exe")
            cands = gui_mod.config_candidates()
            check("打包运行时配置文件写在 exe 所在目录（否则退出即丢）",
                  cands[0] == tmp / "界面配置.json", str(cands[0]))
            check("配色保存后能读回",
                  gui_mod.save_theme("C") and gui_mod.load_config()["theme"] == "C")
        finally:
            try:
                del sys.frozen                 # type: ignore[attr-defined]
            except AttributeError:
                pass
            sys.executable = real_exe
        for f in tmp.glob("界面配置.json"):
            f.unlink()

        print("\n" + "=" * 60)
        print(f"共 {CHECKS} 项检查，通过 {CHECKS - len(FAILS)} 项，失败 {len(FAILS)} 项")
        for f in FAILS:
            print(f"  × {f}")
        return 1 if FAILS else 0
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    raise SystemExit(main())
