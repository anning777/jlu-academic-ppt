"""Single-source companion Word (.docx) speaker script & Q&A preparation generator."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

from .ooxml import latex_to_word_omml_element
from .schema import (
    DeckSpec,
    parse_emphasis_runs,
    strip_emphasis_keep_scripts,
    strip_emphasis_markup,
)
from .tokens import (
    ACADEMIC_RED,
    FONT_BODY_CN,
    FONT_BODY_EN,
    FONT_TITLE_CN,
    FONT_TITLE_EN,
    INK_BLACK,
    INK_MUTED,
    JLU_BLUE,
    PAPER_TYPE_LABELS,
    hex_to_rgb_tuple,
)


def _md_table_cell(text: str) -> str:
    """Escape pipes and newlines so arbitrary academic expressions never split Markdown table columns."""
    return text.replace("|", r"\|").replace("\r\n", "<br>").replace("\n", "<br>")


def _slide_heading_title(spec: DeckSpec, slide) -> str:
    if slide.title:
        return strip_emphasis_keep_scripts(slide.title)
    if slide.layout == "cover":
        return strip_emphasis_keep_scripts(spec.meta.title)
    if slide.layout == "toc":
        if slide.section_index is not None and 0 <= slide.section_index < len(spec.sections):
            return f"章节过渡 — {slide.section_index + 1:02d} {strip_emphasis_keep_scripts(spec.sections[slide.section_index])}"
        return "汇报目录"
    return strip_emphasis_keep_scripts(slide.closing_zh)


def render_script_markdown(spec: DeckSpec) -> str:
    """Compile a DeckSpec into a structured Chinese academic Markdown speaker script."""
    author_bits = [spec.meta.presenter]
    if spec.meta.advisor:
        author_bits.append(f"指导教师：{spec.meta.advisor}")
    if spec.meta.college:
        author_bits.append(spec.meta.college)
    if spec.meta.event_label:
        author_bits.append(spec.meta.event_label)
    lines: list[str] = [
        f"%% 文档标题 {spec.meta.title} — 逐页汇报讲稿与问答准备",
        "",
        f"%% 作者 {' · '.join(author_bits)}",
        "",
    ]
    if spec.meta.date:
        lines.extend([f"%% 日期 {spec.meta.date}", ""])

    if spec.meta.storyline is not None:
        sl = spec.meta.storyline
        lines.extend(["# 整场论证提纲", ""])
        if sl.paper_type:
            pt_label = PAPER_TYPE_LABELS.get(sl.paper_type, sl.paper_type)
            lines.append(f"- 论文体裁与叙事弧线：{pt_label}")
        if sl.audience:
            lines.append(f"- 面向听众：{strip_emphasis_keep_scripts(sl.audience)}")
        if sl.core_thesis:
            lines.append(f"- 核心论点：{strip_emphasis_keep_scripts(sl.core_thesis)}")
        if sl.chapter_logic:
            lines.append("- 章节逻辑脉络：")
            for idx, item in enumerate(sl.chapter_logic, 1):
                lines.append(f"  {idx}. {strip_emphasis_keep_scripts(item)}")
        if sl.terminology:
            lines.extend(["", "## 统一术语台账", "", "| 标准术语 | 首次展开 / 定义 | 禁用变体 |", "| --- | --- | --- |"])
            for term in sl.terminology:
                variants_str = _md_table_cell(" / ".join(term.banned_variants)) if term.banned_variants else "—"
                defn = _md_table_cell(strip_emphasis_keep_scripts(term.definition)) if term.definition else "—"
                canon = _md_table_cell(strip_emphasis_keep_scripts(term.canonical))
                lines.append(f"| {canon} | {defn} | {variants_str} |")
        lines.append("")

    if spec.sections:
        lines.extend(["# 汇报结构总览", ""])
        for idx, sec in enumerate(spec.sections, 1):
            lines.append(f"{idx}. {strip_emphasis_keep_scripts(sec)}")
        lines.append("")

    lines.extend(["# 逐页讲稿与技术细节", ""])
    for idx, slide in enumerate(spec.slides, 1):
        heading_title = _slide_heading_title(spec, slide)
        lines.extend([f"## 第 {idx} 页：{heading_title}", ""])

        if slide.message:
            lines.append(f"- **核心论点**：{strip_emphasis_keep_scripts(slide.message.strip())}")
        if slide.evidence:
            lines.append(f"- **支撑证据**：{strip_emphasis_keep_scripts(slide.evidence.strip())}")
        if slide.message or slide.evidence:
            lines.append("")

        if slide.speaker_notes:
            lines.extend(["### 口头讲稿", "", strip_emphasis_markup(slide.speaker_notes.strip()), ""])
        elif slide.prose:
            lines.extend(["### 口头讲稿", "", strip_emphasis_markup(slide.prose.strip()), ""])

        if slide.equations:
            lines.extend(["### 核心公式与符号说明", ""])
            for eq in slide.equations:
                lines.extend([f"$$ {eq} $$", ""])
            for note in slide.equation_notes:
                lines.append(f"- {strip_emphasis_markup(note)}")
            if slide.equation_notes:
                lines.append("")

        if slide.table is not None:
            lines.extend(["### 对应数据表", ""])
            if slide.table.caption:
                lines.extend([f"%% 表题 {slide.table.caption}", ""])
            headers = slide.table.headers
            lines.append("| " + " | ".join(_md_table_cell(h) for h in headers) + " |")
            lines.append("| " + " | ".join(["---"] * len(headers)) + " |")
            for row in slide.table.rows:
                lines.append("| " + " | ".join(_md_table_cell(strip_emphasis_markup(c)) for c in row) + " |")
            lines.append("")
            if slide.table.note:
                lines.extend([f"%% 表注 {strip_emphasis_markup(slide.table.note)}", ""])

        if slide.word_detail:
            lines.extend(["### 补充推导与背景细节", "", strip_emphasis_markup(slide.word_detail.strip()), ""])

        if slide.qa_prep:
            lines.extend(["### 评审/老师可能追问与应答要点", ""])
            for qa in slide.qa_prep:
                q = strip_emphasis_markup(qa.get("q", "").strip())
                a = strip_emphasis_markup(qa.get("a", "").strip())
                if q:
                    lines.append(f"**问：{q}**")
                    lines.append("")
                if a:
                    lines.append(f"答：{a}")
                    lines.append("")

    return "\n".join(lines).rstrip() + "\n"


def _docx_rgb(hex_color: str) -> RGBColor:
    return RGBColor(*hex_to_rgb_tuple(hex_color))


def _set_docx_run_font(
    run,
    *,
    ea: str = FONT_BODY_CN,
    latin: str = FONT_BODY_EN,
    size_pt: float = 11.0,
    bold: bool = False,
    color_hex: str = INK_BLACK,
    script: str = "normal",
) -> None:
    run.font.name = latin
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = _docx_rgb(color_hex)
    if script == "sub":
        run.font.subscript = True
    elif script == "sup":
        run.font.superscript = True
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), latin)
    rFonts.set(qn("w:hAnsi"), latin)
    rFonts.set(qn("w:eastAsia"), ea)


def _add_docx_rich_runs(
    paragraph,
    text: str,
    *,
    ea: str = FONT_BODY_CN,
    latin: str = FONT_BODY_EN,
    size_pt: float = 10.5,
    bold: bool = False,
    color_hex: str = INK_BLACK,
) -> None:
    colors = {"red": ACADEMIC_RED, "blue": JLU_BLUE, "normal": color_hex}
    for seg in parse_emphasis_runs(text):
        r = paragraph.add_run(seg.text)
        _set_docx_run_font(
            r,
            ea=ea,
            latin=latin,
            size_pt=size_pt,
            bold=bold or seg.emphasis != "normal",
            color_hex=colors[seg.emphasis],
            script=seg.script,
        )


def _set_cell_border(cell, *, top: str | None = None, bottom: str | None = None) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is not None:
        tcPr.remove(tcBorders)
    tcBorders = OxmlElement("w:tcBorders")
    tcPr.append(tcBorders)
    # Strict OOXML CT_TcBorders schema order: top, left, bottom, right
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        tcBorders.append(el)
        spec = top if edge == "top" else (bottom if edge == "bottom" else None)
        if spec:
            val, sz = spec.split(":")
            el.set(qn("w:val"), val)
            el.set(qn("w:sz"), sz)
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "111827")
        else:
            el.set(qn("w:val"), "nil")


def build_companion_docx(spec: DeckSpec, docx_out: str | Path) -> Path:
    """Compile a DeckSpec directly into a clean academic Word (.docx) companion script."""
    out_path = Path(docx_out).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()

    for sec in doc.sections:
        sec.top_margin = Inches(0.85)
        sec.bottom_margin = Inches(0.85)
        sec.left_margin = Inches(0.95)
        sec.right_margin = Inches(0.95)

    # Document Title & Meta
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_after = Pt(6)
    r_t = p_title.add_run(f"{spec.meta.title}\n逐页汇报讲稿与问答准备")
    _set_docx_run_font(r_t, ea=FONT_TITLE_CN, latin=FONT_TITLE_EN, size_pt=16.0, bold=True, color_hex=JLU_BLUE)

    meta_bits = [f"汇报人：{spec.meta.presenter}"]
    if spec.meta.advisor:
        meta_bits.append(f"指导教师：{spec.meta.advisor}")
    if spec.meta.college:
        meta_bits.append(spec.meta.college)
    if spec.meta.date:
        meta_bits.append(spec.meta.date)
    p_meta = doc.add_paragraph()
    p_meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_meta.paragraph_format.space_after = Pt(14)
    r_m = p_meta.add_run("  |  ".join(meta_bits))
    _set_docx_run_font(r_m, size_pt=10.5, color_hex=INK_MUTED)

    sec_num = 1
    if spec.meta.storyline is not None:
        sl = spec.meta.storyline
        hs = doc.add_paragraph()
        hs.paragraph_format.space_before = Pt(6)
        hs.paragraph_format.space_after = Pt(4)
        _set_docx_run_font(
            hs.add_run("一、整场论证提纲"),
            ea=FONT_TITLE_CN,
            latin=FONT_TITLE_EN,
            size_pt=13.0,
            bold=True,
            color_hex=JLU_BLUE,
        )
        if sl.paper_type:
            pp = doc.add_paragraph()
            pp.paragraph_format.left_indent = Inches(0.20)
            pp.paragraph_format.space_after = Pt(2)
            _set_docx_run_font(pp.add_run("论文体裁与叙事弧线："), size_pt=10.5, bold=True, color_hex=JLU_BLUE)
            _add_docx_rich_runs(pp, PAPER_TYPE_LABELS.get(sl.paper_type, sl.paper_type), size_pt=10.5)
        if sl.audience:
            pa = doc.add_paragraph()
            pa.paragraph_format.left_indent = Inches(0.20)
            pa.paragraph_format.space_after = Pt(2)
            _set_docx_run_font(pa.add_run("面向听众："), size_pt=10.5, bold=True, color_hex=JLU_BLUE)
            _add_docx_rich_runs(pa, sl.audience, size_pt=10.5)
        if sl.core_thesis:
            pt = doc.add_paragraph()
            pt.paragraph_format.left_indent = Inches(0.20)
            pt.paragraph_format.space_after = Pt(3)
            _set_docx_run_font(pt.add_run("核心论点："), size_pt=10.5, bold=True, color_hex=JLU_BLUE)
            _add_docx_rich_runs(pt, sl.core_thesis, size_pt=10.5)
        for idx, logic_item in enumerate(sl.chapter_logic, 1):
            pl = doc.add_paragraph()
            pl.paragraph_format.left_indent = Inches(0.32)
            pl.paragraph_format.space_after = Pt(2)
            _add_docx_rich_runs(pl, f"{idx}. {logic_item}", size_pt=10.5)
        if sl.terminology:
            ht = doc.add_paragraph()
            ht.paragraph_format.space_before = Pt(6)
            ht.paragraph_format.space_after = Pt(3)
            _set_docx_run_font(
                ht.add_run("统一术语台账"),
                ea=FONT_TITLE_CN,
                latin=FONT_TITLE_EN,
                size_pt=11.0,
                bold=True,
                color_hex=JLU_BLUE,
            )
            term_rows = [
                ["标准术语", "首次展开 / 定义", "禁用变体"],
                *[
                    [
                        strip_emphasis_keep_scripts(t.canonical),
                        strip_emphasis_keep_scripts(t.definition) or "—",
                        " / ".join(t.banned_variants) if t.banned_variants else "—",
                    ]
                    for t in sl.terminology
                ],
            ]
            t_tbl = doc.add_table(rows=len(term_rows), cols=3)
            t_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            for r_i, row_vals in enumerate(term_rows):
                for c_i, val in enumerate(row_vals):
                    cell = t_tbl.cell(r_i, c_i)
                    top_b = "single:12" if r_i == 0 else None
                    bot_b = "single:6" if r_i == 0 else ("single:12" if r_i == len(term_rows) - 1 else None)
                    _set_cell_border(cell, top=top_b, bottom=bot_b)
                    cp = cell.paragraphs[0]
                    cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    cp.paragraph_format.space_before = Pt(2)
                    cp.paragraph_format.space_after = Pt(2)
                    _add_docx_rich_runs(
                        cp,
                        val,
                        size_pt=9.5,
                        bold=(r_i == 0 or c_i == 0),
                        color_hex=JLU_BLUE if (r_i == 0 or c_i == 0) else INK_BLACK,
                    )
        sec_num += 1

    cn_nums = ("一", "二", "三", "四")
    if spec.sections:
        h0 = doc.add_paragraph()
        h0.paragraph_format.space_before = Pt(6)
        h0.paragraph_format.space_after = Pt(4)
        _set_docx_run_font(
            h0.add_run(f"{cn_nums[sec_num - 1]}、汇报结构总览"),
            ea=FONT_TITLE_CN,
            latin=FONT_TITLE_EN,
            size_pt=13.0,
            bold=True,
            color_hex=JLU_BLUE,
        )
        for idx, sec_name in enumerate(spec.sections, 1):
            ps = doc.add_paragraph()
            ps.paragraph_format.left_indent = Inches(0.25)
            ps.paragraph_format.space_after = Pt(2)
            _add_docx_rich_runs(ps, f"{idx}. {strip_emphasis_keep_scripts(sec_name)}", size_pt=11.0)
        sec_num += 1

    h1 = doc.add_paragraph()
    h1.paragraph_format.space_before = Pt(10)
    h1.paragraph_format.space_after = Pt(4)
    _set_docx_run_font(
        h1.add_run(f"{cn_nums[sec_num - 1]}、逐页讲稿、公式推导与问答准备"),
        ea=FONT_TITLE_CN,
        latin=FONT_TITLE_EN,
        size_pt=13.0,
        bold=True,
        color_hex=JLU_BLUE,
    )

    for idx, slide in enumerate(spec.slides, 1):
        heading_title = _slide_heading_title(spec, slide)
        ph = doc.add_paragraph()
        ph.paragraph_format.space_before = Pt(10)
        ph.paragraph_format.space_after = Pt(4)
        _add_docx_rich_runs(
            ph,
            f"第 {idx} 页：{heading_title}（版式：{slide.layout}）",
            ea=FONT_TITLE_CN,
            latin=FONT_TITLE_EN,
            size_pt=12.0,
            bold=True,
            color_hex=JLU_BLUE,
        )

        if slide.message:
            pm = doc.add_paragraph()
            pm.paragraph_format.left_indent = Inches(0.18)
            pm.paragraph_format.space_after = Pt(2)
            _set_docx_run_font(pm.add_run("核心论点："), size_pt=10.5, bold=True, color_hex=JLU_BLUE)
            _add_docx_rich_runs(pm, slide.message.strip(), size_pt=10.5)
        if slide.evidence:
            pe = doc.add_paragraph()
            pe.paragraph_format.left_indent = Inches(0.18)
            pe.paragraph_format.space_after = Pt(3)
            _set_docx_run_font(pe.add_run("支撑证据："), size_pt=10.0, bold=True, color_hex=INK_MUTED)
            _add_docx_rich_runs(pe, slide.evidence.strip(), size_pt=10.0, color_hex=INK_MUTED)

        speech = (slide.speaker_notes or slide.prose).strip()
        if speech:
            ps = doc.add_paragraph()
            ps.paragraph_format.first_line_indent = Inches(0.28)
            ps.paragraph_format.line_spacing = 1.4
            ps.paragraph_format.space_after = Pt(4)
            _add_docx_rich_runs(ps, speech, size_pt=10.5)

        if slide.equations:
            for eq in slide.equations:
                peq = doc.add_paragraph()
                peq.alignment = WD_ALIGN_PARAGRAPH.CENTER
                peq.paragraph_format.space_before = Pt(3)
                peq.paragraph_format.space_after = Pt(3)
                # Native WordprocessingML <m:oMathPara> with valid <w:rPr>
                peq._p.append(latex_to_word_omml_element(eq, font_size_pt=12.0, color_hex=INK_BLACK))
            for note in slide.equation_notes:
                pn = doc.add_paragraph()
                pn.paragraph_format.left_indent = Inches(0.25)
                pn.paragraph_format.space_after = Pt(2)
                _set_docx_run_font(pn.add_run("• "), size_pt=10.0, color_hex=INK_MUTED)
                _add_docx_rich_runs(pn, note, size_pt=10.0, color_hex=INK_MUTED)

        if slide.table is not None:
            t_spec = slide.table
            if t_spec.caption:
                pc = doc.add_paragraph()
                pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pc.paragraph_format.space_before = Pt(4)
                pc.paragraph_format.space_after = Pt(2)
                _add_docx_rich_runs(pc, t_spec.caption, size_pt=10.5, bold=True)
            tbl = doc.add_table(rows=1 + len(t_spec.rows), cols=len(t_spec.headers))
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            all_rows = [t_spec.headers, *t_spec.rows]
            for r_i, row_vals in enumerate(all_rows):
                for c_i, val in enumerate(row_vals):
                    cell = tbl.cell(r_i, c_i)
                    top_b = "single:12" if r_i == 0 else None
                    bot_b = "single:6" if r_i == 0 else ("single:12" if r_i == len(all_rows) - 1 else None)
                    _set_cell_border(cell, top=top_b, bottom=bot_b)
                    cp = cell.paragraphs[0]
                    cp.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_i in t_spec.left_align_cols else WD_ALIGN_PARAGRAPH.CENTER
                    cp.paragraph_format.space_before = Pt(2)
                    cp.paragraph_format.space_after = Pt(2)
                    is_hl = r_i > 0 and (r_i - 1) in t_spec.highlight_rows
                    _add_docx_rich_runs(
                        cp,
                        val,
                        size_pt=9.5,
                        bold=(r_i == 0 or is_hl),
                        color_hex=JLU_BLUE if is_hl else INK_BLACK,
                    )
            if t_spec.note:
                pn = doc.add_paragraph()
                pn.paragraph_format.space_before = Pt(2)
                pn.paragraph_format.space_after = Pt(4)
                _add_docx_rich_runs(pn, t_spec.note, size_pt=9.5, color_hex=INK_MUTED)

        if slide.word_detail:
            pd = doc.add_paragraph()
            pd.paragraph_format.first_line_indent = Inches(0.28)
            pd.paragraph_format.line_spacing = 1.4
            _add_docx_rich_runs(pd, slide.word_detail.strip(), size_pt=10.5)

        if slide.qa_prep:
            for qa in slide.qa_prep:
                q = qa.get("q", "").strip()
                a = qa.get("a", "").strip()
                if q:
                    pq = doc.add_paragraph()
                    pq.paragraph_format.space_before = Pt(4)
                    pq.paragraph_format.space_after = Pt(2)
                    _add_docx_rich_runs(pq, f"可能追问：{q}", size_pt=10.5, bold=True, color_hex=ACADEMIC_RED)
                if a:
                    pa = doc.add_paragraph()
                    pa.paragraph_format.left_indent = Inches(0.25)
                    pa.paragraph_format.space_after = Pt(3)
                    _add_docx_rich_runs(pa, f"建议应答：{a}", size_pt=10.5)

    doc.save(str(out_path))
    return out_path


def generate_companion_script(
    spec: DeckSpec,
    md_out: str | Path,
    docx_out: str | Path | None = None,
) -> tuple[Path, Path | None, str]:
    """Write companion Markdown script and natively compile companion academic Word `.docx`."""
    md_path = Path(md_out).resolve()
    md_path.parent.mkdir(parents=True, exist_ok=True)
    md_path.write_text(render_script_markdown(spec), encoding="utf-8")

    if docx_out is None:
        return md_path, None, "markdown-only"

    built_docx = build_companion_docx(spec, docx_out)
    return md_path, built_docx, "ok (native python-docx with OMML)"
