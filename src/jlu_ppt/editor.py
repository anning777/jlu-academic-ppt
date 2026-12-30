"""Surgical edits to slide and notes parts without round-tripping the presentation."""

from __future__ import annotations

import re
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import Any
from zipfile import ZipFile

from lxml import etree as ET
from pptx.oxml.ns import qn

from .inspect_diff import _pick_title_paragraph, _related, _rels, _slides, _title_shape_strict, _xml
from .qa import audit_pptx_file


def _item(items, index, label):
    if type(index) is not int or not 0 <= index < len(items):
        raise ValueError(f"{label}越界：{index}")
    return items[index]


def _set_paragraph_text(para, text):
    """Replace visible text inside a single <a:p> while preserving its run/paragraph formatting and siblings."""
    runs = para.findall(qn("a:r"))
    run = runs[0] if runs else ET.Element(qn("a:r"))
    for child in list(para):
        if child.tag not in (qn("a:pPr"), qn("a:endParaRPr")):
            para.remove(child)
    para.insert(int(para.find(qn("a:pPr")) is not None), run)
    node = run.find(qn("a:t"))
    if node is None:
        node = ET.SubElement(run, qn("a:t"))
    node.text = text


def _set_text(container, text):
    paragraphs = list(container.iter(qn("a:p")))
    if not paragraphs:
        raise ValueError("未找到可编辑段落")
    first = paragraphs[0]
    for p in paragraphs[1:]:
        p.getparent().remove(p)
    _set_paragraph_text(first, text)


def _find_shape_by_name(root, shape_name: str):
    for shape in root.iter(qn("p:sp")):
        cnv = shape.find("./" + qn("p:nvSpPr") + "/" + qn("p:cNvPr"))
        if cnv is not None and cnv.get("name") == shape_name and shape.find(qn("p:txBody")) is not None:
            return shape
    raise ValueError(f"未找到指定文本框：{shape_name}")


def _replace(root, old, new):
    if not old:
        raise ValueError("替换原文不能为空")
    hits = 0
    for body in root.iter(qn("p:txBody")):
        for para in body.findall(qn("a:p")):
            nodes = para.findall(qn("a:r") + "/" + qn("a:t"))
            source = "".join(n.text or "" for n in nodes)
            # Work backwards so offsets before the current match remain valid across runs.
            for match in reversed(list(re.finditer(re.escape(old), source))):
                hits += 1
                offset = 0
                for node in nodes:
                    value = node.text or ""
                    end = offset + len(value)
                    if end > match.start() and offset < match.end():
                        prefix = value[:match.start()-offset] + new if offset <= match.start() else ""
                        node.text = prefix + value[match.end()-offset:]
                    offset = end
    if not hits:
        raise ValueError(f"未命中原文：{old}")


def _edit(root, op):
    action = op["op"]
    if action == "replace_text":
        _replace(root, op["old"], op["new"])
    elif action == "set_title":
        shape_name = op.get("shape_name")
        title = _find_shape_by_name(root, shape_name) if shape_name else _title_shape_strict(root)
        if title is None:
            raise ValueError("无法可靠识别标题框，请改用 replace_text 或显式指定 shape_name/paragraph_index")
        paragraphs = list(title.iter(qn("a:p")))
        if "paragraph_index" in op:
            target_para = _item(paragraphs, op["paragraph_index"], "标题段落")
        else:
            target_para = _pick_title_paragraph(title)
        if target_para is None:
            raise ValueError("未找到可编辑标题段落")
        _set_paragraph_text(target_para, op["text"])
    elif action == "set_table_cell":
        table = _item(list(root.iter(qn("a:tbl"))), op.get("table_index", 0), "表格")
        row = _item(table.findall(qn("a:tr")), op["row"], "行")
        cell = _item(row.findall(qn("a:tc")), op["col"], "列")
        _set_text(cell, op["text"])
    elif action == "set_notes":
        for shape in root.iter(qn("p:sp")):
            if any(ph.get("type") == "body" for ph in shape.iter(qn("p:ph"))):
                _set_text(shape, op["text"])
                return True
        raise ValueError("备注页缺少正文占位符，无法执行 set_notes")
    else:
        raise ValueError(f"不支持的操作：{action}")
    return True


def patch_pptx_inplace(pptx_path: str | Path, ops: list[dict[str, Any]], out_path: str | Path) -> dict[str, Any]:
    out = Path(out_path)
    modified = set()
    parts = {}
    with NamedTemporaryFile(dir=out.parent, suffix=".pptx", delete=False) as handle:
        tmp = Path(handle.name)
    try:
        with ZipFile(pptx_path) as src:
            slides = _slides(src)
            for op in ops:
                page = op["slide"]
                if type(page) is not int or not 1 <= page <= len(slides):
                    raise ValueError(f"页码越界：{page}")
                part = slides[page-1]
                if op["op"] == "set_notes":
                    part = _related(_rels(src, part), "notesSlide")
                    if not part:
                        raise ValueError(f"第 {page} 页缺少备注页，无法执行 set_notes")
                root = parts.get(part)
                if root is None:
                    root = _xml(src.read(part))
                if _edit(root, op):
                    parts[part] = root
                    modified.add(page)
            with ZipFile(tmp, "w") as dst:
                dst.comment = src.comment
                for info in src.infolist():
                    data = src.read(info)
                    if info.filename in parts:
                        root = parts[info.filename]
                        before = _xml(data).find(qn("p:timing"))
                        if ET.tostring(before) != ET.tostring(root.find(qn("p:timing"))) if before is not None else False:
                            raise ValueError("动画树发生变化，已取消写入")
                        data = ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
                    dst.writestr(info, data)
        # Validate the complete candidate before replacing even an existing destination.
        report = audit_pptx_file(tmp)
        if any(f.code == "corrupt_package_structure" for f in report.findings):
            raise ValueError("文件结构损坏，已取消写入")
        tmp.replace(out)
    finally:
        tmp.unlink(missing_ok=True)
    return dict(modified_slides=sorted(modified), preserved_master_bytes=True, preserved_animations=True,
                qa_counts=report.counts, qa_findings=report.to_dict()["findings"])
