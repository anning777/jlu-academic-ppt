"""Inspect slides in presentation order, independent of ZIP and relationship numbering."""

from __future__ import annotations

import hashlib
import json
import posixpath
import re
from pathlib import Path
from typing import Any
from urllib.parse import unquote
from zipfile import ZipFile

from lxml import etree as ET
from pptx.oxml.ns import qn
from pptx.util import Inches

BUILD_STATE_FILENAME = ".jlu_ppt_build_state.json"
_R = qn("r:id")[:-2]


def _xml(data):
    return ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True))


def _target(part, target):
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), unquote(target.split("#")[0]))).lstrip("/")


def _rels(package, part):
    directory, name = posixpath.split(part)
    path = f"{directory}/_rels/{name}.rels"
    if path not in package.NameToInfo:
        return {}
    return {r.get("Id"): (r.get("Type").split("/")[-1],
                          None if r.get("TargetMode") == "External" else _target(part, r.get("Target")),
                          r.get("Target")) for r in _xml(package.read(path))}


def _slides(package):
    part = "ppt/presentation.xml"
    rels = _rels(package, part)
    return [rels[s.get(qn("r:id"))][1] for s in _xml(package.read(part)).iter(qn("p:sldId"))]


def _related(rels, kind):
    return next((path for typ, path, _ in rels.values() if typ == kind), None)


def _text(node):
    return "".join(t.text or "" for t in node.iter(qn("a:t"))).strip()


_PART_PREFIX_RE = re.compile(r"^(?:PART\s*)?\d{1,2}$", re.IGNORECASE)


def _para_max_sz(para) -> int:
    sizes = [int(p.get("sz", 0)) for p in para.iter() if p.get("sz") and str(p.get("sz")).isdigit()]
    return max(sizes, default=0)


def _shape_top_emu(shape) -> int | None:
    off = shape.find("./" + qn("p:spPr") + "/" + qn("a:xfrm") + "/" + qn("a:off"))
    if off is not None and off.get("y") and str(off.get("y")).lstrip("-").isdigit():
        return int(off.get("y"))
    return None


def _pick_title_paragraph(shape):
    """Select the exact title paragraph inside a shape without touching sibling subtitle/prose paragraphs."""
    paras = [p for p in shape.iter(qn("a:p")) if _text(p)]
    if not paras:
        all_paras = list(shape.iter(qn("a:p")))
        return all_paras[0] if all_paras else None
    if any(ph.get("type") in ("title", "ctrTitle") for ph in shape.iter(qn("p:ph"))):
        return paras[0]
    if len(paras) == 1:
        return paras[0]
    # On chapter dividers (PART 01 / 01 / Chapter Name / prose), skip pure badge/number prefixes
    # and pick the first substantial heading paragraph (>= 18pt, non-prefix).
    for para in paras:
        txt = _text(para)
        if not _PART_PREFIX_RE.fullmatch(txt) and _para_max_sz(para) >= 1800:
            return para
    for para in paras:
        if not _PART_PREFIX_RE.fullmatch(_text(para)):
            return para
    return paras[0]


def _title_shape_strict(root):
    """Locate an explicitly identified title shape only (title/ctrTitle placeholder or name='slide_title').

    Never guesses by font size or coordinates, so ordinary body textboxes cannot be overwritten.
    """
    shapes = [s for s in root.iter(qn("p:sp")) if s.find(qn("p:txBody")) is not None]
    placeholders = [
        s for s in shapes if any(ph.get("type") in ("title", "ctrTitle") for ph in s.iter(qn("p:ph")))
    ]
    if len(placeholders) == 1:
        return placeholders[0]
    if len(placeholders) > 1:
        return None
    named = []
    for s in shapes:
        cnv = s.find("./" + qn("p:nvSpPr") + "/" + qn("p:cNvPr"))
        if cnv is not None and cnv.get("name") == "slide_title":
            named.append(s)
    if len(named) == 1:
        return named[0]
    return None


def _title_shape(root):
    """Best-effort title shape lookup for read-only inspection."""
    strict = _title_shape_strict(root)
    if strict is not None:
        return strict
    shapes = [s for s in root.iter(qn("p:sp")) if s.find(qn("p:txBody")) is not None and _text(s)]
    for shape in shapes:
        if any(int(p.get("sz", 0)) >= 2000 for p in shape.iter() if p.get("sz") and str(p.get("sz")).isdigit()):
            return shape
    return None


def _digest(data):
    return hashlib.sha256(data).hexdigest()


def _normalize_chrome(root):
    """Normalize only explicit page-number / chapter-tab chrome (never ordinary bottom content)."""
    for shape in root.iter(qn("p:sp")):
        cnv = shape.find("./" + qn("p:nvSpPr") + "/" + qn("p:cNvPr"))
        name = (cnv.get("name") or "") if cnv is not None else ""
        has_slidenum_fld = any(f.get("type") == "slidenum" for f in shape.iter(qn("a:fld")))
        is_sldnum_ph = any(ph.get("type") == "sldNum" for ph in shape.iter(qn("p:ph")))
        if is_sldnum_ph or has_slidenum_fld or name == "page":
            for t in shape.iter(qn("a:t")):
                t.text = "#"
        elif name.startswith("tab_"):
            for fill in list(shape.iter(qn("a:solidFill"))):
                fill.getparent().remove(fill)
            for prop in shape.iter(qn("a:rPr")):
                prop.attrib.pop("b", None)


def _part_graph_digest(package: ZipFile, part: str, *, normalize_chrome: bool = False, visiting: frozenset[str] = frozenset()) -> str:
    """Recursively hash a package part together with its transitive XML/binary dependencies."""
    if part in visiting:
        return f"cycle:{part}"
    if part not in package.NameToInfo:
        return f"missing:{part}"
    next_visiting = visiting | {part}
    raw = package.read(part)
    rels = _rels(package, part)
    is_xml = part.endswith(".xml")
    if is_xml:
        try:
            root = _xml(raw)
        except ET.XMLSyntaxError:
            body_digest = _digest(raw)
        else:
            if normalize_chrome:
                _normalize_chrome(root)
            for node in root.iter():
                for attr, rid in list(node.attrib.items()):
                    if attr.startswith(_R) and rid in rels:
                        kind, target_path, target_raw = rels[rid]
                        if part.startswith("ppt/slideMasters/") and kind == "slideLayout":
                            node.set(attr, "slideLayout:sibling")
                            continue
                        if target_path:
                            dep = _part_graph_digest(
                                package, target_path, normalize_chrome=normalize_chrome, visiting=next_visiting
                            )
                        else:
                            dep = target_raw
                        node.set(attr, f"{kind}:{dep}")
            body_digest = _digest(ET.tostring(root, method="c14n", exclusive=True))
    else:
        body_digest = _digest(raw)

    # Also include relationships not referenced directly via XML attributes (e.g. slide -> slideLayout -> slideMaster -> theme, chart -> xlsx)
    rel_entries = []
    for kind, target_path, target_raw in rels.values():
        if kind == "slide":
            # Avoid back-edges from layouts/notes to other slides in the deck
            continue
        if part.startswith("ppt/slideMasters/") and kind == "slideLayout":
            # Do not fan back out from slideMaster into unrelated sibling slideLayouts
            continue
        if target_path:
            dep = _part_graph_digest(
                package, target_path, normalize_chrome=normalize_chrome, visiting=next_visiting
            )
        else:
            dep = target_raw
        rel_entries.append(f"{kind}={dep}")
    rel_entries.sort()
    payload = (body_digest + "\n" + "\n".join(rel_entries)).encode("utf-8")
    return _digest(payload)


def _fingerprint(package, part, root, index):
    rels = _rels(package, part)
    notes = _related(rels, "notesSlide")
    texts = [_text(p) for p in root.iter(qn("a:p"))]
    if notes and notes in package.NameToInfo:
        texts.append(_text(_xml(package.read(notes))))
    full = _part_graph_digest(package, part, normalize_chrome=False)
    chrome_norm = _part_graph_digest(package, part, normalize_chrome=True)
    return dict(index=index, content_hash=full, text_hash=_digest("\n".join(texts).encode()),
                chrome_only_hash=chrome_norm)


def compute_slide_fingerprints(pptx_path: str | Path) -> list[dict[str, Any]]:
    with ZipFile(pptx_path) as package:
        return [_fingerprint(package, part, _xml(package.read(part)), i)
                for i, part in enumerate(_slides(package), 1)]


def inspect_pptx(pptx_path: str | Path) -> dict[str, Any]:
    slides = []
    with ZipFile(pptx_path) as package:
        def name(path):
            return _xml(package.read(path)).find(qn("p:cSld")).get("name") or Path(path).stem

        masters = [name(p) for p in package.namelist() if re.fullmatch(r"ppt/slideMasters/[^/]+\.xml", p)]
        layouts = [name(p) for p in package.namelist() if re.fullmatch(r"ppt/slideLayouts/[^/]+\.xml", p)]
        for i, part in enumerate(_slides(package), 1):
            root = _xml(package.read(part))
            layout = _related(_rels(package, part), "slideLayout")
            title = _title_shape(root)
            title_para = _pick_title_paragraph(title) if title is not None else None
            text = "\n".join(_text(p) for p in root.iter(qn("a:p")))
            tree = root.find(".//" + qn("p:spTree"))
            slides.append(dict(
                index=i, layout_name=name(layout) if layout else "",
                title=_text(title_para) if title_para is not None else text.partition("\n")[0],
                shape_count=sum(ET.QName(s).localname in ("sp", "pic", "grpSp", "graphicFrame", "cxnSp") for s in tree),
                native_chart_count=len(list(root.iter(qn("c:chart")))),
                image_count=len(list(root.iter(qn("p:pic")))), table_count=len(list(root.iter(qn("a:tbl")))),
                has_animations=root.find(qn("p:timing")) is not None,
                figure_labels=re.findall(r"图[ \t]*\d+", text), table_labels=re.findall(r"表[ \t]*\d+", text),
                fingerprint=_fingerprint(package, part, root, i)["content_hash"]))
    return dict(path=str(pptx_path), slide_count=len(slides), masters=masters, layouts=layouts, slides=slides)


def diff_pptx_decks(old_pptx: str | Path, new_pptx: str | Path, *, allowed_slides: set[int] | None = None,
                    allow_coupled_chrome: bool = True) -> dict[str, Any]:
    old, new = map(compute_slide_fingerprints, (old_pptx, new_pptx))
    changed, chrome = [], []
    for i in range(max(len(old), len(new))):
        if i >= min(len(old), len(new)):
            changed.append(i + 1)
        elif old[i]["content_hash"] != new[i]["content_hash"]:
            changed.append(i + 1)
            if old[i]["chrome_only_hash"] == new[i]["chrome_only_hash"]:
                chrome.append(i + 1)
    unexpected = [] if allowed_slides is None else sorted(
        set(changed) - allowed_slides - (set(chrome) if allow_coupled_chrome else set()))
    return dict(passed=not unexpected, old_slide_count=len(old), new_slide_count=len(new),
                changed_slides=changed, chrome_only_slides=chrome, unexpected_changes=unexpected,
                summary=f"变化 {len(changed)} 页，其中仅页码或导航变化 {len(chrome)} 页，超出范围 {len(unexpected)} 页")


def _state(path: Path) -> tuple[Path, dict[str, Any]]:
    file = path.with_name(BUILD_STATE_FILENAME)
    if not file.exists():
        return file, {}
    try:
        data = json.loads(file.read_text("utf-8"))
        return file, data if isinstance(data, dict) else {}
    except (OSError, json.JSONDecodeError):
        return file, {}


def stage_build_fingerprint(
    final_pptx_path: str | Path,
    staged_pptx_path: str | Path,
    staged_state_path: str | Path,
    *,
    extra_pairs: list[tuple[str | Path, str | Path]] | None = None,
) -> tuple[Path, Path]:
    """Write updated build-state JSON to staged_state_path for atomic publication alongside final artifacts."""
    final_path = Path(final_pptx_path)
    state_dst, state = _state(final_path)
    state[final_path.name] = {"sha256": _digest(Path(staged_pptx_path).read_bytes())}
    for extra_final, extra_staged in extra_pairs or []:
        ef = Path(extra_final)
        state[ef.name] = {"sha256": _digest(Path(extra_staged).read_bytes())}
    staged_dst = Path(staged_state_path)
    staged_dst.write_text(json.dumps(state, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return staged_dst, state_dst


def record_build_fingerprint(pptx_path: str | Path) -> Path:
    path = Path(pptx_path)
    file, state = _state(path)
    state[path.name] = {"sha256": _digest(path.read_bytes())}
    file.write_text(json.dumps(state, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return file


def check_manual_edit_conflict(pptx_path: str | Path) -> str | None:
    path = Path(pptx_path)
    if not path.exists():
        return None
    _, state = _state(path)
    entry = state.get(path.name)
    previous = entry.get("sha256") if isinstance(entry, dict) else None
    if not previous:
        return f"{path.name} 已存在但缺少构建指纹记录（可能是旧版或手工导入文件），请先备份或使用 --force 强制覆盖。"
    if previous != _digest(path.read_bytes()):
        return f"{path.name} 已被手工修改，请先备份或使用 --force 强制覆盖。"
    return None
