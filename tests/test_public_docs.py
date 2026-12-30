"""Documentation, bilingual pairing, CLI flag, metadata, and public-repo hygiene guard tests."""

from __future__ import annotations

import argparse
import json
import re
import shlex
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile

import yaml
from PIL import Image

from jlu_ppt.cli import build_parser
from jlu_ppt.qa import audit_deck_spec
from jlu_ppt.schema import DeckMeta, load_deck_spec

REPO_ROOT = Path(__file__).resolve().parents[1]
LINK_RE = re.compile(r"!?\[[^\]]*\]\(([^)]+)\)")
IMG_SRC_RE = re.compile(r'<img\b[^>]*\bsrc="([^"]+)"')
HREF_RE = re.compile(r'<a\b[^>]*\bhref="([^"]+)"')
CLI_LINE_RE = re.compile(r"\bjlu-ppt\s+([^\r\n`|]+)")

# Generic structural privacy & process-hygiene rules (no literal personal samples, no self-exemption)
BANNED_PUBLIC_PATTERNS: tuple[tuple[str, re.Pattern[str]], ...] = (
    ("windows_user_path", re.compile(r"(?i)(?:^|[^A-Za-z])[A-Z]:[/\\]Users[/\\]")),
    ("posix_user_path", re.compile(r"(?:^|[^A-Za-z0-9_])/(?:Users|home)/[A-Za-z0-9._-]+/")),
    ("local_workspace_path", re.compile(r"(?i)(?:^|[^A-Za-z])[A-Z]:[/\\](?!Program Files[/\\]OriginLab)[A-Za-z0-9_.-]+[/\\]projects[/\\]")),
    ("windows_hostname", re.compile(r"\bDESKTOP-[A-Z0-9]{5,}\b")),
    ("ai_coauthor_trailer", re.compile(r"(?i)\bco\x2dauthored\x2dby:")),
    ("ai_generated_trailer", re.compile(r"(?i)\bgenerated\s+with\s+(?:claude|codex|gemini|gpt|ai)\b")),
    ("internal_review_round", re.compile(r"(?i)(?:^|[^A-Za-z0-9])(?:review_round\d|round[_\s]*[1-9][_\s]*(?:blocker|guard|fix|review))")),
    ("internal_blocker_id", re.compile(r"(?i)(?:^|[^A-Za-z0-9])(?:blocker|suggestion)(?:\s*#|_?)[0-9]+\b")),
    ("internal_process_tag", re.compile(r"(?i)\b(?:codex\x2dreview|lesson\x2dto\x2dcheck)\b")),
)

ALLOWED_PLACEHOLDER_PRESENTERS: frozenset[str] = frozenset({"汇报人", "Presenter", "示例汇报人", ""})
DISALLOWED_IMAGE_META_KEYS: frozenset[str] = frozenset(
    {
        "exif",
        "xmp",
        "xml:com.adobe.xmp",
        "comment",
        "author",
        "software",
        "description",
        "parameters",
        "title",
        "source",
        "creation time",
    }
)
CORE_NS = {
    "dc": "http://purl.org/dc/elements/1.1/",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
}


def _subcommand_flags() -> dict[str, set[str]]:
    parser = build_parser()
    result: dict[str, set[str]] = {}
    for action in parser._actions:
        if isinstance(action, argparse._SubParsersAction):
            for name, subparser in action.choices.items():
                flags: set[str] = set()
                for sub_act in subparser._actions:
                    flags.update(sub_act.option_strings)
                result[name] = flags
    return result


def test_bilingual_readmes_links_images_and_cli_commands() -> None:
    en_readme = REPO_ROOT / "README.md"
    zh_readme = REPO_ROOT / "README.zh-CN.md"
    assert en_readme.is_file() and zh_readme.is_file()
    assert (REPO_ROOT / "LICENSE").is_file()

    subcommands = _subcommand_flags()
    assert subcommands

    for doc_path in (en_readme, zh_readme):
        text = doc_path.read_text(encoding="utf-8")
        targets = set(LINK_RE.findall(text)) | set(IMG_SRC_RE.findall(text)) | set(HREF_RE.findall(text))
        for raw_target in targets:
            target = raw_target.strip().split("#", 1)[0]
            if not target or target.startswith(("http://", "https://", "mailto:")):
                continue
            resolved = (doc_path.parent / target).resolve()
            assert resolved.exists(), f"{doc_path.name} references missing path: {raw_target}"

        for m in CLI_LINE_RE.finditer(text):
            raw_args = m.group(1).strip()
            if not raw_args or raw_args.startswith("..."):
                continue
            try:
                tokens = shlex.split(raw_args)
            except ValueError:
                tokens = raw_args.split()
            if not tokens:
                continue
            cmd = tokens[0]
            assert cmd in subcommands, f"{doc_path.name} references unknown CLI subcommand: jlu-ppt {cmd}"
            allowed_flags = subcommands[cmd]
            for tok in tokens[1:]:
                if tok.startswith("-"):
                    flag = tok.split("=", 1)[0]
                    assert flag in allowed_flags, f"{doc_path.name} uses unknown flag {flag!r} on jlu-ppt {cmd}"

    assert "README.zh-CN.md" in en_readme.read_text(encoding="utf-8")
    assert "README.md" in zh_readme.read_text(encoding="utf-8")


def test_public_repo_hygiene_metadata_and_placeholders() -> None:
    default_meta = DeckMeta(title="Demo")
    assert default_meta.presenter in ALLOWED_PLACEHOLDER_PRESENTERS
    assert "XX" in default_meta.college

    manifest = json.loads((REPO_ROOT / "brand" / "jlu" / "manifest.json").read_text(encoding="utf-8"))
    assert "XX" in str(manifest.get("college", ""))
    assert manifest["assets"]["college_emblem"]["path"] == "college_emblem_placeholder.png"
    assert manifest["assets"]["college_wordmark"]["path"] == "college_wordmark_placeholder.png"

    for ex_yaml in sorted((REPO_ROOT / "examples").glob("*.yaml")):
        data = yaml.safe_load(ex_yaml.read_text(encoding="utf-8"))
        meta = data.get("meta") or {}
        presenter = str(meta.get("presenter", "")).strip()
        college = str(meta.get("college", "")).strip()
        assert presenter in ALLOWED_PLACEHOLDER_PRESENTERS, (
            f"{ex_yaml.name} must use a generic placeholder presenter, got {presenter!r}"
        )
        assert not college or "XX" in college, f"{ex_yaml.name} must use a generic placeholder college, got {college!r}"
        raw_yaml_text = ex_yaml.read_text(encoding="utf-8")
        assert "Nature" in raw_yaml_text and "GNoME" in raw_yaml_text, (
            f"{ex_yaml.name} must stay aligned with the public Nature 2023 showcase topic"
        )
        assert audit_deck_spec(load_deck_spec(ex_yaml)) == [], f"{ex_yaml.name} failed Gate 1"

    # Verify dual_loop image backend omits hardcoded domain arrow labels when not configured
    diagrams_src = (REPO_ROOT / "src" / "jlu_ppt" / "diagrams.py").read_text(encoding="utf-8")
    assert 'cfg.get("top_arrow_label", "")' in diagrams_src
    assert 'cfg.get("bottom_arrow_label", "")' in diagrams_src

    # Self-check: verify underscore-joined internal review symbols are caught by BANNED_PUBLIC_PATTERNS
    sample_internal = "def test_" + "review_" + "round1_" + "blocker1_demo():"
    assert any(pat.search(sample_internal) for _, pat in BANNED_PUBLIC_PATTERNS)

    text_exts = {".md", ".py", ".yaml", ".yml", ".toml", ".json", ".svg", ".txt"}
    skip_dirs = {".git", ".venv", "__pycache__", ".pytest_cache", "output"}

    for path in sorted(REPO_ROOT.rglob("*")):
        if not path.is_file():
            continue
        rel = path.relative_to(REPO_ROOT)
        if any(part in skip_dirs for part in rel.parts):
            continue
        suf = path.suffix.lower()
        if suf in text_exts:
            content = path.read_text(encoding="utf-8", errors="ignore")
            for label, pat in BANNED_PUBLIC_PATTERNS:
                m = pat.search(content)
                assert m is None, f"Disallowed {label} match ({m.group(0)!r}) in {rel}"
        elif suf in {".png", ".jpg", ".jpeg"}:
            with Image.open(path) as im:
                assert not im.getexif(), f"EXIF metadata present in {rel}"
                bad_info = [k for k in im.info if k.lower() in DISALLOWED_IMAGE_META_KEYS]
                assert not bad_info, f"Residual metadata keys {bad_info} in {rel}"
                png_text = getattr(im, "text", None)
                assert not png_text, f"Residual PNG text chunks {list(png_text)} in {rel}"
        elif suf == ".pptx":
            with ZipFile(path) as zf:
                if "docProps/core.xml" in zf.namelist():
                    root = ET.fromstring(zf.read("docProps/core.xml"))
                    creator = (root.findtext("dc:creator", "", CORE_NS) or "").strip()
                    last_mod = (root.findtext("cp:lastModifiedBy", "", CORE_NS) or "").strip()
                    assert not creator and not last_mod, (
                        f"Personal metadata in {rel} core.xml: "
                        f"creator={creator!r}, lastModifiedBy={last_mod!r}"
                    )
