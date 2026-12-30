"""Thin CLI wrapper to export slide PNGs, contact sheets, and optional PDF via local WPS COM."""

from __future__ import annotations

import sys

from jlu_ppt.cli import main

if __name__ == "__main__":
    raise SystemExit(main(["render", *sys.argv[1:]]))
