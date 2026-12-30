"""Thin CLI wrapper to inspect an existing PPTX (masters, layouts, animations, fingerprints)."""

from __future__ import annotations

import sys

from jlu_ppt.cli import main

if __name__ == "__main__":
    raise SystemExit(main(["inspect", *sys.argv[1:]]))
