"""Thin CLI wrapper to audit a PPTX (or diff two PPTX decks when --diff is passed)."""

from __future__ import annotations

import sys

from jlu_ppt.cli import main

if __name__ == "__main__":
    args = sys.argv[1:]
    if args and args[0] == "--diff":
        raise SystemExit(main(["diff", *args[1:]]))
    raise SystemExit(main(["qa", *args]))
