"""Thin CLI wrapper to compile a declarative deck YAML with Gate 1/2/3 checks."""

from __future__ import annotations

import sys

from jlu_ppt.cli import main

if __name__ == "__main__":
    raise SystemExit(main(["build", *sys.argv[1:]]))
