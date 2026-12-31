"""Create the two temporary smoke-test fixtures in a directory chosen by the caller."""
from __future__ import annotations

import sys
from pathlib import Path

from test_engine import make_bad, make_clean


def main() -> None:
    work = Path(sys.argv[1]).resolve()
    work.mkdir(parents=True, exist_ok=True)
    make_bad(work / "bad.docx")
    make_clean(work / "clean.docx")


if __name__ == "__main__":
    main()
