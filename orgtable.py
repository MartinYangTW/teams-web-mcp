"""Convert a table between CSV and Markdown (GitHub pipe table), both ways.

    python3 orgtable.py csv2md in.csv  [out.md]     (stdout if no out)
    python3 orgtable.py md2csv in.md   [out.csv]
    python3 orgtable.py md2csv - < in.md            (use - for stdin/stdout)

Standard library only. CSV is written as UTF-8 with a BOM so Excel opens Chinese text
correctly; reading accepts with or without the BOM. Cells with `|` are escaped as `\\|`
in Markdown and unescaped on the way back. Newlines inside a cell become `<br>` in
Markdown and are restored from `<br>` when converting back.
"""
from __future__ import annotations

import csv
import io
import re
import sys


def read_csv(text: str) -> tuple[list[str], list[list[str]]]:
    rows = list(csv.reader(io.StringIO(text.lstrip("\ufeff"), newline="")))
    rows = [r for r in rows if any(c.strip() for c in r)]
    if not rows:
        raise ValueError("CSV has no rows")
    header, body = rows[0], rows[1:]
    width = len(header)
    return header, [(r + [""] * width)[:width] for r in body]


def _md_cell(s: str) -> str:
    return s.replace("|", "\\|").replace("\r\n", "\n").replace("\n", "<br>")


def to_md(header: list[str], body: list[list[str]]) -> str:
    def line(cells: list[str]) -> str:
        return "| " + " | ".join(_md_cell(c) for c in cells) + " |"

    out = [line(header), "| " + " | ".join("---" for _ in header) + " |"]
    out += [line(r) for r in body]
    return "\n".join(out) + "\n"


_SPLIT = re.compile(r"(?<!\\)\|")


def _unmd(s: str) -> str:
    s = s.replace("<br>", "\n")
    return s.replace("\\|", "|")


def read_md(text: str) -> tuple[list[str], list[list[str]]]:
    lines = [ln.strip() for ln in text.lstrip("\ufeff").splitlines() if ln.strip()]
    if len(lines) < 2:
        raise ValueError("Markdown table needs a header and a separator line")
    if not re.fullmatch(r"\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)*\|?", lines[1]):
        raise ValueError("second line must be the separator row (| --- | --- |)")

    def cells(ln: str) -> list[str]:
        if ln.startswith("|"):
            ln = ln[1:]
        if ln.endswith("|") and not ln.endswith("\\|"):
            ln = ln[:-1]
        return [_unmd(c.strip()) for c in _SPLIT.split(ln)]

    header = cells(lines[0])
    width = len(header)
    body = []
    for ln in lines[2:]:
        r = cells(ln)
        body.append((r + [""] * width)[:width])
    return header, body


def to_csv(header: list[str], body: list[list[str]]) -> str:
    buf = io.StringIO()
    w = csv.writer(buf, lineterminator="\n")
    w.writerow(header)
    w.writerows(body)
    return buf.getvalue()


def _read_in(path: str) -> str:
    if path == "-":
        return sys.stdin.buffer.read().decode("utf-8-sig")
    with open(path, encoding="utf-8-sig", newline="") as f:
        return f.read()


def _write_out(path: str | None, text: str, bom: bool) -> None:
    if path is None or path == "-":
        sys.stdout.write(text)
        return
    with open(path, "w", encoding="utf-8-sig" if bom else "utf-8", newline="") as f:
        f.write(text)


def main(argv: list[str]) -> int:
    if len(argv) not in (2, 3) or argv[0] not in ("csv2md", "md2csv"):
        print(__doc__, file=sys.stderr)
        return 2
    cmd, src = argv[0], argv[1]
    dst = argv[2] if len(argv) == 3 else None
    text = _read_in(src)
    if cmd == "csv2md":
        header, body = read_csv(text)
        _write_out(dst, to_md(header, body), bom=False)
    else:
        header, body = read_md(text)
        _write_out(dst, to_csv(header, body), bom=True)
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main(sys.argv[1:]))
    except (ValueError, OSError) as e:
        print(f"orgtable: {e}", file=sys.stderr)
        raise SystemExit(1)
