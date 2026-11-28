#!/usr/bin/env python3
"""allin: summary HTML -> procedure Excel (one sheet), in the order of the HTML.

Usage (run inside the Copilot sandbox, once):
  python3 html2xlsx.py <summary.html> [<out.xlsx>]

- Walks <body> in document order and appends rows: h1-h4 bold (size by level), p wrapped,
  li with "・" or a number, dt bold / dd indented, pre in a monospace font, table as cells with borders,
  img (data URI) decoded and placed in column B with rows left free for its height, figcaption small.
- The table of contents (.mb-toc), script, style, head and svg are not copied.
- No gridlines, white sheet, column A is a margin, column B is the text width.
- At the end the number of <img> in the HTML and the number of images placed on the sheet are compared.
  Mismatch -> ALLIN-X-FAIL. Match -> ALLIN-X-DONE {"outputs":[<out>.b64.txt],"xlsx":{name,bytes,sha256},"figures":n,"images":n}.
- The workbook is also written as Base64 text (<out>.b64.txt); that text file is the one to attach for download.
- If openpyxl or Pillow cannot be imported: ALLIN-X-FAIL {"reason":"import"} (no other way is tried).
Only the standard library, openpyxl and Pillow are used. No network, no pip.
"""
from __future__ import annotations

import base64
import hashlib
import html.parser
import io
import json
import math
import os
import re
import sys

OUT_DIR = "/mnt/user-data/outputs"
COL_B_CHARS = 95          # width of column B in Excel character units
COL_B_PX = 680            # usable pixel width of column B for pictures
ROW_PX = 20               # default row height in pixels (15 pt)
FONT = "Meiryo UI"
MONO = "Consolas"


def fail(reason, **extra):
    d = {"reason": reason}
    d.update(extra)
    print("ALLIN-X-FAIL " + json.dumps(d, ensure_ascii=True))
    sys.exit(1)


try:
    import openpyxl
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from PIL import Image as PILImage
except Exception as e:  # noqa: BLE001
    fail("import", detail=type(e).__name__)


SKIP_TAGS = {"script", "style", "head", "svg", "template", "noscript"}
BLOCK_TAGS = {"p", "div", "section", "article", "header", "footer", "main", "blockquote", "figure", "figcaption",
              "ul", "ol", "li", "dl", "dt", "dd", "table", "tr", "pre", "h1", "h2", "h3", "h4", "h5", "h6", "nav",
              "aside", "details", "summary", "hr", "body", "html"}


class Collector(html.parser.HTMLParser):
    """Turns the HTML into a flat list of blocks in document order."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.blocks = []       # dicts: {kind, text, level, ...}
        self.buf = []
        self.style = None      # kind of the block the buffer belongs to
        self.skip = 0          # depth inside skipped elements
        self.skip_stack = []
        self.lists = []        # stack of [kind, counter]
        self.table = None      # list of rows (list of (text, is_header))
        self.row = None
        self.cell = None
        self.pre = 0
        self.img_total = 0

    # -- helpers
    def flush(self):
        text = "".join(self.buf)
        self.buf = []
        if self.pre:
            text = text.strip("\n")
        else:
            text = re.sub(r"\s+", " ", text).strip()
        if not text:
            return
        kind = self.style or "p"
        b = {"kind": kind, "text": text}
        if kind == "li":
            depth = max(1, len(self.lists))
            lk = self.lists[-1] if self.lists else ["ul", 0]
            b["depth"] = depth
            b["bullet"] = f"{lk[1]}." if lk[0] == "ol" else "・"
        self.blocks.append(b)

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        cls = (a.get("class") or "").split()
        if self.skip:
            if tag not in ("img", "br", "meta", "link", "input"):
                self.skip_stack.append(tag)
            if tag == "img":
                self.img_total += 1
            return
        if tag in SKIP_TAGS or (tag == "nav" and "mb-toc" in cls) or "mb-toc" in cls:
            self.flush()
            self.skip = 1
            self.skip_stack = [tag]
            return
        if tag == "img":
            self.img_total += 1
            self.flush()
            self.blocks.append({"kind": "img", "src": a.get("src") or "", "alt": a.get("alt") or ""})
            return
        if tag == "br":
            self.buf.append("\n" if self.pre else " ")
            return
        if self.table is not None:
            if tag == "tr":
                self.row = []
            elif tag in ("td", "th"):
                self.cell = [[], tag == "th"]
            return
        if tag in BLOCK_TAGS:
            self.flush()
        if tag in ("h1", "h2", "h3", "h4", "h5", "h6"):
            self.style = tag if tag in ("h1", "h2", "h3") else "h4"
        elif tag in ("ul", "ol"):
            self.lists.append([tag, 0])
        elif tag == "li":
            if self.lists:
                self.lists[-1][1] += 1
            self.style = "li"
        elif tag == "dt":
            self.style = "dt"
        elif tag == "dd":
            self.style = "dd"
        elif tag == "figcaption":
            self.style = "caption"
        elif tag == "pre":
            self.pre += 1
            self.style = "pre"
        elif tag == "table":
            self.table = []
        elif tag in ("p", "div", "blockquote", "section", "header", "footer", "main", "figure", "aside"):
            if self.style not in ("li", "dd"):
                self.style = "p"

    def handle_endtag(self, tag):
        if self.skip:
            if self.skip_stack and self.skip_stack[-1] == tag:
                self.skip_stack.pop()
            elif tag in self.skip_stack:
                while self.skip_stack and self.skip_stack.pop() != tag:
                    pass
            if not self.skip_stack:
                self.skip = 0
            return
        if self.table is not None:
            if tag in ("td", "th") and self.cell is not None and self.row is not None:
                self.row.append((re.sub(r"\s+", " ", "".join(self.cell[0])).strip(), self.cell[1]))
                self.cell = None
            elif tag == "tr" and self.row is not None:
                if self.row:
                    self.table.append(self.row)
                self.row = None
            elif tag == "table":
                self.blocks.append({"kind": "table", "rows": self.table})
                self.table = None
            return
        if tag in BLOCK_TAGS:
            self.flush()
        if tag in ("ul", "ol") and self.lists:
            self.lists.pop()
        if tag == "pre" and self.pre:
            self.pre -= 1
        if tag in ("h1", "h2", "h3", "h4", "h5", "h6", "li", "dt", "dd", "figcaption", "pre", "p"):
            self.style = "li" if (self.lists and tag not in ("ul", "ol", "li")) else None

    def handle_data(self, data):
        if self.skip:
            return
        if self.table is not None:
            if self.cell is not None:
                self.cell[0].append(data)
            return
        self.buf.append(data)

    def close(self):
        super().close()
        self.flush()


def decode_image(src):
    m = re.match(r"data:image/[a-zA-Z0-9.+-]+;base64,(.*)$", src.strip(), re.S)
    if not m:
        return None
    raw = base64.b64decode(re.sub(r"\s+", "", m.group(1)))
    im = PILImage.open(io.BytesIO(raw))
    im.load()
    return im, raw


def text_rows(text, chars):
    """Estimated number of wrapped lines (East Asian characters count double)."""
    n = 0
    for line in text.split("\n"):
        w = sum(2 if ord(ch) > 0x2E7F else 1 for ch in line)
        n += max(1, math.ceil(w / max(10.0, chars * 0.95)))
    return n


def build(blocks, out_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "まとめ"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = COL_B_CHARS
    for col in "CDEFGH":
        ws.column_dimensions[col].width = 24
    white = PatternFill("solid", fgColor="FFFFFF")
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    sizes = {"h1": 18, "h2": 14, "h3": 12, "h4": 11}
    r = 2
    placed = 0

    def put(text, font, indent=0, gap_before=0):
        nonlocal r
        r += gap_before
        c = ws.cell(row=r, column=2, value=text)
        c.font = font
        c.alignment = Alignment(wrap_text=True, vertical="top", indent=indent)
        lines = text_rows(text, COL_B_CHARS - indent * 2)
        if lines > 1:
            ws.row_dimensions[r].height = 15 * lines * (font.sz or 11) / 11
        elif font.sz and font.sz > 11:
            ws.row_dimensions[r].height = font.sz * 1.6
        r += 1

    for b in blocks:
        k = b["kind"]
        if k in sizes:
            put(b["text"], Font(name=FONT, bold=True, size=sizes[k]), gap_before=1 if r > 2 else 0)
        elif k == "p":
            put(b["text"], Font(name=FONT, size=11))
        elif k == "li":
            put(f'{b["bullet"]} {b["text"]}', Font(name=FONT, size=11), indent=b.get("depth", 1))
        elif k == "dt":
            put(b["text"], Font(name=FONT, size=11, bold=True))
        elif k == "dd":
            put(b["text"], Font(name=FONT, size=11), indent=2)
        elif k == "pre":
            put(b["text"], Font(name=MONO, size=10), indent=1)
        elif k == "caption":
            put(b["text"], Font(name=FONT, size=9, color="555555"))
        elif k == "table":
            for row in b["rows"]:
                for j, (t, head) in enumerate(row):
                    c = ws.cell(row=r, column=2 + j, value=t)
                    c.font = Font(name=FONT, size=10, bold=head)
                    c.alignment = Alignment(wrap_text=True, vertical="top")
                    c.border = border
                width = COL_B_CHARS if len(row) == 1 else 24
                lines = max(text_rows(t, width) for t, _ in row) if row else 1
                ws.row_dimensions[r].height = 15 * max(1, lines)
                r += 1
            r += 1
        elif k == "img":
            got = decode_image(b["src"])
            if got is None:
                continue
            im, raw = got
            w, h = im.size
            scale = min(1.0, COL_B_PX / float(w))
            pw, ph = max(1, int(w * scale)), max(1, int(h * scale))
            if (im.format or "").upper() in ("JPEG", "PNG"):
                buf = io.BytesIO(raw)  # keep the embedded bytes as they are (no re-encode)
            else:
                buf = io.BytesIO()
                (im.convert("RGB") if im.mode not in ("RGB", "L") else im).save(buf, format="PNG")
                buf.seek(0)
            xi = XLImage(buf)
            xi.width, xi.height = pw, ph
            ws.add_image(xi, f"B{r}")
            placed += 1
            r += int(math.ceil(ph / ROW_PX)) + 1
    # white background for the used area (gridlines are already off; this keeps it a white document)
    for row in ws.iter_rows(min_row=1, max_row=r + 2, min_col=1, max_col=8):
        for c in row:
            if c.fill is None or c.fill.fgColor is None or c.fill.fill_type is None:
                c.fill = white
    ws.page_setup.fitToWidth = 1
    wb.save(out_path)
    return placed


def main():
    a = sys.argv[1:]
    if not a:
        print(__doc__)
        return
    src = a[0]
    if os.path.isdir(os.path.dirname(OUT_DIR)):
        os.makedirs(OUT_DIR, exist_ok=True)
    out = a[1] if len(a) > 1 else os.path.join(OUT_DIR if os.path.isdir(OUT_DIR) else os.getcwd(), "procedure.xlsx")
    try:
        with open(src, encoding="utf-8") as f:
            doc = f.read()
    except OSError as e:
        fail("read_html", detail=str(e)[:120])
    col = Collector()
    col.feed(doc)
    col.close()
    try:
        placed = build(col.blocks, out)
    except Exception as e:  # noqa: BLE001
        fail("build", detail=(type(e).__name__ + ": " + str(e))[:160])
    figures = col.img_total
    if placed != figures:
        fail("image_count", figures=figures, images=placed)
    with open(out, "rb") as f:
        data = f.read()
    # The chat service rewrites docProps/core.xml of Office files on download (creator "M365 Copilot",
    # timestamps; measured 2026-11-27), so the .xlsx itself never arrives byte for byte. Text files arrive
    # unchanged, so the workbook is handed over as Base64 text and its own size and SHA-256 are declared too.
    b64 = out + ".b64.txt"
    with open(b64, "w", encoding="ascii", newline="") as f:
        f.write(base64.b64encode(data).decode("ascii"))
    with open(b64, "rb") as f:
        tdata = f.read()
    marker = {"outputs": [{"name": os.path.basename(b64), "bytes": len(tdata), "sha256": hashlib.sha256(tdata).hexdigest()}],
              "xlsx": {"name": os.path.basename(out), "bytes": len(data), "sha256": hashlib.sha256(data).hexdigest()},
              "figures": figures, "images": placed}
    print("ALLIN-X-DONE " + json.dumps(marker, ensure_ascii=True))


if __name__ == "__main__":
    main()
