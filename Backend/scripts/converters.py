#!/usr/bin/env python3
"""High-fidelity PDF conversion helpers for DocGenius."""

import json
import os
import sys
import urllib.parse
import urllib.request


def pdf_to_word(input_pdf: str, output_docx: str) -> None:
    from pdf2docx import Converter

    cv = Converter(input_pdf)
    try:
        cv.convert(output_docx, start=0, end=None)
    finally:
        cv.close()


def pdf_to_excel(input_pdf: str, output_xlsx: str) -> None:
    import openpyxl
    import pdfplumber

    wb = openpyxl.Workbook()
    # Remove default sheet after creating page sheets
    default_ws = wb.active
    created = 0

    with pdfplumber.open(input_pdf) as pdf:
        for page_idx, page in enumerate(pdf.pages, start=1):
            tables = page.extract_tables() or []
            if tables:
                for t_idx, table in enumerate(tables, start=1):
                    title = f"Page {page_idx}" if len(tables) == 1 else f"P{page_idx}_T{t_idx}"
                    ws = wb.create_sheet(title=title[:31])
                    created += 1
                    for row in table:
                        ws.append([("" if c is None else str(c).strip()) for c in row])
            else:
                ws = wb.create_sheet(title=f"Page {page_idx}"[:31])
                created += 1
                # Group words by approximate line Y coordinate to preserve columns
                words = page.extract_words(keep_blank_chars=False, use_text_flow=False) or []
                if not words:
                    continue
                words.sort(key=lambda w: (round(w["top"] / 4), w["x0"]))
                lines = []
                current_y = None
                current_line = []
                for w in words:
                    y = w["top"]
                    if current_y is None or abs(y - current_y) <= 5:
                        current_line.append(w)
                        if current_y is None:
                            current_y = y
                    else:
                        lines.append(current_line)
                        current_line = [w]
                        current_y = y
                if current_line:
                    lines.append(current_line)

                for line in lines:
                    line.sort(key=lambda w: w["x0"])
                    cells = []
                    prev_x1 = None
                    buf = []
                    for w in line:
                        if prev_x1 is not None and (w["x0"] - prev_x1) > 18:
                            cells.append(" ".join(buf))
                            buf = [w["text"]]
                        else:
                            buf.append(w["text"])
                        prev_x1 = w["x1"]
                    if buf:
                        cells.append(" ".join(buf))
                    ws.append(cells)

    if created > 0 and default_ws in wb.worksheets:
        wb.remove(default_ws)
    wb.save(output_xlsx)


def compress_pdf(input_pdf: str, output_pdf: str) -> None:
    import fitz

    orig_size = os.path.getsize(input_pdf)
    doc = fitz.open(input_pdf)
    try:
        # Remove unused objects and compress all streams
        doc.save(
            output_pdf,
            garbage=4,
            deflate=True,
            deflate_images=True,
            deflate_fonts=True,
            clean=True,
        )
    finally:
        doc.close()

    # Never return a larger file than the input
    if os.path.exists(output_pdf) and os.path.getsize(output_pdf) >= orig_size:
        with open(input_pdf, "rb") as src, open(output_pdf, "wb") as dst:
            dst.write(src.read())


def _translate_text(text: str, from_code: str, to_code: str, cache: dict) -> str:
    stripped = text.strip()
    if len(stripped) <= 1 or stripped.isdigit():
        return text
    key = (from_code, to_code, stripped)
    if key in cache:
        return cache[key]
    if len(cache) >= 120:
        return text
    try:
        query = urllib.parse.urlencode({"q": stripped[:450], "langpair": f"{from_code}|{to_code}"})
        url = f"https://api.mymemory.translated.net/get?{query}"
        req = urllib.request.Request(url, headers={"User-Agent": "DocGenius/1.0"})
        with urllib.request.urlopen(req, timeout=5) as resp:
            if resp.status == 200:
                data = json.loads(resp.read().decode("utf-8", errors="ignore"))
                translated = (data.get("responseData") or {}).get("translatedText")
                if translated and translated.strip():
                    cache[key] = translated.strip()
                    return cache[key]
    except Exception:
        pass
    cache[key] = stripped
    return stripped


def _int_to_rgb(color_int: int) -> tuple:
    r = ((color_int >> 16) & 255) / 255.0
    g = ((color_int >> 8) & 255) / 255.0
    b = (color_int & 255) / 255.0
    return (r, g, b)


def translate_pdf(input_pdf: str, output_pdf: str, from_code: str, to_code: str) -> None:
    import fitz

    cache = {}
    doc = fitz.open(input_pdf)
    try:
        for page in doc:
            text_dict = page.get_text("dict")
            replacements = []

            for block in text_dict.get("blocks", []):
                if block.get("type") != 0:
                    continue
                lines = block.get("lines", [])
                for line in lines:
                    spans = line.get("spans", [])
                    if not spans:
                        continue
                    full_text = "".join(s.get("text", "") for s in spans).strip()
                    if not full_text or len(full_text) <= 1:
                        continue
                    # Skip pure numbers/punctuation
                    if not any(ch.isalpha() for ch in full_text):
                        continue

                    bbox = fitz.Rect(line["bbox"])
                    first_span = spans[0]
                    font_size = max(5.0, float(first_span.get("size", 10.0)))
                    color = _int_to_rgb(int(first_span.get("color", 0)))
                    translated = _translate_text(full_text, from_code, to_code, cache)
                    if translated != full_text:
                        replacements.append((bbox, translated, font_size, color))

            # Redact original text without touching background graphics/images
            for bbox, _, _, _ in replacements:
                page.add_redact_annot(bbox, fill=None)
            if replacements:
                page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE, graphics=fitz.PDF_REDACT_LINE_ART_NONE)

            # Insert translated text at original locations, shrinking font if needed
            for bbox, translated, font_size, color in replacements:
                target_rect = fitz.Rect(bbox.x0, bbox.y0 - 1, max(bbox.x1 + 40, bbox.x0 + 60), bbox.y1 + font_size * 0.8)
                size = font_size
                while size >= 5.0:
                    rc = page.insert_textbox(
                        target_rect,
                        translated,
                        fontsize=size,
                        fontname="helv",
                        color=color,
                        align=fitz.TEXT_ALIGN_LEFT,
                    )
                    if rc >= 0:
                        break
                    size -= 1.0
                if size < 5.0:
                    page.insert_text((bbox.x0, bbox.y1 - 1), translated, fontsize=5.0, fontname="helv", color=color)

        doc.save(output_pdf, garbage=3, deflate=True)
    finally:
        doc.close()


def main() -> int:
    if len(sys.argv) < 2:
        print("Usage: converters.py <command> ...", file=sys.stderr)
        return 1

    cmd = sys.argv[1]
    try:
        if cmd == "pdf-to-word" and len(sys.argv) == 4:
            pdf_to_word(sys.argv[2], sys.argv[3])
        elif cmd == "pdf-to-excel" and len(sys.argv) == 4:
            pdf_to_excel(sys.argv[2], sys.argv[3])
        elif cmd == "compress-pdf" and len(sys.argv) == 4:
            compress_pdf(sys.argv[2], sys.argv[3])
        elif cmd == "translate-pdf" and len(sys.argv) == 6:
            translate_pdf(sys.argv[2], sys.argv[3], sys.argv[4], sys.argv[5])
        else:
            print(f"Invalid command or args: {sys.argv[1:]}", file=sys.stderr)
            return 1
        return 0
    except Exception as exc:
        print(f"Conversion error ({cmd}): {exc}", file=sys.stderr)
        import traceback
        traceback.print_exc(file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
