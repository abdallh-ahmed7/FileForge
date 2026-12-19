"""Conversion dispatcher: routes every (source, target) pair to a working engine."""
from __future__ import annotations

import csv
import html as html_mod
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tarfile
import zipfile
from pathlib import Path

from . import config, kinds, office


class ConversionError(RuntimeError):
    """Human friendly conversion failure."""


# ------------------------------------------------------------------ helpers --

def _unique(path: Path) -> Path:
    if not path.exists():
        return path
    stem, ext = path.stem, path.suffix
    i = 2
    while True:
        cand = path.with_name(f"{stem}-{i}{ext}")
        if not cand.exists():
            return cand
        i += 1


def _run(cmd, timeout=600):
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout,
                          errors="replace")
    return proc


def _office_convert(src: Path, dst_ext: str, out_dir: Path) -> Path:
    """Try LibreOffice, then MS Office COM, then explain what is missing."""
    errors = []
    if config.find_soffice():
        try:
            return office.soffice_convert(src, dst_ext, out_dir)
        except Exception as exc:
            errors.append(str(exc))
    if sys.platform.startswith("win") and dst_ext in ("pdf", "docx", "xlsx", "pptx", "txt", "csv", "rtf", "odt"):
        try:
            return office.com_convert(src, dst_ext, out_dir)
        except Exception as exc:
            errors.append(str(exc))
    if errors:
        # An engine is installed but refused this file: report what it said rather
        # than telling the user to install software they already have.
        raise ConversionError(errors[-1])
    raise ConversionError(
        "هذه الصيغة تحتاج LibreOffice (مجاني) أو Microsoft Office على الجهاز. "
        "ثبّت LibreOffice من libreoffice.org ثم أعد المحاولة."
    )


def _office_convert_soft(src: Path, dst_ext: str, out_dir: Path, warn=None) -> Path | None:
    """Office conversion that degrades to a pure-Python rendering instead of failing."""
    try:
        return _office_convert(src, dst_ext, out_dir)
    except ConversionError as exc:
        first_error = str(exc)
    src_ext = src.suffix.lower().lstrip(".")
    simplified_note = "تم التحويل بمحرّك مبسّط (بدون تنسيق LibreOffice الكامل) — التنسيق الأساسي محفوظ فقط."
    try:
        if dst_ext == "pdf" and src_ext == "docx":
            out = text_to_pdf(docx_to_text(src, out_dir)[0], out_dir)[0]
        elif dst_ext == "pdf" and src_ext == "txt":
            out = text_to_pdf(src, out_dir)[0]
        elif dst_ext == "pdf" and src_ext in ("pptx", "ppt", "odp"):
            out = _slides_pdf(src, out_dir)
        elif dst_ext == "pdf" and src_ext in ("xlsx", "xls", "ods"):
            out = csv_to_pdf(xlsx_to_csv(src, out_dir)[0], out_dir)[0]
        elif dst_ext == "html" and src_ext == "docx":
            out = docx_to_html(src, out_dir)[0]
        else:
            out = None
        if out is not None:
            if warn:
                warn(simplified_note)
            return out
    except Exception:
        pass
    # Nothing worked: surface the real engine error, not a guess about what is missing.
    raise ConversionError(first_error)


def docx_to_html(src: Path, out_dir: Path) -> list[Path]:
    import docx as docxlib

    d = docxlib.Document(str(src))
    parts = []
    for p in d.paragraphs:
        style = (p.style.name or "").lower()
        txt = html_mod.escape(p.text)
        if not txt.strip():
            parts.append("<p>&nbsp;</p>")
        elif style.startswith("heading"):
            lvl = "".join(ch for ch in style if ch.isdigit()) or "1"
            lvl = str(min(int(lvl or 1), 6))
            parts.append(f"<h{lvl}>{txt}</h{lvl}>")
        elif style.startswith("list"):
            parts.append(f"<li>{txt}</li>")
        else:
            parts.append(f"<p>{txt}</p>")
    for table in d.tables:
        rows = "".join(
            "<tr>" + "".join(f"<td>{html_mod.escape(c.text)}</td>" for c in r.cells) + "</tr>"
            for r in table.rows)
        parts.append(f"<table border='1' cellspacing='0' cellpadding='6'>{rows}</table>")
    out = _unique(out_dir / (src.stem + ".html"))
    out.write_text("<!doctype html><html><head><meta charset='utf-8'>"
                   f"<title>{html_mod.escape(src.stem)}</title><style>body{{font-family:system-ui;"
                   "max-width:820px;margin:2rem auto;padding:0 1rem;line-height:1.7}"
                   "table{border-collapse:collapse}</style></head><body>"
                   + "\n".join(parts) + "</body></html>", encoding="utf-8")
    return [out]


def _slides_pdf(src: Path, out_dir: Path) -> Path:
    from reportlab.lib.pagesizes import landscape, A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer

    from pptx import Presentation

    prs = Presentation(str(src))
    font, bold = _register_fonts()
    title_style = ParagraphStyle("t", fontName=bold, fontSize=26, leading=34)
    body_style = ParagraphStyle("b", fontName=font, fontSize=15, leading=24)
    out = _unique(out_dir / (src.stem + ".pdf"))
    doc = SimpleDocTemplate(str(out), pagesize=landscape(A4), leftMargin=2 * cm,
                            rightMargin=2 * cm, topMargin=2 * cm, bottomMargin=2 * cm)
    flow = []
    for i, slide in enumerate(prs.slides, 1):
        texts = []
        for shape in slide.shapes:
            if shape.has_text_frame and shape.text_frame.text.strip():
                texts.append(shape.text_frame.text.strip())
        if texts:
            flow.append(Paragraph(html_mod.escape(_shape(texts[0])), title_style))
            for chunk in texts[1:]:
                flow.append(Spacer(1, 10))
                flow.append(Paragraph(html_mod.escape(_shape(chunk)).replace("\n", "<br/>"), body_style))
        else:
            flow.append(Paragraph(f"Slide {i}", title_style))
        flow.append(Spacer(1, 30))
    doc.build(flow)
    return out


# --------------------------------------------------------------------- pdf ---

def _fitz():
    try:
        import pymupdf as fitz  # type: ignore
        return fitz
    except Exception:
        import fitz  # type: ignore
        return fitz


def pdf_to_docx(src: Path, out_dir: Path, progress=None) -> list[Path]:
    """Best quality with pdf2docx when present, otherwise an in-house reconstruction."""
    dst = _unique(out_dir / (src.stem + ".docx"))
    if progress:
        progress("استخراج النص والتنسيق من PDF…")
    try:
        from pdf2docx import Converter  # type: ignore

        cv = Converter(str(src))
        try:
            cv.convert(str(dst))
        finally:
            try:
                cv.close()
            except Exception:
                pass
        if dst.exists() and dst.stat().st_size > 0:
            return [dst]
    except ImportError:
        pass
    except Exception:
        pass
    return [_pdf_to_docx_rebuild(src, dst, progress)]


def _pdf_to_docx_rebuild(src: Path, dst: Path, progress=None) -> Path:
    """Rebuild a Word file from PDF layout: paragraphs, heading sizes, page breaks."""
    import docx as docxlib
    from docx.shared import Pt

    fitz = _fitz()
    pdf = fitz.open(str(src))
    out = docxlib.Document()
    total_chars = 0
    for page_index, page in enumerate(pdf):
        if progress:
            progress(f"تحويل الصفحة {page_index + 1} من {len(pdf)}…")
        data = page.get_text("dict")
        total_chars += len(page.get_text("text").strip())
        for block in data.get("blocks", []):
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                text = "".join(span.get("text", "") for span in line.get("spans", [])).strip()
                if not text:
                    continue
                size = max((span.get("size", 11) for span in line.get("spans", [])), default=11)
                paragraph = out.add_paragraph()
                run = paragraph.add_run(text)
                run.font.size = Pt(min(max(round(size * 0.78, 1), 8), 34))
                if size >= 20:
                    paragraph.style = out.styles["Heading 1"]
                elif size >= 15:
                    paragraph.style = out.styles["Heading 2"]
        if page_index < len(pdf) - 1:
            out.add_page_break()
    if total_chars < 40:
        # likely a scanned PDF: embed each page as a picture so the document is still usable
        out = docxlib.Document()
        for page in pdf:
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
            tmp = dst.parent / f".page-{page.number}.png"
            pix.save(str(tmp))
            out.add_picture(str(tmp), width=docxlib.shared.Inches(6.3))
            tmp.unlink(missing_ok=True)
            if page.number < len(pdf) - 1:
                out.add_page_break()
    pdf.close()
    out.save(str(dst))
    return dst


def pdf_to_text(src: Path, out_dir: Path, progress=None) -> list[Path]:
    fitz = _fitz()
    doc = fitz.open(str(src))
    parts = []
    for i, page in enumerate(doc):
        parts.append(f"\n\n===== صفحة {i + 1} =====\n\n" + page.get_text("text"))
    doc.close()
    dst = _unique(out_dir / (src.stem + ".txt"))
    dst.write_text("".join(parts), encoding="utf-8")
    return [dst]


def pdf_to_html(src: Path, out_dir: Path, progress=None) -> list[Path]:
    fitz = _fitz()
    doc = fitz.open(str(src))
    chunks = []
    for page in doc:
        chunks.append(page.get_text("html"))
    doc.close()
    body = "\n<hr style='page-break-after:always'>\n".join(chunks)
    dst = _unique(out_dir / (src.stem + ".html"))
    dst.write_text(
        "<!doctype html><html><head><meta charset='utf-8'>"
        f"<title>{html_mod.escape(src.stem)}</title></head><body>{body}</body></html>",
        encoding="utf-8",
    )
    return [dst]


def pdf_to_images(src: Path, dst_ext: str, out_dir: Path, progress=None) -> list[Path]:
    fitz = _fitz()
    doc = fitz.open(str(src))
    zoom = 150 / 72.0
    mat = fitz.Matrix(zoom, zoom)
    outs: list[Path] = []
    total = len(doc)
    for i, page in enumerate(doc):
        if progress:
            progress(f"تحويل الصفحة {i + 1} من {total}…")
        pix = page.get_pixmap(matrix=mat, alpha=False)
        suffix = "jpg" if dst_ext in ("jpg", "jpeg") else dst_ext
        name = f"{src.stem}-{i + 1}.{suffix}" if total > 1 else f"{src.stem}.{suffix}"
        out = _unique(out_dir / name)
        if suffix in ("tif", "tiff"):
            # PyMuPDF writes png/jpg/ps only; hand TIFF to Pillow.
            tmp_png = _unique(out_dir / (out.stem + ".png"))
            pix.save(str(tmp_png))
            Image = _pil()
            with Image.open(tmp_png) as im:
                im.save(out, "TIFF")
            tmp_png.unlink(missing_ok=True)
        else:
            pix.save(str(out))
        outs.append(out)
    doc.close()
    if not outs:
        raise ConversionError("ملف PDF فارغ.")
    return outs


# ------------------------------------------------------------------ images ---

def _pil():
    from PIL import Image
    return Image


def image_convert(src: Path, dst_ext: str, out_dir: Path, progress=None) -> list[Path]:
    Image = _pil()
    suffix = "jpg" if dst_ext == "jpeg" else dst_ext
    out = _unique(out_dir / (src.stem + "." + suffix))
    with Image.open(src) as im:
        if getattr(im, "n_frames", 1) > 1 and suffix == "gif":
            im.seek(0)
            im.save(out, save_all=True, append_images=[
                _frame(im, i) for i in range(1, im.n_frames)  # type: ignore[attr-defined]
            ], loop=0)
            return [out]
        im = im.convert("RGBA") if im.mode in ("P", "LA", "RGBA") else im
        if suffix in ("jpg", "bmp"):
            if im.mode in ("RGBA", "LA"):
                bg = Image.new("RGB", im.size, (255, 255, 255))
                bg.paste(im, mask=im.split()[-1])
                im = bg
            else:
                im = im.convert("RGB")
        if suffix == "ico":
            im.save(out, sizes=[(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
        elif suffix == "webp":
            im.save(out, "WEBP", quality=92, method=5)
        elif suffix in ("tif", "tiff"):
            im.save(out, "TIFF")
        else:
            im.save(out)
    return [out]


def _frame(im, idx):
    im.seek(idx)
    return im.copy()


def images_to_pdf(src: Path, out_dir: Path, progress=None) -> list[Path]:
    out = _unique(out_dir / (src.stem + ".pdf"))
    try:
        import img2pdf

        if src.suffix.lower() in (".jpg", ".jpeg", ".png", ".tif", ".tiff"):
            with open(out, "wb") as fh:
                fh.write(img2pdf.convert(str(src)))
            return [out]
    except Exception:
        pass
    Image = _pil()
    with Image.open(src) as im:
        if im.mode in ("RGBA", "LA", "P"):
            im = im.convert("RGB")
        im.save(out, "PDF", resolution=150.0)
    return [out]


def svg_to_image(src: Path, dst_ext: str, out_dir: Path, progress=None) -> list[Path]:
    out = _unique(out_dir / (src.stem + "." + dst_ext))
    if dst_ext == "pdf":
        out_img = _unique(out_dir / (src.stem + ".png"))
        svg_to_image(src, "png", out_dir)
        return images_to_pdf(out_img, out_dir)
    try:
        import cairosvg  # type: ignore

        cairosvg.svg2png(url=str(src), write_to=str(out))
        return [out]
    except Exception:
        pass
    for tool, args in (
        ("rsvg-convert", ["-o", str(out), str(src)]),
        ("convert", [str(src), f"{dst_ext}:" + str(out)]),
    ):
        if shutil.which(tool):
            proc = _run([tool] + args, timeout=120)
            if out.exists() and out.stat().st_size:
                return [out]
    if config.find_soffice():
        try:
            return [p for p in [office.soffice_convert(src, dst_ext, out_dir)]]
        except Exception as exc:
            raise ConversionError(f"تعذّر تحويل ملف SVG: {exc}")
    raise ConversionError("تعذّر تحويل SVG على هذا الجهاز.")


# -------------------------------------------------------------------- text ---

_ARABIC = re.compile(r"[\u0600-\u06FF]")


def _shape(text: str) -> str:
    if not _ARABIC.search(text):
        return text
    try:
        import arabic_reshaper
        from bidi.algorithm import get_display

        return get_display(arabic_reshaper.reshape(text))
    except Exception:
        return text


def _font_paths():
    base = config.assets_dir()
    reg = base / "Amiri-Regular.ttf"
    bold = base / "Amiri-Bold.ttf"
    return (reg if reg.exists() else None, bold if bold.exists() else None)


def _register_fonts():
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    reg, bold = _font_paths()
    if reg:
        try:
            pdfmetrics.registerFont(TTFont("FFMain", str(reg)))
        except Exception:
            pass
    if bold:
        try:
            pdfmetrics.registerFont(TTFont("FFBold", str(bold)))
        except Exception:
            pass
    return ("FFMain" if reg else "Helvetica"), ("FFBold" if bold else "Helvetica-Bold")


def _md_lines(text: str):
    """Very small markdown reader -> (kind, text) tuples."""
    in_code = False
    for raw in text.splitlines():
        line = raw.rstrip()
        if line.strip().startswith("```"):
            in_code = not in_code
            continue
        if in_code:
            yield ("code", line)
            continue
        if not line.strip():
            yield ("blank", "")
            continue
        m = re.match(r"^(#{1,6})\s+(.*)$", line)
        if m:
            yield ("h" + str(len(m.group(1))), m.group(2))
            continue
        m = re.match(r"^\s*[-*+]\s+(.*)$", line)
        if m:
            yield ("li", m.group(1))
            continue
        m = re.match(r"^\s*\d+[.)]\s+(.*)$", line)
        if m:
            yield ("li", m.group(1))
            continue
        if line.strip().startswith(">"):
            yield ("quote", line.strip()[1:].strip())
            continue
        yield ("p", line)


def text_to_pdf(src: Path, out_dir: Path, progress=None, markdown: bool = False) -> list[Path]:
    from reportlab.lib.enums import TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.platypus import Paragraph, Preformatted, SimpleDocTemplate, Spacer

    raw = src.read_text(encoding="utf-8", errors="replace")
    rtl = len(_ARABIC.findall(raw)) > 20
    align = TA_RIGHT if rtl else TA_LEFT
    font, bold = _register_fonts()

    def esc(t: str) -> str:
        t = html_mod.escape(t)
        t = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", t)
        t = re.sub(r"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)", r"<i>\1</i>", t)
        t = re.sub(r"`(.+?)`", r"<font face='Courier'>\1</font>", t)
        return _shape(t) if rtl else t

    styles = {
        "body": ParagraphStyle("body", fontName=font, fontSize=12, leading=19, alignment=align,
                               spaceAfter=6, wordWrap="RTL" if rtl else None),
        "h1": ParagraphStyle("h1", fontName=bold, fontSize=22, leading=30, alignment=align, spaceAfter=12),
        "h2": ParagraphStyle("h2", fontName=bold, fontSize=18, leading=26, alignment=align, spaceAfter=9),
        "h3": ParagraphStyle("h3", fontName=bold, fontSize=15, leading=22, alignment=align, spaceAfter=7),
        "li": ParagraphStyle("li", fontName=font, fontSize=12, leading=19, alignment=align,
                             leftIndent=18, rightIndent=18 if rtl else 0, spaceAfter=4),
        "quote": ParagraphStyle("quote", fontName=font, fontSize=11, leading=18, alignment=align,
                                leftIndent=24, rightIndent=24, textColor="#444444"),
    }
    out = _unique(out_dir / (src.stem + ".pdf"))
    doc = SimpleDocTemplate(str(out), pagesize=A4, leftMargin=2.2 * cm, rightMargin=2.2 * cm,
                            topMargin=2 * cm, bottomMargin=2 * cm)
    flow = []
    for kind, line in _md_lines(raw):
        if kind == "blank":
            flow.append(Spacer(1, 6))
        elif kind == "code":
            flow.append(Preformatted(line, ParagraphStyle("code", fontName="Courier", fontSize=9, leading=12)))
        elif kind in ("h1", "h2", "h3"):
            flow.append(Paragraph(esc(line), styles[kind]))
        elif kind == "li":
            flow.append(Paragraph("• " + esc(line), styles["li"]))
        elif kind == "quote":
            flow.append(Paragraph(esc(line), styles["quote"]))
        else:
            flow.append(Paragraph(esc(line), styles["body"]))
    if not flow:
        flow = [Paragraph("(ملف فارغ)", styles["body"])]
    doc.build(flow)
    return [out]


def html_to_text(src: Path, out_dir: Path) -> list[Path]:
    from html.parser import HTMLParser

    class Stripper(HTMLParser):
        def __init__(self):
            super().__init__()
            self.parts = []
            self.skip = 0

        def handle_starttag(self, tag, attrs):
            if tag in ("script", "style"):
                self.skip += 1
            if tag in ("p", "br", "div", "li", "tr", "h1", "h2", "h3", "h4"):
                self.parts.append("\n")

        def handle_endtag(self, tag):
            if tag in ("script", "style") and self.skip:
                self.skip -= 1

        def handle_data(self, data):
            if not self.skip:
                self.parts.append(data)

    raw = src.read_text(encoding="utf-8", errors="replace")
    p = Stripper()
    p.feed(raw)
    text = re.sub(r"[ \t]+", " ", "".join(p.parts))
    text = re.sub(r"\n\s*\n\s*\n+", "\n\n", text).strip()
    out = _unique(out_dir / (src.stem + ".txt"))
    out.write_text(text, encoding="utf-8")
    return [out]


def html_to_pdf(src: Path, out_dir: Path, progress=None) -> list[Path]:
    if config.find_soffice():
        try:
            return [office.soffice_convert(src, "pdf", out_dir)]
        except Exception:
            pass
    txt = html_to_text(src, out_dir)[0]
    try:
        return text_to_pdf(txt, out_dir)
    finally:
        pass


def docx_to_text(src: Path, out_dir: Path) -> list[Path]:
    import docx

    d = docx.Document(str(src))
    lines = [p.text for p in d.paragraphs]
    for table in d.tables:
        for row in table.rows:
            lines.append(" | ".join(c.text.strip() for c in row.cells))
    out = _unique(out_dir / (src.stem + ".txt"))
    out.write_text("\n".join(lines), encoding="utf-8")
    return [out]


def docx_to_md(src: Path, out_dir: Path) -> list[Path]:
    import docx

    d = docx.Document(str(src))
    lines = []
    for p in d.paragraphs:
        style = (p.style.name or "").lower()
        if style.startswith("heading"):
            lvl = "".join(ch for ch in style if ch.isdigit()) or "1"
            lines.append("#" * min(int(lvl), 6) + " " + p.text)
        elif style.startswith("list"):
            lines.append("- " + p.text)
        else:
            lines.append(p.text)
    out = _unique(out_dir / (src.stem + ".md"))
    out.write_text("\n\n".join(lines), encoding="utf-8")
    return [out]


def txt_to_docx(src: Path, out_dir: Path) -> list[Path]:
    import docx

    d = docx.Document()
    for line in src.read_text(encoding="utf-8", errors="replace").splitlines():
        d.add_paragraph(line)
    out = _unique(out_dir / (src.stem + ".docx"))
    d.save(str(out))
    return [out]


def pptx_to_text(src: Path, out_dir: Path) -> list[Path]:
    from pptx import Presentation

    prs = Presentation(str(src))
    lines = []
    for i, slide in enumerate(prs.slides, 1):
        lines.append(f"\n===== شريحة {i} =====")
        for shape in slide.shapes:
            if shape.has_text_frame:
                txt = shape.text_frame.text.strip()
                if txt:
                    lines.append(txt)
    out = _unique(out_dir / (src.stem + ".txt"))
    out.write_text("\n".join(lines), encoding="utf-8")
    return [out]


# -------------------------------------------------------------- tabular -----

def _read_csv(path: Path):
    with path.open("r", encoding="utf-8-sig", errors="replace", newline="") as fh:
        try:
            dialect = csv.Sniffer().sniff(fh.read(4096))
            fh.seek(0)
        except Exception:
            dialect = csv.excel
        return list(csv.reader(fh, dialect))


def csv_to_xlsx(src: Path, out_dir: Path) -> list[Path]:
    from openpyxl import Workbook

    rows = _read_csv(src)
    wb = Workbook()
    ws = wb.active
    for row in rows:
        ws.append(row)
    for col in range(1, (max((len(r) for r in rows), default=1) or 1) + 1):
        letter = ws.cell(row=1, column=col).column_letter
        longest = max((len(str(r[col - 1])) for r in rows if len(r) >= col), default=8)
        ws.column_dimensions[letter].width = min(max(longest + 2, 9), 60)
    out = _unique(out_dir / (src.stem + ".xlsx"))
    wb.save(str(out))
    return [out]


def xlsx_to_csv(src: Path, out_dir: Path, delimiter: str = ",") -> list[Path]:
    from openpyxl import load_workbook

    wb = load_workbook(str(src), data_only=True, read_only=True)
    ws = wb[wb.sheetnames[0]]
    out = _unique(out_dir / (src.stem + ".csv"))
    with out.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh, delimiter=delimiter)
        for row in ws.iter_rows(values_only=True):
            writer.writerow(["" if c is None else c for c in row])
    wb.close()
    return [out]


def xlsx_to_json(src: Path, out_dir: Path) -> list[Path]:
    from openpyxl import load_workbook

    wb = load_workbook(str(src), data_only=True, read_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        data = []
    else:
        header = [str(c) if c is not None else f"col{i + 1}" for i, c in enumerate(rows[0])]
        data = [dict(zip(header, ["" if v is None else v for v in r])) for r in rows[1:]]
    out = _unique(out_dir / (src.stem + ".json"))
    out.write_text(json.dumps(data, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    return [out]


def xlsx_to_html(src: Path, out_dir: Path) -> list[Path]:
    from openpyxl import load_workbook

    wb = load_workbook(str(src), data_only=True, read_only=True)
    parts = []
    for name in wb.sheetnames:
        ws = wb[name]
        parts.append(f"<h2>{html_mod.escape(name)}</h2><table border='1' cellspacing='0' cellpadding='6'>")
        for row in ws.iter_rows(values_only=True):
            parts.append("<tr>" + "".join(
                f"<td>{html_mod.escape('' if c is None else str(c))}</td>" for c in row) + "</tr>")
        parts.append("</table>")
    wb.close()
    out = _unique(out_dir / (src.stem + ".html"))
    out.write_text("<!doctype html><html><head><meta charset='utf-8'><style>body{font-family:system-ui;}"
                   "table{border-collapse:collapse}</style></head><body>" + "".join(parts) + "</body></html>",
                   encoding="utf-8")
    return [out]


def csv_to_json(src: Path, out_dir: Path) -> list[Path]:
    rows = _read_csv(src)
    if not rows:
        data = []
    else:
        header = rows[0]
        data = [dict(zip(header, r + [""] * (len(header) - len(r)))) for r in rows[1:]]
    out = _unique(out_dir / (src.stem + ".json"))
    out.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return [out]


def json_to_csv(src: Path, out_dir: Path) -> list[Path]:
    data = json.loads(src.read_text(encoding="utf-8", errors="replace"))
    if isinstance(data, dict):
        data = data.get("data") if isinstance(data.get("data"), list) else [data]
    if not isinstance(data, list):
        data = [{"value": data}]
    keys: list[str] = []
    for item in data:
        if isinstance(item, dict):
            for k in item.keys():
                if k not in keys:
                    keys.append(str(k))
    out = _unique(out_dir / (src.stem + ".csv"))
    with out.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh)
        writer.writerow(keys or ["value"])
        for item in data:
            if isinstance(item, dict):
                writer.writerow([json.dumps(item.get(k), ensure_ascii=False)
                                 if isinstance(item.get(k), (dict, list)) else item.get(k, "") for k in keys])
            else:
                writer.writerow([item])
    return [out]


def json_to_xlsx(src: Path, out_dir: Path) -> list[Path]:
    csv_path = json_to_csv(src, out_dir)[0]
    try:
        return csv_to_xlsx(csv_path, out_dir)
    finally:
        try:
            csv_path.unlink()
        except Exception:
            pass


def json_to_yaml(src: Path, out_dir: Path) -> list[Path]:
    import yaml

    data = json.loads(src.read_text(encoding="utf-8", errors="replace"))
    out = _unique(out_dir / (src.stem + ".yaml"))
    out.write_text(yaml.safe_dump(data, allow_unicode=True, sort_keys=False), encoding="utf-8")
    return [out]


def yaml_to_json(src: Path, out_dir: Path) -> list[Path]:
    import yaml

    data = yaml.safe_load(src.read_text(encoding="utf-8", errors="replace"))
    out = _unique(out_dir / (src.stem + ".json"))
    out.write_text(json.dumps(data, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    return [out]


def json_to_xml(src: Path, out_dir: Path) -> list[Path]:
    import xml.etree.ElementTree as ET

    data = json.loads(src.read_text(encoding="utf-8", errors="replace"))

    def build(parent, obj):
        if isinstance(obj, dict):
            for k, v in obj.items():
                child = ET.SubElement(parent, re.sub(r"[^\w.-]", "_", str(k)))
                build(child, v)
        elif isinstance(obj, list):
            for item in obj:
                build(ET.SubElement(parent, "item"), item)
        else:
            parent.text = "" if obj is None else str(obj)

    root = ET.Element("root")
    build(root, data)
    out = _unique(out_dir / (src.stem + ".xml"))
    ET.indent(root)
    out.write_bytes(ET.tostring(root, encoding="utf-8", xml_declaration=True))
    return [out]


def xml_to_json(src: Path, out_dir: Path) -> list[Path]:
    import xml.etree.ElementTree as ET

    root = ET.parse(str(src)).getroot()

    def walk(node):
        children = list(node)
        if not children:
            return (node.text or "").strip()
        out = {}
        for child in children:
            value = walk(child)
            if child.tag in out:
                if not isinstance(out[child.tag], list):
                    out[child.tag] = [out[child.tag]]
                out[child.tag].append(value)
            else:
                out[child.tag] = value
        return out

    data = {root.tag: walk(root)}
    out = _unique(out_dir / (src.stem + ".json"))
    out.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return [out]


def csv_to_pdf(src: Path, out_dir: Path) -> list[Path]:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Table, TableStyle

    rows = _read_csv(src)
    if not rows:
        raise ConversionError("الملف فارغ.")
    font, bold = _register_fonts()
    cell = ParagraphStyle("cell", fontName=font, fontSize=8, leading=10)
    shaped = [[Paragraph(html_mod.escape(_shape(str(c))), cell) for c in r] for r in rows]
    cols = max(len(r) for r in shaped)
    for r in shaped:
        r.extend([""] * (cols - len(r)))
    out = _unique(out_dir / (src.stem + ".pdf"))
    doc = SimpleDocTemplate(str(out), pagesize=landscape(A4), leftMargin=1.2 * cm,
                            rightMargin=1.2 * cm, topMargin=1.2 * cm, bottomMargin=1.2 * cm)
    width = landscape(A4)[0] - 2.4 * cm
    table = Table(shaped, colWidths=[width / cols] * cols, repeatRows=1)
    table.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#bbbbbb")),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#f0efe9")),
        ("FONTNAME", (0, 0), (-1, 0), bold),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    doc.build([table])
    return [out]


# ------------------------------------------------------------------- media --

AUDIO_ARGS = {
    "mp3": ["-vn", "-c:a", "libmp3lame", "-q:a", "2"],
    "wav": ["-vn", "-c:a", "pcm_s16le"],
    "ogg": ["-vn", "-c:a", "libvorbis", "-q:a", "5"],
    "flac": ["-vn", "-c:a", "flac"],
    "m4a": ["-vn", "-c:a", "aac", "-b:a", "192k"],
    "aac": ["-vn", "-c:a", "aac", "-b:a", "192k"],
    "opus": ["-vn", "-c:a", "libopus", "-b:a", "128k"],
    "wma": ["-vn", "-c:a", "wmav2", "-b:a", "192k"],
}

VIDEO_ARGS = {
    "mp4": ["-c:v", "libx264", "-preset", "veryfast", "-crf", "23", "-c:a", "aac", "-b:a", "160k",
            "-movflags", "+faststart"],
    "m4v": ["-c:v", "libx264", "-preset", "veryfast", "-crf", "23", "-c:a", "aac"],
    "mkv": ["-c:v", "libx264", "-preset", "veryfast", "-crf", "23", "-c:a", "aac"],
    "mov": ["-c:v", "libx264", "-preset", "veryfast", "-crf", "23", "-c:a", "aac"],
    "avi": ["-c:v", "mpeg4", "-q:v", "5", "-c:a", "libmp3lame"],
    "flv": ["-c:v", "libx264", "-preset", "veryfast", "-crf", "26", "-c:a", "aac"],
    "wmv": ["-c:v", "wmv2", "-b:v", "2M", "-c:a", "wmav2"],
    "webm": ["-c:v", "libvpx", "-b:v", "1M", "-crf", "32", "-c:a", "libopus"],
    "mpg": ["-c:v", "mpeg2video", "-q:v", "5", "-c:a", "mp2"],
}


def media_convert(src: Path, dst_ext: str, out_dir: Path, progress=None) -> list[Path]:
    ffmpeg = config.find_ffmpeg()
    if not ffmpeg:
        raise ConversionError(
            "تحويل الصوت والفيديو يحتاج FFmpeg. اضغط زر «تثبيت FFmpeg» في التطبيق أو نزّله من ffmpeg.org."
        )
    out = _unique(out_dir / (src.stem + "." + dst_ext))
    if dst_ext == "gif":
        vf = ("fps=12,scale=640:-1:flags=lanczos,split[s0][s1];"
              "[s0]palettegen=max_colors=200[p];[s1][p]paletteuse=dither=bayer")
        args = ["-vf", vf, "-loop", "0"]
    elif dst_ext in AUDIO_ARGS:
        args = AUDIO_ARGS[dst_ext]
    else:
        args = VIDEO_ARGS.get(dst_ext, ["-c:v", "libx264", "-crf", "23", "-c:a", "aac"])
    cmd = [ffmpeg, "-hide_banner", "-loglevel", "error", "-y", "-i", str(src)] + args + [str(out)]
    if progress:
        progress("جارٍ التحويل… قد يستغرق بعض الوقت للملفات الكبيرة")
    proc = _run(cmd, timeout=3600)
    if not out.exists() or out.stat().st_size == 0:
        raise ConversionError("تعذّر تحويل الوسائط: " + (proc.stderr or "").strip()[:300])
    return [out]


# ---------------------------------------------------------------- archives --

def archive_convert(src: Path, dst_ext: str, out_dir: Path, progress=None) -> list[Path]:
    tmp = out_dir / (src.stem + "__unpacked")
    if tmp.exists():
        shutil.rmtree(tmp, ignore_errors=True)
    tmp.mkdir(parents=True, exist_ok=True)
    src_ext = src.suffix.lower().lstrip(".")
    try:
        if src_ext == "zip":
            with zipfile.ZipFile(src) as zf:
                zf.extractall(tmp)
        elif src_ext in ("tar", "gz") or src.name.endswith(".tar.gz"):
            with tarfile.open(src) as tf:
                tf.extractall(tmp)
        elif src_ext == "7z" and shutil.which("7z"):
            _run(["7z", "x", str(src), f"-o{tmp}", "-y"])
        else:
            raise ConversionError("صيغة الأرشيف هذه غير مدعومة للفك هنا.")
        out = _unique(out_dir / (src.stem + "." + dst_ext))
        if dst_ext == "zip":
            with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
                for root, _dirs, files in os.walk(tmp):
                    for f in files:
                        full = Path(root) / f
                        zf.write(full, full.relative_to(tmp))
        else:
            mode = "w:gz" if dst_ext == "gz" else "w"
            target = out if dst_ext != "gz" else out_dir / _unique(Path(src.stem + ".tar.gz")).name
            with tarfile.open(target, mode) as tf:
                tf.add(tmp, arcname=src.stem)
            out = target
        return [out]
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def _rewrite_delimited(src: Path, out_dir: Path, ext: str, delimiter: str) -> list[Path]:
    """CSV <-> TSV: re-emit the same rows with the other delimiter."""
    rows = _read_csv(src)
    out = _unique(out_dir / (src.stem + "." + ext))
    with out.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh, delimiter=delimiter)
        for row in rows:
            writer.writerow(row)
    return [out]


def _as_json_source(src: Path, out_dir: Path) -> Path:
    """Return a .json file for yaml/yml/xml input so the JSON handlers can be reused."""
    ext = src.suffix.lower().lstrip(".")
    if ext in ("yaml", "yml"):
        return yaml_to_json(src, out_dir)[0]
    if ext == "xml":
        return xml_to_json(src, out_dir)[0]
    return src


def _via_json(src: Path, dst_ext: str, out_dir: Path) -> list[Path]:
    """yaml/yml/xml -> csv/xlsx/xml/yaml, through the already-tested JSON path."""
    js = _as_json_source(src, out_dir)
    try:
        if dst_ext == "csv":
            return json_to_csv(js, out_dir)
        if dst_ext == "xlsx":
            return json_to_xlsx(js, out_dir)
        if dst_ext in ("yaml", "yml"):
            return json_to_yaml(js, out_dir)
        if dst_ext == "xml":
            return json_to_xml(js, out_dir)
    finally:
        if js != src:
            js.unlink(missing_ok=True)
    raise ConversionError("هذا التحويل غير مدعوم حاليًا.")


def _sheet_native(src: Path, dst_ext: str, out_dir: Path) -> list[Path]:
    """xlsx/xls/ods -> csv/tsv/json/html. openpyxl only reads xlsx, so older
    formats are normalised through LibreOffice first."""
    src_ext = src.suffix.lower().lstrip(".")
    book = src
    converted = None
    if src_ext != "xlsx":
        tmp = out_dir / "_office"
        tmp.mkdir(parents=True, exist_ok=True)
        converted = book = _office_convert(src, "xlsx", tmp)
    try:
        if dst_ext == "csv":
            return xlsx_to_csv(book, out_dir)
        if dst_ext == "tsv":
            return xlsx_to_csv(book, out_dir, delimiter="\t")
        if dst_ext == "json":
            return xlsx_to_json(book, out_dir)
        return xlsx_to_html(book, out_dir)
    finally:
        if converted is not None:
            converted.unlink(missing_ok=True)


def _slides_to_text(src: Path, out_dir: Path) -> list[Path]:
    """ppt/odp -> txt: LibreOffice to pptx, then the python-pptx reader."""
    src_ext = src.suffix.lower().lstrip(".")
    if src_ext == "pptx":
        return pptx_to_text(src, out_dir)
    tmp = out_dir / "_office"
    tmp.mkdir(parents=True, exist_ok=True)
    converted = _office_convert(src, "pptx", tmp)
    try:
        return pptx_to_text(converted, out_dir)
    finally:
        converted.unlink(missing_ok=True)


def _doc_to_md(src: Path, out_dir: Path) -> list[Path]:
    """doc/odt/rtf -> md: LibreOffice to docx, then the existing docx_to_md."""
    src_ext = src.suffix.lower().lstrip(".")
    if src_ext == "docx":
        return docx_to_md(src, out_dir)
    tmp = out_dir / "_office"
    tmp.mkdir(parents=True, exist_ok=True)
    converted = _office_convert(src, "docx", tmp)
    try:
        return docx_to_md(converted, out_dir)
    finally:
        converted.unlink(missing_ok=True)


# --------------------------------------------------------------- dispatch ---

SPECIAL = {
    ("pdf", "docx"): lambda s, d, o, p=None: pdf_to_docx(s, o, p),
    ("pdf", "txt"): lambda s, d, o, p=None: pdf_to_text(s, o, p),
    ("pdf", "html"): lambda s, d, o, p=None: pdf_to_html(s, o, p),
    ("docx", "txt"): lambda s, d, o, p=None: docx_to_text(s, o),
    ("docx", "md"): lambda s, d, o, p=None: docx_to_md(s, o),
    ("txt", "docx"): lambda s, d, o, p=None: txt_to_docx(s, o),
    ("txt", "pdf"): lambda s, d, o, p=None: text_to_pdf(s, o, p),
    ("md", "pdf"): lambda s, d, o, p=None: text_to_pdf(s, o, p, markdown=True),
    ("md", "docx"): lambda s, d, o, p=None: txt_to_docx(s, o),
    ("md", "txt"): lambda s, d, o, p=None: _copy_as(s, o, "txt"),
    ("txt", "md"): lambda s, d, o, p=None: _copy_as(s, o, "md"),
    ("txt", "html"): lambda s, d, o, p=None: _text_to_html(s, o),
    ("md", "html"): lambda s, d, o, p=None: _text_to_html(s, o),
    ("html", "pdf"): lambda s, d, o, p=None: html_to_pdf(s, o, p),
    ("htm", "pdf"): lambda s, d, o, p=None: html_to_pdf(s, o, p),
    ("html", "txt"): lambda s, d, o, p=None: html_to_text(s, o),
    ("htm", "txt"): lambda s, d, o, p=None: html_to_text(s, o),
    ("pptx", "txt"): lambda s, d, o, p=None: pptx_to_text(s, o),
    ("csv", "xlsx"): lambda s, d, o, p=None: csv_to_xlsx(s, o),
    ("tsv", "xlsx"): lambda s, d, o, p=None: csv_to_xlsx(s, o),
    ("csv", "json"): lambda s, d, o, p=None: csv_to_json(s, o),
    ("tsv", "json"): lambda s, d, o, p=None: csv_to_json(s, o),
    ("csv", "pdf"): lambda s, d, o, p=None: csv_to_pdf(s, o),
    ("tsv", "pdf"): lambda s, d, o, p=None: csv_to_pdf(s, o),
    ("csv", "html"): lambda s, d, o, p=None: _csv_to_html(s, o),
    ("tsv", "html"): lambda s, d, o, p=None: _csv_to_html(s, o),
    ("csv", "tsv"): lambda s, d, o, p=None: _rewrite_delimited(s, o, "tsv", "\t"),
    ("tsv", "csv"): lambda s, d, o, p=None: _rewrite_delimited(s, o, "csv", ","),
    ("yaml", "csv"): lambda s, d, o, p=None: _via_json(s, "csv", o),
    ("yaml", "xlsx"): lambda s, d, o, p=None: _via_json(s, "xlsx", o),
    ("yaml", "xml"): lambda s, d, o, p=None: _via_json(s, "xml", o),
    ("yml", "csv"): lambda s, d, o, p=None: _via_json(s, "csv", o),
    ("yml", "xlsx"): lambda s, d, o, p=None: _via_json(s, "xlsx", o),
    ("yml", "yaml"): lambda s, d, o, p=None: _via_json(s, "yaml", o),
    ("yml", "xml"): lambda s, d, o, p=None: _via_json(s, "xml", o),
    ("xml", "csv"): lambda s, d, o, p=None: _via_json(s, "csv", o),
    ("xml", "xlsx"): lambda s, d, o, p=None: _via_json(s, "xlsx", o),
    ("xml", "yaml"): lambda s, d, o, p=None: _via_json(s, "yaml", o),
    ("ppt", "txt"): lambda s, d, o, p=None: _slides_to_text(s, o),
    ("odp", "txt"): lambda s, d, o, p=None: _slides_to_text(s, o),
    ("doc", "md"): lambda s, d, o, p=None: _doc_to_md(s, o),
    ("odt", "md"): lambda s, d, o, p=None: _doc_to_md(s, o),
    ("rtf", "md"): lambda s, d, o, p=None: _doc_to_md(s, o),
    ("json", "csv"): lambda s, d, o, p=None: json_to_csv(s, o),
    ("json", "xlsx"): lambda s, d, o, p=None: json_to_xlsx(s, o),
    ("json", "yaml"): lambda s, d, o, p=None: json_to_yaml(s, o),
    ("json", "xml"): lambda s, d, o, p=None: json_to_xml(s, o),
    ("yaml", "json"): lambda s, d, o, p=None: yaml_to_json(s, o),
    ("yml", "json"): lambda s, d, o, p=None: yaml_to_json(s, o),
    ("xml", "json"): lambda s, d, o, p=None: xml_to_json(s, o),
    ("svg", "png"): lambda s, d, o, p=None: svg_to_image(s, "png", o, p),
    ("svg", "jpg"): lambda s, d, o, p=None: svg_to_image(s, "jpg", o, p),
    ("svg", "webp"): lambda s, d, o, p=None: svg_to_image(s, "webp", o, p),
    ("svg", "pdf"): lambda s, d, o, p=None: svg_to_image(s, "pdf", o, p),
}


def _copy_as(src: Path, out_dir: Path, ext: str) -> list[Path]:
    out = _unique(out_dir / (src.stem + "." + ext))
    shutil.copyfile(src, out)
    return [out]


def _text_to_html(src: Path, out_dir: Path) -> list[Path]:
    raw = src.read_text(encoding="utf-8", errors="replace")
    rtl = bool(_ARABIC.search(raw))
    body = "\n".join(f"<p>{html_mod.escape(line)}</p>" if line.strip() else "<br>"
                     for line in raw.splitlines())
    out = _unique(out_dir / (src.stem + ".html"))
    out.write_text(
        "<!doctype html><html><head><meta charset='utf-8'>"
        f"<title>{html_mod.escape(src.stem)}</title>"
        f"<style>body{{font-family:system-ui,Georgia;max-width:820px;margin:2rem auto;"
        f"padding:0 1rem;line-height:1.7;{'direction:rtl;' if rtl else ''}}}</style>"
        f"</head><body>{body}</body></html>",
        encoding="utf-8",
    )
    return [out]


def _csv_to_html(src: Path, out_dir: Path) -> list[Path]:
    rows = _read_csv(src)
    parts = ["<table border='1' cellspacing='0' cellpadding='6'>"]
    for i, row in enumerate(rows):
        tag = "th" if i == 0 else "td"
        parts.append("<tr>" + "".join(f"<{tag}>{html_mod.escape(c)}</{tag}>" for c in row) + "</tr>")
    parts.append("</table>")
    out = _unique(out_dir / (src.stem + ".html"))
    out.write_text("<!doctype html><html><head><meta charset='utf-8'><style>"
                   "body{font-family:system-ui;padding:2rem}table{border-collapse:collapse}"
                   "</style></head><body>" + "".join(parts) + "</body></html>", encoding="utf-8")
    return [out]


def convert_file(src: Path, dst_ext: str, out_dir: Path, progress=None, warn=None) -> list[Path]:
    """Convert one file; returns the produced file(s)."""
    src_ext = src.suffix.lower().lstrip(".")
    out_dir.mkdir(parents=True, exist_ok=True)
    dst_ext = dst_ext.lower().lstrip(".")
    if not src.exists():
        raise ConversionError("الملف الأصلي غير موجود.")

    # 1. explicit handlers
    handler = SPECIAL.get((src_ext, dst_ext))
    if handler:
        return handler(src, dst_ext, out_dir, progress)

    # 2. same format = copy
    if src_ext == dst_ext:
        return [_copy_as(src, out_dir, dst_ext)]

    src_cat = kinds.category_of(src_ext)
    dst_cat = kinds.category_of(dst_ext)

    # 3. pdf sources
    if src_ext == "pdf":
        if dst_ext in ("png", "jpg", "jpeg", "tif", "tiff"):
            return pdf_to_images(src, dst_ext, out_dir, progress)
        raise ConversionError("هذا التحويل غير مدعوم من PDF إلى هذه الصيغة.")

    # 4. native sheet readers (xls/ods are normalised through LibreOffice first)
    if src_ext in ("xlsx", "xls", "ods") and dst_ext in ("csv", "tsv", "json", "html"):
        return _sheet_native(src, dst_ext, out_dir)

    # 5. office documents / slides / sheets
    if src_ext in kinds.OFFICE_IN or src_ext in ("txt", "html", "htm"):
        if dst_ext in ("png", "jpg", "jpeg"):
            pdf = _office_convert(src, "pdf", out_dir)
            try:
                return pdf_to_images(pdf, dst_ext, out_dir, progress)
            finally:
                pdf.unlink(missing_ok=True)
        if dst_ext == "txt" and src_ext in ("ppt", "odp"):
            return _slides_to_text(src, out_dir)
        if dst_ext == "md" and src_ext in ("doc", "odt", "rtf"):
            return _doc_to_md(src, out_dir)
        if dst_ext in ("pdf", "html"):
            converted = _office_convert_soft(src, dst_ext, out_dir, warn)
            if converted:
                return [converted]
        if dst_ext in kinds.OFFICE_OUT:
            return [_office_convert(src, dst_ext, out_dir)]
        if dst_ext in ("md",):
            if src_ext == "docx":
                return docx_to_md(src, out_dir)
            raise ConversionError("هذا التحويل غير مدعوم.")

    # 6. images
    if src_cat == "image" and dst_cat == "image":
        return image_convert(src, dst_ext, out_dir, progress)
    if src_cat == "image" and dst_ext == "pdf":
        return images_to_pdf(src, out_dir, progress)

    # 7. media
    if src_cat in ("audio", "video") and (dst_cat in ("audio", "video") or dst_ext == "gif"):
        return media_convert(src, dst_ext, out_dir, progress)

    # 8. data
    if src_ext == "xlsx" and dst_ext in ("yaml", "yml"):
        js = xlsx_to_json(src, out_dir)[0]
        return json_to_yaml(js, out_dir)

    # 9. archives
    if src_ext in ("zip", "tar", "gz", "7z") and dst_ext in ("zip", "tar", "gz"):
        return archive_convert(src, dst_ext, out_dir, progress)

    raise ConversionError("هذا التحويل غير مدعوم حاليًا.")


def _supports(src_ext: str, dst_ext: str) -> bool:
    """Mirror of the dispatch above: True only when convert_file has a real handler.

    kinds.targets_for() filters its output through this, so the UI can never offer a
    route that ends in "هذا التحويل غير مدعوم" and the headline counters stay honest.
    """
    if not src_ext or not dst_ext:
        return False
    if not kinds.is_supported(src_ext) or not kinds.is_supported(dst_ext):
        return False
    if (src_ext, dst_ext) in SPECIAL:
        return True
    if src_ext == dst_ext:
        return True

    src_cat = kinds.category_of(src_ext)
    dst_cat = kinds.category_of(dst_ext)

    if src_ext == "pdf":
        return dst_ext in ("png", "jpg", "jpeg", "tif", "tiff")

    if src_ext in ("xlsx", "xls", "ods") and dst_ext in ("csv", "tsv", "json", "html"):
        return True

    if src_ext in kinds.OFFICE_IN or src_ext in ("txt", "html", "htm"):
        if dst_ext in ("png", "jpg", "jpeg", "pdf", "html"):
            return True
        if dst_ext == "txt" and src_ext in ("ppt", "odp"):
            return True
        if dst_ext == "md" and src_ext in ("doc", "odt", "rtf"):
            return True
        if dst_ext in kinds.OFFICE_OUT:
            return True

    if src_cat == "image" and (dst_cat == "image" or dst_ext == "pdf"):
        return True

    if src_cat in ("audio", "video") and (dst_cat in ("audio", "video") or dst_ext == "gif"):
        return True

    if src_ext in ("zip", "tar", "gz", "7z") and dst_ext in ("zip", "tar", "gz"):
        return True

    return False


kinds.register_support(_supports)
