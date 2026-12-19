"""File-kind catalogue: categories, human labels and the conversion matrix."""
from __future__ import annotations

import os

CATEGORY_OF: dict[str, str] = {}
LABELS: dict[str, str] = {}


def _reg(cat: str, exts, labels: dict | None = None):
    for e in exts:
        CATEGORY_OF[e] = cat
    if labels:
        LABELS.update(labels)


_reg("document", ["pdf", "docx", "doc", "odt", "rtf", "txt", "md", "html", "htm"],
     {"pdf": "PDF", "docx": "Word", "doc": "Word 97", "odt": "OpenDocument", "rtf": "RTF",
      "txt": "نص", "md": "Markdown", "html": "HTML", "htm": "HTML"})
_reg("sheet", ["xlsx", "xls", "ods", "csv", "tsv"],
     {"xlsx": "Excel", "xls": "Excel 97", "ods": "OpenDocument", "csv": "CSV", "tsv": "TSV"})
_reg("slide", ["pptx", "ppt", "odp"],
     {"pptx": "PowerPoint", "ppt": "PowerPoint 97", "odp": "OpenDocument"})
_reg("image", ["jpg", "jpeg", "png", "webp", "bmp", "tif", "tiff", "gif", "ico", "svg"],
     {"jpg": "JPG", "jpeg": "JPEG", "png": "PNG", "webp": "WebP", "bmp": "BMP",
      "tif": "TIFF", "tiff": "TIFF", "gif": "GIF", "ico": "ICO", "svg": "SVG"})
_reg("audio", ["mp3", "wav", "ogg", "flac", "m4a", "aac", "opus", "wma"],
     {"mp3": "MP3", "wav": "WAV", "ogg": "OGG", "flac": "FLAC", "m4a": "M4A",
      "aac": "AAC", "opus": "OPUS", "wma": "WMA"})
_reg("video", ["mp4", "mkv", "avi", "mov", "webm", "flv", "wmv", "m4v", "mpg", "mpeg"],
     {"mp4": "MP4", "mkv": "MKV", "avi": "AVI", "mov": "MOV", "webm": "WebM",
      "flv": "FLV", "wmv": "WMV", "m4v": "M4V", "mpg": "MPEG", "mpeg": "MPEG"})
_reg("data", ["json", "xml", "yaml", "yml"],
     {"json": "JSON", "xml": "XML", "yaml": "YAML", "yml": "YAML"})
_reg("archive", ["zip", "tar", "gz", "7z"],
     {"zip": "ZIP", "tar": "TAR", "gz": "GZ", "7z": "7Z"})

IMAGE_OUT = ["jpg", "png", "webp", "bmp", "tif", "gif", "ico"]
OFFICE_IN = {"docx", "doc", "odt", "rtf", "pptx", "ppt", "odp", "xlsx", "xls", "ods"}
OFFICE_OUT = {"pdf", "docx", "doc", "odt", "rtf", "pptx", "ppt", "odp", "xlsx", "ods", "html", "txt"}
AUDIO_OUT = ["mp3", "wav", "ogg", "flac", "m4a", "aac", "opus"]
VIDEO_OUT = ["mp4", "mkv", "avi", "mov", "webm", "flv", "wmv", "m4v", "mpg", "gif"]


def ext_of(name: str) -> str:
    base = os.path.basename(name or "")
    if "." not in base:
        return ""
    return base.rsplit(".", 1)[1].lower().strip()


def category_of(ext: str) -> str:
    return CATEGORY_OF.get(ext, "unknown")


# The converter registers its own capability check here, so a route is only ever
# offered to the UI when convert.convert_file really has a handler for it.
_SUPPORT = None


def register_support(fn) -> None:
    global _SUPPORT
    _SUPPORT = fn


def supports(ext: str, target: str) -> bool:
    if _SUPPORT is None:
        return True
    return bool(_SUPPORT(ext, target))


def is_supported(ext: str) -> bool:
    return ext in CATEGORY_OF


def targets_for(ext: str) -> list[str]:
    """Which output formats are offered for a given source extension."""
    cat = category_of(ext)
    out: list[str] = []

    if ext == "pdf":
        out = ["docx", "txt", "html", "png", "jpg", "tif"]
    elif ext in ("docx", "doc", "odt", "rtf"):
        out = ["pdf", "docx", "doc", "odt", "rtf", "txt", "html", "md"]
    elif ext in ("txt", "md"):
        out = ["pdf", "docx", "html", "txt", "md"]
    elif ext in ("html", "htm"):
        out = ["pdf", "docx", "txt", "html"]
    elif ext in ("xlsx", "xls", "ods"):
        out = ["pdf", "xlsx", "csv", "ods", "html", "json", "tsv"]
    elif ext in ("csv", "tsv"):
        out = ["xlsx", "json", "html", "pdf", "csv", "tsv"]
    elif ext in ("pptx", "ppt", "odp"):
        out = ["pdf", "pptx", "odp", "png", "jpg", "txt"]
    elif ext == "svg":
        out = ["png", "jpg", "webp", "pdf"]
    elif cat == "image":
        out = list(IMAGE_OUT) + ["pdf"]
    elif cat == "audio":
        out = list(AUDIO_OUT)
        if ext != "wav":
            out.append("wav")
    elif cat == "video":
        out = list(VIDEO_OUT) + ["mp3", "wav"]
    elif ext in ("json", "yaml", "yml", "xml"):
        out = ["json", "csv", "xlsx", "yaml", "xml"]
    elif ext in ("zip", "tar", "gz", "7z"):
        out = ["zip", "tar", "gz"]
    else:
        return []

    seen, res = set(), []
    for o in out:
        if o != ext and o not in seen:
            seen.add(o)
            res.append(o)
    return [o for o in res if supports(ext, o)]


ALL_KNOWN = sorted(CATEGORY_OF.keys())
