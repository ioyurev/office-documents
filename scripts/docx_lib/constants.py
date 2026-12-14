"""OOXML XML namespaces, media binary headers, and markup constants."""

from __future__ import annotations

import re

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
SVG_BLIP_EXT_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

W = f"{{{W_NS}}}"
M = f"{{{M_NS}}}"
R = f"{{{R_NS}}}"
CT = f"{{{CT_NS}}}"
REL = f"{{{REL_NS}}}"
A = f"{{{A_NS}}}"
WP = f"{{{WP_NS}}}"
PIC = f"{{{PIC_NS}}}"
ASVG = f"{{{ASVG_NS}}}"

COMMENTS_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
COMMENTS_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
)
IMAGE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
IMAGE_CONTENT_TYPES: dict[str, str] = {
    "png": "image/png",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "emf": "image/x-emf",
    "wmf": "image/x-wmf",
    "gif": "image/gif",
    "bmp": "image/bmp",
    "tif": "image/tiff",
    "tiff": "image/tiff",
    "svg": "image/svg+xml",
}

PNG_SIGNATURE = b"\x89PNG\r\n\x1a\n"
PNG_MIN_IHDR_BYTES = 24
PNG_WIDTH_START = 16
PNG_WIDTH_END = 20
PNG_HEIGHT_END = 24
TIFF_MAGIC = 42
TIFF_TAG_WIDTH = 256
TIFF_TAG_HEIGHT = 257
TIFF_TYPE_SHORT = 3
TIFF_TYPE_LONG = 4
JPEG_SOF_MARKERS = frozenset(
    {
        0xC0,
        0xC1,
        0xC2,
        0xC3,
        0xC5,
        0xC6,
        0xC7,
        0xC9,
        0xCA,
        0xCB,
        0xCD,
        0xCE,
        0xCF,
    }
)
EMU_PER_CM = 360000
EMU_PER_PT = 12700
DEFAULT_OBJECT_WIDTH_EMU = 4572000
DEFAULT_TABLE_WIDTH_DXA = 9355

DRAWING_TAGS = (f"{W}drawing", f"{W}pict")
NON_DRAWING_PROTECTED_TAGS = (f"{M}oMath", f"{W}object")
PROTECTED_TAGS = NON_DRAWING_PROTECTED_TAGS + DRAWING_TAGS

VALID_TAB_STOP_VALS = frozenset({"left", "center", "right", "decimal", "bar", "clear"})
VALID_HIGHLIGHT_COLORS = frozenset(
    {
        "yellow",
        "cyan",
        "green",
        "magenta",
        "blue",
        "red",
        "lightGray",
        "darkYellow",
    }
)
MARKUP_TOKEN_RE = re.compile(r"<b>|</b>|<i>|</i>|<hl:([a-zA-Z]+)>|</hl>|\^\{|_\{|\}")
PRESERVED_MATH_FONTS = frozenset({"Symbol", "Cambria Math"})
SYMBOL_PUA_OFFSET = 0xF000
SYMBOL_PUA_MAX = 0xF0FF
ASCII_PRINTABLE_MIN = 0x20
ASCII_PRINTABLE_MAX = 0x7E
