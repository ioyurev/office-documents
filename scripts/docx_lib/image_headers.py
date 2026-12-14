"""Binary header dimension parsers for PNG, TIFF, and JPEG images."""

from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING

from docx_lib.constants import (
    JPEG_SOF_MARKERS,
    PNG_HEIGHT_END,
    PNG_MIN_IHDR_BYTES,
    PNG_SIGNATURE,
    PNG_WIDTH_END,
    PNG_WIDTH_START,
    TIFF_MAGIC,
    TIFF_TAG_HEIGHT,
    TIFF_TAG_WIDTH,
    TIFF_TYPE_LONG,
    TIFF_TYPE_SHORT,
)
from docx_lib.models import ImageDimensions

if TYPE_CHECKING:
    from typing import Literal

_TIFF_MIN_HEADER = 8
_TIFF_U16_BYTES = 2
_TIFF_U32_BYTES = 4
_TIFF_ENTRY_SIZE = 12
_TIFF_ENTRY_TAG_END = 2
_TIFF_ENTRY_TYPE_END = 4
_TIFF_ENTRY_VAL_START = 8

_JPEG_MIN_BYTES = 4
_JPEG_START_POS = 2
_JPEG_SOI = b"\xff\xd8"
_JPEG_PREFIX = b"\xff"
_JPEG_SEG_LEN_MIN = 2
_JPEG_SOF_MIN_LEN = 7
_JPEG_HEIGHT_OFFSET = 3
_JPEG_WIDTH_OFFSET = 5
_JPEG_WIDTH_END = 7
_JPEG_EOI = 0xD9
_JPEG_SOS = 0xDA
_JPEG_TEM = 0x01
_JPEG_RST_MIN = 0xD0
_JPEG_RST_MAX = 0xD7


_TIFF_ENDIAN: dict[bytes, Literal["little", "big"]] = {
    b"II": "little",
    b"MM": "big",
}


@dataclass(frozen=True)
class _TiffTagValue:
    tag: int
    value: int


def _read_png_dimensions(data: bytes) -> ImageDimensions | None:
    if len(data) < PNG_MIN_IHDR_BYTES or not data.startswith(PNG_SIGNATURE):
        return None
    width = int.from_bytes(data[PNG_WIDTH_START:PNG_WIDTH_END], "big")
    height = int.from_bytes(data[PNG_WIDTH_END:PNG_HEIGHT_END], "big")
    if width <= 0 or height <= 0:
        return None
    return ImageDimensions(width=width, height=height)


def _parse_tiff_ifd_entry(
    data: bytes,
    entry_off: int,
    endian: Literal["little", "big"],
) -> _TiffTagValue | None:
    if entry_off + _TIFF_ENTRY_SIZE > len(data):
        return None
    tag = int.from_bytes(data[entry_off : entry_off + _TIFF_ENTRY_TAG_END], endian)
    field_type = int.from_bytes(
        data[entry_off + _TIFF_ENTRY_TAG_END : entry_off + _TIFF_ENTRY_TYPE_END],
        endian,
    )
    val_slice = data[entry_off + _TIFF_ENTRY_VAL_START : entry_off + _TIFF_ENTRY_SIZE]
    if field_type == TIFF_TYPE_SHORT:
        val = int.from_bytes(val_slice[:_TIFF_U16_BYTES], endian)
    elif field_type == TIFF_TYPE_LONG:
        val = int.from_bytes(val_slice, endian)
    else:
        return None
    return _TiffTagValue(tag=tag, value=val)


def _read_tiff_dimensions(data: bytes) -> ImageDimensions | None:
    if len(data) < _TIFF_MIN_HEADER:
        return None
    endian = _TIFF_ENDIAN.get(data[:_TIFF_U16_BYTES])
    if endian is None:
        return None
    if int.from_bytes(data[_TIFF_U16_BYTES:_TIFF_U32_BYTES], endian) != TIFF_MAGIC:
        return None
    ifd_offset = int.from_bytes(data[_TIFF_U32_BYTES:_TIFF_MIN_HEADER], endian)
    if ifd_offset < _TIFF_MIN_HEADER or ifd_offset + _TIFF_U16_BYTES > len(data):
        return None
    num_entries = int.from_bytes(data[ifd_offset : ifd_offset + _TIFF_U16_BYTES], endian)
    width: int | None = None
    height: int | None = None
    for idx in range(num_entries):
        parsed = _parse_tiff_ifd_entry(
            data, ifd_offset + _TIFF_U16_BYTES + idx * _TIFF_ENTRY_SIZE, endian
        )
        if parsed is None:
            continue
        if parsed.tag == TIFF_TAG_WIDTH:
            width = parsed.value
        elif parsed.tag == TIFF_TAG_HEIGHT:
            height = parsed.value
    if width is not None and height is not None and width > 0 and height > 0:
        return ImageDimensions(width=width, height=height)
    return None


def _skip_jpeg_ff_padding(data: bytes, pos: int) -> int:
    while pos < len(data) and data[pos : pos + 1] == _JPEG_PREFIX:
        pos += 1
    return pos


def _parse_jpeg_sof(data: bytes, pos: int) -> ImageDimensions | None:
    height = int.from_bytes(data[pos + _JPEG_HEIGHT_OFFSET : pos + _JPEG_WIDTH_OFFSET], "big")
    width = int.from_bytes(data[pos + _JPEG_WIDTH_OFFSET : pos + _JPEG_WIDTH_END], "big")
    if width > 0 and height > 0:
        return ImageDimensions(width=width, height=height)
    return None


def _read_jpeg_dimensions(data: bytes) -> ImageDimensions | None:
    if len(data) < _JPEG_MIN_BYTES or not data.startswith(_JPEG_SOI):
        return None
    pos = _JPEG_START_POS
    while pos + _JPEG_MIN_BYTES <= len(data):
        if data[pos : pos + 1] != _JPEG_PREFIX:
            break
        pos = _skip_jpeg_ff_padding(data, pos)
        if pos >= len(data):
            break
        marker = int.from_bytes(data[pos : pos + 1], "big")
        pos += 1
        if marker in (_JPEG_EOI, _JPEG_SOS):
            break
        if marker == _JPEG_TEM or (_JPEG_RST_MIN <= marker <= _JPEG_RST_MAX):
            continue
        if pos + _JPEG_SEG_LEN_MIN > len(data):
            break
        seg_len = int.from_bytes(data[pos : pos + _JPEG_SEG_LEN_MIN], "big")
        if seg_len < _JPEG_SEG_LEN_MIN or pos + seg_len > len(data):
            break
        if marker in JPEG_SOF_MARKERS and seg_len >= _JPEG_SOF_MIN_LEN:
            return _parse_jpeg_sof(data, pos)
        pos += seg_len
    return None


def read_image_dimensions(data: bytes) -> ImageDimensions | None:
    """Extract pixel dimensions from PNG, TIFF, or JPEG byte payloads."""
    return _read_png_dimensions(data) or _read_tiff_dimensions(data) or _read_jpeg_dimensions(data)
