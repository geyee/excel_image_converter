from __future__ import annotations

import math

from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor, TwoCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import get_column_letter
from openpyxl.utils.units import EMU_to_pixels, pixels_to_EMU, points_to_pixels

DEFAULT_COLUMN_WIDTH = 8.43  # same as Excel default
DEFAULT_ROW_HEIGHT = 15.0  # points


class AnchorConversionError(RuntimeError):
    """Raised when an image anchor cannot be converted."""


ANCHOR_PAYLOAD_ATTRIBUTES: tuple[str, ...] = (
    "graphicFrame",
    "groupShape",
    "grpSp",
    "sp",
    "shape",
    "pic",
    "contentPart",
    "connectionShape",
    "clientData",
    "cxnSp",
)


def clone_marker(marker: AnchorMarker | None) -> AnchorMarker:
    if marker is None:
        raise AnchorConversionError("Anchor marker is missing")
    return AnchorMarker(
        col=marker.col,
        colOff=marker.colOff,
        row=marker.row,
        rowOff=marker.rowOff,
    )


def transfer_anchor_payload(source: OneCellAnchor | TwoCellAnchor, target: OneCellAnchor | TwoCellAnchor) -> None:
    for attr in ANCHOR_PAYLOAD_ATTRIBUTES:
        if hasattr(source, attr):
            value = getattr(source, attr)
            if value is not None:
                setattr(target, attr, value)


def excel_column_width_to_pixels(width: float | None) -> int:
    """Approximate conversion from Excel's character-based width to pixels."""
    if width is None:
        width = DEFAULT_COLUMN_WIDTH
    if width <= 0:
        return 0
    # This matches Excel's behaviour for standard fonts sufficiently for positioning.
    return int(math.floor(width * 7 + 5))


def column_width_to_emu(worksheet, col_index: int) -> int:
    from openpyxl.worksheet.worksheet import Worksheet

    if not isinstance(worksheet, Worksheet):
        raise AnchorConversionError("Worksheet instance required to determine column width")

    letter = get_column_letter(col_index + 1)
    dimension = worksheet.column_dimensions.get(letter)
    if dimension is not None and dimension.width is not None:
        width = dimension.width
    else:
        default = worksheet.sheet_format.defaultColWidth
        width = default if default is not None else DEFAULT_COLUMN_WIDTH
    pixels = excel_column_width_to_pixels(width)
    return pixels_to_EMU(pixels)


def row_height_to_emu(worksheet, row_index: int) -> int:
    from openpyxl.worksheet.worksheet import Worksheet

    if not isinstance(worksheet, Worksheet):
        raise AnchorConversionError("Worksheet instance required to determine row height")

    dimension = worksheet.row_dimensions.get(row_index + 1)
    if dimension is not None and dimension.height is not None:
        height = dimension.height
    else:
        default = worksheet.sheet_format.defaultRowHeight
        height = default if default is not None else DEFAULT_ROW_HEIGHT
    pixels = points_to_pixels(height)
    return pixels_to_EMU(pixels)


def marker_distance_emu(worksheet, start: AnchorMarker, end: AnchorMarker, axis: str) -> int:
    if axis not in {"row", "col"}:
        raise ValueError("Axis must be 'row' or 'col'")

    start_index = getattr(start, axis)
    end_index = getattr(end, axis)
    start_off = getattr(start, f"{axis}Off") or 0
    end_off = getattr(end, f"{axis}Off") or 0

    if (end_index, end_off) <= (start_index, start_off):
        # No span or invalid order; treat as zero distance
        return max(end_off - start_off, 0)

    total = -start_off

    if axis == "col":
        index_range = range(start_index, end_index)
        for idx in index_range:
            total += column_width_to_emu(worksheet, idx)
    else:
        index_range = range(start_index, end_index)
        for idx in index_range:
            total += row_height_to_emu(worksheet, idx)

    total += end_off
    return max(total, 0)


def size_from_one_cell_anchor(anchor: OneCellAnchor, fallback_pixels: tuple[int, int] | None = None) -> XDRPositiveSize2D:
    if anchor.ext is not None:
        return anchor.ext
    if fallback_pixels is None:
        raise AnchorConversionError("Unable to determine image size; extension missing")
    width, height = fallback_pixels
    return XDRPositiveSize2D(cx=pixels_to_EMU(width), cy=pixels_to_EMU(height))


def size_from_two_cell_anchor(worksheet, anchor: TwoCellAnchor, fallback_pixels: tuple[int, int] | None = None) -> XDRPositiveSize2D:
    if anchor.to is None:
        if fallback_pixels is None:
            raise AnchorConversionError("Floating image anchor is missing destination marker")
        width, height = fallback_pixels
        return XDRPositiveSize2D(cx=pixels_to_EMU(width), cy=pixels_to_EMU(height))

    width = marker_distance_emu(worksheet, anchor._from, anchor.to, "col")
    height = marker_distance_emu(worksheet, anchor._from, anchor.to, "row")

    if width <= 0 or height <= 0:
        if fallback_pixels is None:
            raise AnchorConversionError("Computed invalid image span from anchor markers")
        width, height = fallback_pixels
        width = pixels_to_EMU(width)
        height = pixels_to_EMU(height)
        return XDRPositiveSize2D(cx=width, cy=height)

    return XDRPositiveSize2D(cx=width, cy=height)


def coordinate_from_marker(marker: AnchorMarker) -> str:
    return f"{get_column_letter(marker.col + 1)}{marker.row + 1}"


def emu_to_pixels(emu_value: int) -> int:
    return int(EMU_to_pixels(emu_value))


def size_to_pixels(size: XDRPositiveSize2D) -> tuple[int, int]:
    return emu_to_pixels(size.cx), emu_to_pixels(size.cy)
