from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, TwoCellAnchor, AnchorMarker

from ._anchors import (
    AnchorConversionError,
    clone_marker,
    emu_to_pixels,
    size_from_one_cell_anchor,
    size_from_two_cell_anchor,
    transfer_anchor_payload,
)


class ConversionError(RuntimeError):
    """Raised when an image conversion cannot be completed."""


_PathLike = str | Path


def convert_embedded_to_floating(workbook: Workbook) -> None:
    """Convert all one-cell (embedded) images in the workbook to floating images."""
    for worksheet in workbook.worksheets:
        for image in worksheet._images:
            _convert_one_image_to_floating(image)


def convert_floating_to_embedded(workbook: Workbook) -> None:
    """Convert all floating images in the workbook to one-cell (embedded) images."""
    for worksheet in workbook.worksheets:
        for image in worksheet._images:
            _convert_one_image_to_embedded(worksheet, image)


def convert_file_embedded_to_floating(source: _PathLike, destination: _PathLike | None = None) -> Path:
    """Convert one-cell images in an Excel file to floating images.

    :param source: Path to the workbook on disk.
    :param destination: Optional path to store the converted workbook. When omitted, the source file is overwritten.
    :returns: Path to the saved workbook.
    """
    workbook = load_workbook(source)
    try:
        convert_embedded_to_floating(workbook)
        output_path = Path(destination) if destination else Path(source)
        workbook.save(output_path)
        return output_path
    finally:
        workbook.close()


def convert_file_floating_to_embedded(source: _PathLike, destination: _PathLike | None = None) -> Path:
    """Convert floating images in an Excel file to one-cell images."""
    workbook = load_workbook(source)
    try:
        convert_floating_to_embedded(workbook)
        output_path = Path(destination) if destination else Path(source)
        workbook.save(output_path)
        return output_path
    finally:
        workbook.close()


def _fallback_pixels(image: Image) -> tuple[int, int]:
    width = int(round(getattr(image, "width", 0))) or 1
    height = int(round(getattr(image, "height", 0))) or 1
    return width, height


def _convert_one_image_to_floating(image: Image) -> None:
    anchor = image.anchor
    if isinstance(anchor, TwoCellAnchor):
        return
    if isinstance(anchor, str):
        raise ConversionError(
            "Cannot convert images that still use string anchors; save and reload the workbook first."
        )
    if not isinstance(anchor, OneCellAnchor):
        raise ConversionError(f"Unsupported anchor type: {type(anchor).__name__}")

    from_marker = clone_marker(anchor._from)
    try:
        size = size_from_one_cell_anchor(anchor, _fallback_pixels(image))
    except AnchorConversionError as exc:
        raise ConversionError(str(exc)) from exc

    to_marker = AnchorMarker(
        col=from_marker.col,
        row=from_marker.row,
        colOff=(from_marker.colOff or 0) + size.cx,
        rowOff=(from_marker.rowOff or 0) + size.cy,
    )

    edit_as = getattr(anchor, "editAs", "oneCell")
    new_anchor = TwoCellAnchor(editAs=edit_as, _from=from_marker, to=to_marker)
    transfer_anchor_payload(anchor, new_anchor)

    image.anchor = new_anchor
    image.width, image.height = emu_to_pixels(size.cx), emu_to_pixels(size.cy)


def _convert_one_image_to_embedded(worksheet, image: Image) -> None:
    anchor = image.anchor
    if isinstance(anchor, OneCellAnchor):
        return
    if isinstance(anchor, str):
        raise ConversionError(
            "Cannot convert images that still use string anchors; save and reload the workbook first."
        )
    if not isinstance(anchor, TwoCellAnchor):
        raise ConversionError(f"Unsupported anchor type: {type(anchor).__name__}")

    from_marker = clone_marker(anchor._from)
    try:
        size = size_from_two_cell_anchor(worksheet, anchor, _fallback_pixels(image))
    except AnchorConversionError as exc:
        raise ConversionError(str(exc)) from exc

    new_anchor = OneCellAnchor(_from=from_marker, ext=size)
    transfer_anchor_payload(anchor, new_anchor)

    image.anchor = new_anchor
    image.width, image.height = emu_to_pixels(size.cx), emu_to_pixels(size.cy)
