from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import List, Literal, Sequence

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, TwoCellAnchor

from ._anchors import (
    coordinate_from_marker,
    emu_to_pixels,
    size_from_one_cell_anchor,
    size_from_two_cell_anchor,
)


@dataclass(frozen=True)
class ImageInfo:
    sheet: str
    index: int
    anchor_type: Literal["embedded", "floating", "coordinate", "unknown"]
    from_cell: str
    from_row_offset: int
    from_col_offset: int
    to_cell: str | None
    to_row_offset: int | None
    to_col_offset: int | None
    width: int
    height: int


def dispimg(workbook_or_path: Workbook | str | Path, print_output: bool = False) -> List[ImageInfo]:
    """Collect image positioning information for the workbook.

    :param workbook_or_path: A loaded :class:`Workbook` instance or a path to an Excel file.
    :param print_output: When ``True`` the collected information is printed in a tabular form.
    :returns: A list of :class:`ImageInfo` entries, one per image.
    """
    close_workbook = False
    if isinstance(workbook_or_path, (str, Path)):
        workbook = load_workbook(workbook_or_path)
        close_workbook = True
    else:
        workbook = workbook_or_path

    try:
        entries: List[ImageInfo] = []
        for sheet in workbook.worksheets:
            for index, image in enumerate(sheet._images, start=1):
                info = _image_info(sheet, index, image)
                entries.append(info)

        if print_output:
            _print_entries(entries)

        return entries
    finally:
        if close_workbook:
            workbook.close()


def _image_pixels(image: Image) -> tuple[int, int]:
    width = int(round(getattr(image, "width", 0))) or 1
    height = int(round(getattr(image, "height", 0))) or 1
    return width, height


def _image_info(worksheet, index: int, image: Image) -> ImageInfo:
    anchor = image.anchor
    if isinstance(anchor, OneCellAnchor):
        return _from_one_cell_anchor(worksheet, index, image, anchor)
    if isinstance(anchor, TwoCellAnchor):
        return _from_two_cell_anchor(worksheet, index, image, anchor)
    if isinstance(anchor, str):
        width, height = _image_pixels(image)
        return ImageInfo(
            sheet=worksheet.title,
            index=index,
            anchor_type="coordinate",
            from_cell=anchor,
            from_row_offset=0,
            from_col_offset=0,
            to_cell=anchor,
            to_row_offset=height,
            to_col_offset=width,
            width=width,
            height=height,
        )

    return ImageInfo(
        sheet=worksheet.title,
        index=index,
        anchor_type="unknown",
        from_cell="",
        from_row_offset=0,
        from_col_offset=0,
        to_cell=None,
        to_row_offset=None,
        to_col_offset=None,
        width=int(round(getattr(image, "width", 0))) or 0,
        height=int(round(getattr(image, "height", 0))) or 0,
    )


def _from_one_cell_anchor(worksheet, index: int, image: Image, anchor: OneCellAnchor) -> ImageInfo:
    size = size_from_one_cell_anchor(anchor, _image_pixels(image))

    width_px = emu_to_pixels(size.cx)
    height_px = emu_to_pixels(size.cy)
    from_row_offset = emu_to_pixels(anchor._from.rowOff or 0)
    from_col_offset = emu_to_pixels(anchor._from.colOff or 0)
    to_row_offset = emu_to_pixels((anchor._from.rowOff or 0) + size.cy)
    to_col_offset = emu_to_pixels((anchor._from.colOff or 0) + size.cx)

    return ImageInfo(
        sheet=worksheet.title,
        index=index,
        anchor_type="embedded",
        from_cell=coordinate_from_marker(anchor._from),
        from_row_offset=from_row_offset,
        from_col_offset=from_col_offset,
        to_cell=coordinate_from_marker(anchor._from),
        to_row_offset=to_row_offset,
        to_col_offset=to_col_offset,
        width=width_px,
        height=height_px,
    )


def _from_two_cell_anchor(worksheet, index: int, image: Image, anchor: TwoCellAnchor) -> ImageInfo:
    size = size_from_two_cell_anchor(worksheet, anchor, _image_pixels(image))

    width_px = emu_to_pixels(size.cx)
    height_px = emu_to_pixels(size.cy)

    from_row_offset = emu_to_pixels(anchor._from.rowOff or 0)
    from_col_offset = emu_to_pixels(anchor._from.colOff or 0)

    if anchor.to is not None:
        to_row_offset = emu_to_pixels(anchor.to.rowOff or 0)
        to_col_offset = emu_to_pixels(anchor.to.colOff or 0)
        to_cell = coordinate_from_marker(anchor.to)
    else:
        to_row_offset = None
        to_col_offset = None
        to_cell = None

    return ImageInfo(
        sheet=worksheet.title,
        index=index,
        anchor_type="floating",
        from_cell=coordinate_from_marker(anchor._from),
        from_row_offset=from_row_offset,
        from_col_offset=from_col_offset,
        to_cell=to_cell,
        to_row_offset=to_row_offset,
        to_col_offset=to_col_offset,
        width=width_px,
        height=height_px,
    )


def _print_entries(entries: Sequence[ImageInfo]) -> None:
    if not entries:
        print("No images found.")
        return

    header = (
        "Sheet",
        "#",
        "Type",
        "From",
        "From offset (r,c)",
        "To",
        "To offset (r,c)",
        "Size (w x h px)",
    )
    print("\t".join(header))
    for entry in entries:
        from_offsets = f"{entry.from_row_offset},{entry.from_col_offset}"
        if entry.to_cell:
            to_offsets = f"{entry.to_row_offset},{entry.to_col_offset}"
            to_cell = entry.to_cell
        else:
            to_offsets = "-"
            to_cell = "-"

        print(
            "\t".join(
                (
                    entry.sheet,
                    str(entry.index),
                    entry.anchor_type,
                    entry.from_cell,
                    from_offsets,
                    to_cell,
                    to_offsets,
                    f"{entry.width}x{entry.height}",
                )
            )
        )
