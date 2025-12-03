from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor, TwoCellAnchor
from openpyxl.utils.units import EMU_to_pixels
from PIL import Image as PILImage

from excel_image_converter import (
    convert_embedded_to_floating,
    convert_floating_to_embedded,
    dispimg,
)
from excel_image_converter._anchors import (
    coordinate_from_marker,
    emu_to_pixels,
    size_from_one_cell_anchor,
    size_from_two_cell_anchor,
)


@pytest.fixture
def image_factory(tmp_path: Path):
    def _create(name: str, size: tuple[int, int] = (40, 60), color: str = "blue") -> Path:
        path = tmp_path / name
        PILImage.new("RGB", size, color=color).save(path)
        return path

    return _create


def test_convert_embedded_to_floating_preserves_size(tmp_path: Path, image_factory):
    image_path = image_factory("embedded.png", (48, 32), "red")

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Embedded"
    sheet.add_image(OpenpyxlImage(image_path), "B2")
    workbook_path = tmp_path / "embedded.xlsx"
    workbook.save(workbook_path)
    workbook.close()

    loaded = load_workbook(workbook_path)
    sheet_loaded = loaded.active
    image = sheet_loaded._images[0]
    original_anchor = image.anchor
    original_size = original_anchor.ext

    convert_embedded_to_floating(loaded)

    converted_anchor = sheet_loaded._images[0].anchor
    assert isinstance(converted_anchor, TwoCellAnchor)
    assert converted_anchor._from.col == original_anchor._from.col
    assert converted_anchor._from.row == original_anchor._from.row
    assert converted_anchor.to.col == original_anchor._from.col
    assert converted_anchor.to.row == original_anchor._from.row
    assert converted_anchor.to.colOff - converted_anchor._from.colOff == original_size.cx
    assert converted_anchor.to.rowOff - converted_anchor._from.rowOff == original_size.cy
    assert image.width == EMU_to_pixels(original_size.cx)
    assert image.height == EMU_to_pixels(original_size.cy)

    loaded.close()


def test_convert_floating_to_embedded_resolves_span(tmp_path: Path, image_factory):
    image_path = image_factory("floating.png", (32, 48), "green")

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Floating"
    sheet.column_dimensions["B"].width = 12.0
    sheet.column_dimensions["C"].width = 18.5
    sheet.row_dimensions[2].height = 24.0
    sheet.row_dimensions[3].height = 28.0

    excel_image = OpenpyxlImage(image_path)
    start = AnchorMarker(col=1, row=1, colOff=0, rowOff=0)
    end = AnchorMarker(col=3, row=3, colOff=0, rowOff=0)
    excel_image.anchor = TwoCellAnchor(editAs="oneCell", _from=start, to=end)
    sheet.add_image(excel_image)

    workbook_path = tmp_path / "floating.xlsx"
    workbook.save(workbook_path)
    workbook.close()

    loaded = load_workbook(workbook_path)
    sheet_loaded = loaded.active
    image = sheet_loaded._images[0]
    original_anchor = image.anchor
    expected_size = size_from_two_cell_anchor(sheet_loaded, original_anchor, (image.width, image.height))

    convert_floating_to_embedded(loaded)

    converted_anchor = sheet_loaded._images[0].anchor
    assert converted_anchor.ext.cx == expected_size.cx
    assert converted_anchor.ext.cy == expected_size.cy
    assert converted_anchor._from.col == original_anchor._from.col
    assert converted_anchor._from.row == original_anchor._from.row
    assert image.width == EMU_to_pixels(expected_size.cx)
    assert image.height == EMU_to_pixels(expected_size.cy)

    loaded.close()


def test_dispimg_reports_positions(tmp_path: Path, image_factory):
    embedded_path = image_factory("embedded_disp.png", (36, 36), "purple")
    floating_path = image_factory("floating_disp.png", (24, 24), "orange")

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Images"

    # Embedded image at B2
    embedded_img = OpenpyxlImage(embedded_path)
    sheet.add_image(embedded_img, "B2")

    # Floating image across defined markers
    sheet.column_dimensions["C"].width = 14.0
    sheet.column_dimensions["D"].width = 16.0
    sheet.row_dimensions[3].height = 22.0
    sheet.row_dimensions[4].height = 27.0

    floating_img = OpenpyxlImage(floating_path)
    from_marker = AnchorMarker(col=2, row=2, colOff=9525, rowOff=9525 * 2)
    to_marker = AnchorMarker(col=3, row=4, colOff=9525 * 3, rowOff=9525 * 4)
    floating_img.anchor = TwoCellAnchor(editAs="oneCell", _from=from_marker, to=to_marker)
    sheet.add_image(floating_img)

    workbook_path = tmp_path / "mixed.xlsx"
    workbook.save(workbook_path)
    workbook.close()

    loaded = load_workbook(workbook_path)
    sheet_loaded = loaded.active
    info_entries = dispimg(loaded)

    assert len(info_entries) == 2
    by_type = {entry.anchor_type: entry for entry in info_entries}
    assert "embedded" in by_type and "floating" in by_type

    embedded_entry = by_type["embedded"]
    floating_entry = by_type["floating"]

    embedded_image = next(img for img in sheet_loaded._images if isinstance(img.anchor, OneCellAnchor))
    floating_image = next(img for img in sheet_loaded._images if isinstance(img.anchor, TwoCellAnchor))

    embedded_size = size_from_one_cell_anchor(embedded_image.anchor, (embedded_image.width, embedded_image.height))
    floating_size = size_from_two_cell_anchor(sheet_loaded, floating_image.anchor, (floating_image.width, floating_image.height))

    assert embedded_entry.from_cell == coordinate_from_marker(embedded_image.anchor._from)
    assert embedded_entry.to_cell == embedded_entry.from_cell
    assert embedded_entry.width == EMU_to_pixels(embedded_size.cx)
    assert embedded_entry.height == EMU_to_pixels(embedded_size.cy)

    assert floating_entry.from_cell == coordinate_from_marker(floating_image.anchor._from)
    assert floating_entry.to_cell == coordinate_from_marker(floating_image.anchor.to)
    assert floating_entry.width == EMU_to_pixels(floating_size.cx)
    assert floating_entry.height == EMU_to_pixels(floating_size.cy)
    assert floating_entry.from_row_offset == emu_to_pixels(floating_image.anchor._from.rowOff or 0)
    assert floating_entry.from_col_offset == emu_to_pixels(floating_image.anchor._from.colOff or 0)
    assert floating_entry.to_row_offset == emu_to_pixels(floating_image.anchor.to.rowOff or 0)
    assert floating_entry.to_col_offset == emu_to_pixels(floating_image.anchor.to.colOff or 0)

    loaded.close()
