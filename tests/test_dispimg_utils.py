import base64

from dispimg_utils import DISPIMGParser, ImageExtractor

# Minimal 1x1 PNG image encoded as base64 (transparent pixel)
SAMPLE_PNG_BASE64 = (
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/xcAAgMBApfdlQAAAABJRU5ErkJggg=="
)
SAMPLE_PNG_BYTES = base64.b64decode(SAMPLE_PNG_BASE64)


def test_parse_dispimg_formula_handles_spacing_quotes_and_case():
    formula = '  dispimg(\"example.png\" , 120 , 240 , \"png\" )  '
    parsed = DISPIMGParser.parse_dispimg_formula(formula)

    assert parsed == {
        'image_ref': 'example.png',
        'width': '120',
        'height': '240',
        'format': 'png'
    }

    # Single quotes and embedded double quotes
    formula_with_quotes = "=DISPIMG('folder/image ""with"" spaces.jpg', '300', '150', 'jpeg')"
    parsed_with_quotes = DISPIMGParser.parse_dispimg_formula(formula_with_quotes)

    assert parsed_with_quotes['image_ref'] == 'folder/image "with" spaces.jpg'
    assert parsed_with_quotes['width'] == '300'
    assert parsed_with_quotes['height'] == '150'
    assert parsed_with_quotes['format'] == 'jpeg'


def test_create_dispimg_formula_round_trip():
    image_ref = 'data:image/png;base64,ABC123=='
    formula = DISPIMGParser.create_dispimg_formula(image_ref, width=80, height=60, format_type='png')

    parsed = DISPIMGParser.parse_dispimg_formula(formula)
    assert parsed is not None
    assert parsed['image_ref'] == image_ref
    assert parsed['width'] == '80'
    assert parsed['height'] == '60'
    assert parsed['format'] == 'png'

    minimal_formula = DISPIMGParser.create_dispimg_formula('simple.png')
    parsed_minimal = DISPIMGParser.parse_dispimg_formula(minimal_formula)
    assert parsed_minimal == {
        'image_ref': 'simple.png',
        'width': None,
        'height': None,
        'format': None
    }


def test_parse_dispimg_formula_invalid_inputs():
    assert DISPIMGParser.parse_dispimg_formula('=SUM(A1:A2)') is None
    assert DISPIMGParser.parse_dispimg_formula('=DISPIMG()') is None
    assert DISPIMGParser.parse_dispimg_formula('') is None
    assert DISPIMGParser.parse_dispimg_formula(None) is None  # type: ignore[arg-type]

    # Unbalanced quotes should fail gracefully
    assert DISPIMGParser.parse_dispimg_formula('=DISPIMG("missing quote, 100)') is None


def test_image_extractor_creates_dispimg_formula(tmp_path):
    media_dir = tmp_path / 'xl' / 'media'
    media_dir.mkdir(parents=True)
    image_path = media_dir / 'pixel.png'
    image_path.write_bytes(SAMPLE_PNG_BYTES)

    extractor = ImageExtractor(str(tmp_path))
    formula = extractor.create_dispimg_formula_from_image(str(image_path), width=32, height=32)

    assert formula is not None
    parsed = DISPIMGParser.parse_dispimg_formula(formula)
    assert parsed is not None
    assert parsed['width'] == '32'
    assert parsed['height'] == '32'
    assert parsed['format'] == 'png'
    assert parsed['image_ref'].startswith('data:image/png;base64,')

    encoded = parsed['image_ref'].split(',', 1)[1]
    assert base64.b64decode(encoded) == SAMPLE_PNG_BYTES


def test_generate_dispimg_formulas_collects_all_images(tmp_path):
    media_dir = tmp_path / 'xl' / 'media'
    media_dir.mkdir(parents=True)

    first_image = media_dir / 'first.png'
    second_image = media_dir / 'second.png'
    first_image.write_bytes(SAMPLE_PNG_BYTES)
    second_image.write_bytes(SAMPLE_PNG_BYTES)

    extractor = ImageExtractor(str(tmp_path))
    formulas = extractor.generate_dispimg_formulas(width=16, height=24)

    assert len(formulas) == 2
    names = {entry['name'] for entry in formulas}
    assert names == {'first.png', 'second.png'}

    for entry in formulas:
        assert entry['format'] == 'png'
        assert entry['width'] == 16
        assert entry['height'] == 24
        parsed = DISPIMGParser.parse_dispimg_formula(entry['formula'])
        assert parsed is not None
        assert parsed['format'] == 'png'
        payload = parsed['image_ref'].split(',', 1)[1]
        assert base64.b64decode(payload) == SAMPLE_PNG_BYTES
