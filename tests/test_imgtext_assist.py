import copy
import json
import zipfile

import pytest
from PIL import Image, ImageDraw, ImageFont

from pptx_finder import imgtext_assist, imgtext_ocr
from pptx_finder.imgtext_assist_render import font_path
from pptx_finder.imgtext_ops import apply_ops
from pptx_finder.hub_library.library import PptutorError


@pytest.fixture
def candidate_seed():
    return {"img_w": 800, "img_h": 450, "font": "Microsoft YaHei", "elements": [
        {"id": "s1", "type": "text", "bbox": [20, 20, 250, 60], "text": "无线算法", "color": "#202020", "bold": False},
        {"id": "s2", "type": "text", "bbox": [20, 80, 250, 120], "text": "低置信文字", "color": "#202020", "bold": False,
         "candidateStatus": "needs_confirmation", "reviewReasons": ["低置信 OCR"]}]}


@pytest.mark.parametrize("ops", [{"d": [99]}, {"x": ["s3"]}, {"attr": {"1": {"size": 50}}},
    {"bbox": {"1": [-1, 0, 50, 50]}}, {"merge": [[1, 2], [1, 2]]}, {"merge": [[1, 1]]},
    {"c": [[1, 1, 30, 30, 4, "#FF0000"]]}, {"p": {"s1": "missing"}},
    {"d": [1], "fix": {"1": "冲突"}}, {"t": [[0, 0, 20, 20, ""]]},
    {"whatever": []}, {"bbox": {"1": [0, 0, float("nan"), 50]}}])
def test_invalid_ops_rejected(candidate_seed, ops):
    with pytest.raises(PptutorError) as caught:
        apply_ops(candidate_seed, ops)
    assert caught.value.code == "INVALID_OPS"


def test_deltas_keep_seed_and_apply_corrections(candidate_seed):
    saved = copy.deepcopy(candidate_seed)
    value = apply_ops(candidate_seed, {"fix": {"2": "已确认文字"}, "b": [1],
        "g": [[300, 100, 500, 300, "流程图"]], "t": [[20, 150, 230, 190, "漏检新增文字"]]})
    assert candidate_seed == saved
    assert value["elements"][1]["text"] == "已确认文字"
    assert value["elements"][1]["candidateStatus"] == "confirmed"
    assert value["elements"][0]["bold"] is True
    assert len(value["elements"]) == 4


def test_locked_text_inventory(candidate_seed):
    value = apply_ops(candidate_seed, {"x": [1], "d": [2]})
    assert len(value["lockedTexts"]) == 2
    assert value["elements"][0]["type"] == "text_in_graphic"


def test_seed_white_text_on_red_is_not_red(tmp_path, monkeypatch, qapp):
    source = tmp_path / "red.png"
    image = Image.new("RGB", (600, 200), "white")
    draw = ImageDraw.Draw(image)
    font = ImageFont.truetype(str(font_path(bold=True)[0]), 36)
    box = draw.textbbox((100, 60), "模态演进", font=font)
    draw.rectangle((90, box[1] - 3, box[2] + 10, box[3] + 3), fill="#B50605")
    draw.text((100, 60), "模态演进", font=font, fill="white")
    image.save(source)
    monkeypatch.setattr(imgtext_ocr, "recognize_one", lambda _: [
        {"text": "模态演进", "box": list(draw.textbbox((100, 60), "模态演进", font=font)), "score": 0.99}])
    imgtext_assist.seed(source, tmp_path / "work")
    value = json.loads((tmp_path / "work/elements.seed.json").read_text("utf-8"))
    colour = value["elements"][0]["color"]
    assert all(int(colour[i:i+2], 16) > 220 for i in (1, 3, 5)), colour


@pytest.fixture
def seeded(tmp_path, monkeypatch, qapp):
    source = tmp_path / "original.png"
    image = Image.new("RGB", (800, 450), "white")
    draw = ImageDraw.Draw(image)
    font = ImageFont.truetype(str(font_path()[0]), 32)
    draw.text((20, 20), "无线算法", fill="black", font=font)
    draw.text((20, 80), "低置信文字", fill="black", font=font)
    image.save(source)
    rows = [{"text": "无线算法", "box": [20, 25, 160, 65], "score": 0.99},
            {"text": "低置信文字", "box": [20, 85, 200, 125], "score": 0.2},
            {"text": "竖排", "box": [500, 100, 515, 200], "score": 0.8}]
    monkeypatch.setattr(imgtext_ocr, "recognize_one", lambda _: rows)
    work = tmp_path / "work"
    result = imgtext_assist.seed(source, work)
    return work, result


def test_seed_keeps_low_confidence_and_vertical(seeded):
    work, result = seeded
    value = json.loads((work / "elements.seed.json").read_text("utf-8"))
    assert result["candidateCount"] == 3
    assert value["elements"][1]["candidateStatus"] == "needs_confirmation"
    assert value["elements"][2]["text"] == "竖排"
    assert (work / "seed-preview.png").is_file()


def test_source_and_seed_tampering_rejected(seeded):
    work, result = seeded
    with pytest.raises(PptutorError) as caught:
        imgtext_assist.build(work, {}, seed_hash="old")
    assert caught.value.code == "SEED_CHANGED"
    (work / "source.png").write_bytes(b"changed")
    with pytest.raises(PptutorError) as caught:
        imgtext_assist.build(work, {})
    assert caught.value.code == "SEED_CHANGED"


def test_build_native_text_font_triple_and_revision(seeded, monkeypatch):
    work, _ = seeded

    def fake_cutout(source, destination, elements, **kwargs):
        destination.mkdir(parents=True)
        for name in ("base", "clean", "mask"):
            Image.new("RGB", (800, 450), "white").save(destination / (name + ".png"))
        return {"base": str(destination / "base.png"), "clean": str(destination / "clean.png"),
                "mask": str(destination / "mask.png"), "graphics": [], "reviewItems": []}

    monkeypatch.setattr(imgtext_ocr, "assist_cutout", fake_cutout)
    first = imgtext_assist.build(work, {"fix": {"2": "确认文字"}, "x": [3]})
    assert first["lockedTexts"][0]["text"] == "竖排"
    with zipfile.ZipFile(first["pptx"]) as archive:
        xml = archive.read("ppt/slides/slide1.xml").decode("utf-8")
    assert "确认文字" in xml and "<a:latin" in xml and "<a:ea" in xml and "<a:cs" in xml
    assert first["previewKind"] == "PIL approximation"
    second = imgtext_assist.build(work, {})
    assert first["pptx"] != second["pptx"] and second["mode"] == "image_fallback"
    assert second["reviewItems"]


def _tight_lines(tmp_path, monkeypatch, *, pitch, rows):
    """Two dense lines; OCR boxes padded like the real detector (about 30% taller than ink)."""
    source = tmp_path / "dense.png"
    image = Image.new("RGB", (700, 200), "white")
    draw = ImageDraw.Draw(image)
    font = ImageFont.truetype(str(font_path()[0]), 20)
    draw.text((20, 40), "第一行文字密集排版", fill="black", font=font)
    draw.text((20, 40 + pitch), "第二行文字紧跟其后", fill="black", font=font)
    image.save(source)
    monkeypatch.setattr(imgtext_ocr, "recognize_one", lambda _: rows)
    imgtext_assist.seed(source, tmp_path / "work")
    return json.loads((tmp_path / "work/elements.seed.json").read_text("utf-8"))["elements"]


def test_seed_ink_box_ignores_neighbour_strokes(tmp_path, monkeypatch, qapp):
    font = ImageFont.truetype(str(font_path()[0]), 20)
    ink = font.getbbox("第一行文字密集排版")
    top, bottom = 40 + ink[1], 40 + ink[3]
    # The detector pads each line by ~5px, so with a 24px pitch each box reaches
    # into the strokes of the neighbouring line.
    rows = [{"text": "第一行文字密集排版", "box": [18, top - 5, 210, bottom + 5], "score": 0.99},
            {"text": "第二行文字紧跟其后", "box": [18, top + 24 - 5, 210, bottom + 24 + 5], "score": 0.99}]
    first, second = _tight_lines(tmp_path, monkeypatch, pitch=24, rows=rows)
    assert abs(first["bbox"][1] - top) <= 1 and abs(first["bbox"][3] - bottom) <= 1, first["bbox"]
    assert abs(second["bbox"][1] - (top + 24)) <= 1, second["bbox"]
    assert first["bbox"][3] <= second["bbox"][1]


def test_seed_keeps_gapped_glyph_rows_inside_one_line(tmp_path, monkeypatch, qapp):
    """A glyph such as 「二」 has blank rows inside it; those are not a neighbour line."""
    source = tmp_path / "two.png"
    image = Image.new("RGB", (300, 120), "white")
    draw = ImageDraw.Draw(image)
    font = ImageFont.truetype(str(font_path()[0]), 40)
    draw.text((20, 30), "二三", fill="black", font=font)
    image.save(source)
    ink = draw.textbbox((20, 30), "二三", font=font)
    monkeypatch.setattr(imgtext_ocr, "recognize_one", lambda _: [
        {"text": "二三", "box": [ink[0] - 4, ink[1] - 6, ink[2] + 4, ink[3] + 6], "score": 0.99}])
    imgtext_assist.seed(source, tmp_path / "work")
    box = json.loads((tmp_path / "work/elements.seed.json").read_text("utf-8"))["elements"][0]["bbox"]
    assert abs(box[1] - ink[1]) <= 1 and abs(box[3] - ink[3]) <= 1, (box, ink)


def test_seed_drops_a_duplicate_detection_of_the_same_pixels(tmp_path, monkeypatch, qapp):
    font = ImageFont.truetype(str(font_path()[0]), 20)
    ink = font.getbbox("第一行文字密集排版")
    whole = [18, 40 + ink[1] - 3, 210, 40 + ink[3] + 3]
    rows = [{"text": "第一行文字密集排版", "box": whole, "score": 0.95},
            {"text": "第一行", "box": [18, whole[1], 80, whole[3]], "score": 0.97}]
    elements = _tight_lines(tmp_path, monkeypatch, pitch=60, rows=rows)
    assert [e["text"] for e in elements] == ["第一行文字密集排版"]


def _turned_label(text, angle, size=22):
    from pptx_finder.imgtext_assist_render import font_path as fp
    font = ImageFont.truetype(str(fp()[0]), size)
    b = font.getbbox(text)
    flat = Image.new("RGB", (b[2] - b[0] + 8, b[3] - b[1] + 8), "white")
    ImageDraw.Draw(flat).text((4 - b[0], 4 - b[1]), text, fill="black", font=font)
    return flat.rotate(angle, expand=True, fillcolor="white")


@pytest.mark.parametrize("angle, expected", [(90, "rot270"), (-90, "rot90")])
def test_turned_axis_title_is_typed_as_one_turned_line(angle, expected):
    from pptx_finder.imgtext_assist_render import vertical_orientation
    image = _turned_label("AIME 准确率(log)", angle)
    box = [0, 0, image.width, image.height]
    assert vertical_orientation(image, box, "AIME 准确率(log)", (255, 255, 255)) == expected


def test_stacked_chinese_column_stays_stacked():
    from pptx_finder.imgtext_assist_render import vertical_orientation
    image = Image.new("RGB", (40, 100), "white")
    font = ImageFont.truetype(str(font_path()[0]), 30)
    draw = ImageDraw.Draw(image)
    draw.text((5, 5), "频", fill="black", font=font)
    draw.text((5, 50), "点", fill="black", font=font)
    assert vertical_orientation(image, [0, 0, 40, 100], "频点", (255, 255, 255)) == "stack"
    assert vertical_orientation(image, [0, 0, 40, 30], "频点", (255, 255, 255)) is None


def test_turned_line_shape_is_rotated_about_the_ink_centre():
    import re as _re
    from pptx_finder.imgtext_assist_render import _text, layout
    doc = {"font": "Microsoft YaHei", "elements": [
        {"id": "s1", "type": "text", "bbox": [100, 50, 122, 250], "text": "AIME 准确率(log)",
         "color": "#202020", "bold": False, "orientation": "rot270"}]}
    (e,), _ = layout(doc)
    assert e["rotation"] == 270 and len(e["lines"]) == 1
    xml = _text(10, e, 6350)
    rot, x, y, cx, cy = map(int, _re.search(
        r'<a:xfrm rot="(\d+)"><a:off x="(-?\d+)" y="(-?\d+)"/><a:ext cx="(\d+)" cy="(\d+)"/>', xml).groups())
    assert rot == 16200000
    # The turned box must straddle the source ink column and its long side must match the column height.
    centre_x, centre_y = (x + cx / 2) / 6350, (y + cy / 2) / 6350
    assert abs(centre_y - 150) <= 2
    assert 100 - 15 <= centre_x <= 122 + 15
    assert abs(cx / 6350 - 202) <= 2


def test_neighbour_trim_never_leaves_less_than_half_the_line():
    from pptx_finder.imgtext_assist_render import _own_rows
    # Small blurry text: only a faint 5-row sliver of the line passes the ink
    # threshold below a 3-row edge band. Trimming would shrink a 16 px line to 5.
    rows = [0, 1, 2] + list(range(10, 15))
    assert _own_rows(rows, 20) == (10, 15)
    assert _own_rows(rows, 20, min_span=8) == (0, 15)


def test_font_fit_allows_one_pixel_for_a_different_source_font(tmp_path):
    from pptx_finder.imgtext_assist_render import _fit, font_path
    path, _ = font_path()
    # Measured ink of a 9-10 px source line is 9 rows; YaHei 8 draws it 10 rows tall.
    assert _fit("HANDBOOK_MANIFEST.sha256", path, 148, 9).size >= 8
