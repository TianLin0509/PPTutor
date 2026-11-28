"""PIL preview and editable OOXML assembly without python-pptx in the base app."""
from __future__ import annotations

import io
import os
import re
import zipfile
from collections import Counter
from statistics import median
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr

from PIL import Image, ImageChops, ImageDraw, ImageFont, ImageStat

from .config import resource_path


def measure_ink(image, box):
    """Use the inside majority, not an outside ring that can cross a card edge.

    Group nearby gradient/JPEG colors before counting. White-on-red and
    black-on-white follow the same rule; no assumption that text is dark.
    """
    own_min = MIN_OWN_SHARE * (box[3] - box[1])
    box = [max(0, box[0] - 2), max(0, box[1] - 2),
           min(image.width, box[2] + 2), min(image.height, box[3] + 2)]
    crop = image.crop(box).convert("RGB")
    pixels = list(crop.get_flattened_data())
    if not pixels:
        return None
    buckets = Counter(tuple(c // 16 for c in p) for p in pixels)
    dominant = buckets.most_common(1)[0][0]
    background_pixels = [p for p in pixels if tuple(c // 16 for c in p) == dominant]
    background = tuple(round(median(p[c] for p in background_pixels)) for c in range(3))
    distances = [sum((p[c] - background[c]) ** 2 for c in range(3)) for p in pixels]
    far = sorted(distances)[max(0, len(distances) - 1 - len(distances) // 100)]
    if far < 900:
        return None
    core = [p for p, distance in zip(pixels, distances) if distance >= far * 0.65]
    ink = tuple(round(median(p[c] for p in core)) for c in range(3))
    foreground = [(i % crop.width, i // crop.width) for i, distance in enumerate(distances) if distance > far * 0.3]
    top, bottom = _own_rows([y for _, y in foreground], crop.height, own_min)
    foreground = [(x, y) for x, y in foreground if top <= y < bottom]
    tight = [box[0] + min(x for x, _ in foreground), box[1] + min(y for _, y in foreground),
             box[0] + max(x for x, _ in foreground) + 1, box[1] + max(y for _, y in foreground) + 1]
    return tight, ink, background


#: 贴着裁剪框上下边、和本行之间隔着空白行的墨迹带，高度不超过本行这个比例时，
#: 判为邻行（或邻近图形）探进来的笔画，不算本行。
#: 识别框普遍比字高出两三成（实测墨高/框高中位 0.74），行距紧时上下行的笔画会
#: 探进框里；连同它们一起量，墨迹框就被撑高，文字按撑高后的顶边落位，整行上移、
#: 压住上一行，回图后两行都读不出来。字内的空白行（「二」「三」）离裁剪边有
#: 识别框自带的留白，不贴边，不受影响。
NEIGHBOUR_BAND_RATIO = 0.6

#: 切掉邻行笔画后，本行至少还要占识别框高度的这个比例，否则不切。
#: 字小又糊、行距只有一两像素时，邻行笔画和本行上半截连成一条贴边墨迹带，
#: 照切会把本行切掉一半（实测 16 像素高的框只剩 5 像素，字号从 5 掉到 4，回图读不出）。
#: 误切的实测在 0.31–0.33；该切的最低见过 0.48（带上标公式的行，识别框被上标撑高），
#: 取两者之间。
MIN_OWN_SHARE = 0.45


def _own_rows(rows, height, min_span=0):
    """Return [top, bottom) of the ink rows that belong to this line."""
    if not rows:
        return 0, height
    filled = sorted(set(rows))
    bands = [[filled[0], filled[0] + 1]]
    for y in filled[1:]:
        if y == bands[-1][1]:
            bands[-1][1] = y + 1
        else:
            bands.append([y, y + 1])
    while len(bands) > 1:
        def rest(b):
            return b[-1][1] - b[0][0]
        first, last = bands[0], bands[-1]
        if (first[0] == 0 and first[1] - first[0] <= NEIGHBOUR_BAND_RATIO * rest(bands[1:])
                and rest(bands[1:]) >= min_span):
            bands.pop(0)
        elif (last[1] == height and last[1] - last[0] <= NEIGHBOUR_BAND_RATIO * rest(bands[:-1])
                and rest(bands[:-1]) >= min_span):
            bands.pop()
        else:
            break
    return bands[0][0], bands[-1][1]


def font_path(family="Microsoft YaHei", bold=False):
    fonts = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"
    names = {"Microsoft YaHei": "msyhbd.ttc" if bold else "msyh.ttc",
             "微软雅黑": "msyhbd.ttc" if bold else "msyh.ttc",
             "Arial": "arialbd.ttf" if bold else "arial.ttf"}
    if family in names and (fonts / names[family]).is_file():
        return fonts / names[family], family
    if os.name == "nt":
        import winreg
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts") as key:
            i = 0
            while True:
                try:
                    name, value, _ = winreg.EnumValue(key, i)
                except OSError:
                    break
                i += 1
                if name.lower().split(" (")[0] == family.lower() and (fonts / value).is_file():
                    return fonts / value, family
    for filename in ("msyh.ttc", "msyh.ttf"):
        if (fonts / filename).is_file():
            return fonts / filename, "Microsoft YaHei"
    raise ValueError("未找到微软雅黑字体，请安装字体后重试")


#: 按墨迹高度定字号时多给的 1 像素。原稿字体和微软雅黑的下沉部分、取整不同，
#: 墨迹量出来 9 像素的一行西文，雅黑 8 号就画 10 像素高；不给这 1 像素，
#: 字号会被压到 7，小字回图后读不出（实测 HANDBOOK_MANIFEST.sha256 整行丢）。
FIT_SLACK_PX = 1


def _fit(text, path, width, height):
    low, high = 1, max(4, int(height * 4))
    while low < high:
        mid = (low + high + 1) // 2
        font = ImageFont.truetype(str(path), mid)
        b = font.getbbox(text or "字")
        if b[2] - b[0] <= width and b[3] - b[1] <= height + FIT_SLACK_PX:
            low = mid
        else:
            high = mid - 1
    return ImageFont.truetype(str(path), low)


#: 竖条文字框（高 ≥ 宽的这个倍数）才判断排法。
VERTICAL_ASPECT = 1.5


def _ink_mask(image, background):
    grey = image.convert("L")
    level = sum(background) / 3
    return grey.point(lambda v: 255 if abs(v - level) > 48 else 0)


def _similarity(a, b):
    """Mean-centred correlation of two lightly blurred ink masks of the same size."""
    from PIL import ImageFilter
    pa = list(a.filter(ImageFilter.BoxBlur(1)).get_flattened_data())
    pb = list(b.filter(ImageFilter.BoxBlur(1)).get_flattened_data())
    ma, mb = sum(pa) / len(pa), sum(pb) / len(pb)
    dot = sum((x - ma) * (y - mb) for x, y in zip(pa, pb))
    norm = (sum((x - ma) ** 2 for x in pa) * sum((y - mb) ** 2 for y in pb)) ** 0.5
    return dot / norm if norm else 0.0


#: 竖条里拉丁字母和数字占到这个比例，才当作「整行转了 90 度」。
#: 竖着一个个摆正的西文在幻灯片里几乎见不到，转 90 度的坐标轴标题却很常见
#: （「AIME 准确率(log)」）；纯中文竖条两种写法都有（表头「频/点」多是逐字摆正），
#: 这时保持原来的逐字摆正，不冒误判的险。
#: 按像素模板区分「逐字摆正」和「整行转向」试过，不可靠：同一条坐标轴标题，
#: 逐字摆正的模板得分反而最高（0.34 对 0.27），因为模板的笔画粗细、字距和原稿对不上。
#: 模板只用来分「从下往上」还是「从上往下」——两者是同一串字形的镜像，比较稳。
ROTATED_LATIN_SHARE = 0.3


def _candidate(text, path, width, height, orientation):
    """White-on-black mask of how `text` would look in a width x height box."""
    canvas = Image.new("L", (width, height), 0)
    if orientation == "stack":
        pitch = height / len(text)
        font = min((_fit(c, path, width, pitch) for c in text), key=lambda f: f.size)
        draw = ImageDraw.Draw(canvas)
        for i, char in enumerate(text):
            b = font.getbbox(char)
            draw.text(((width - (b[2] - b[0])) / 2 - b[0], i * pitch + (pitch - (b[3] - b[1])) / 2 - b[1]),
                      char, fill=255, font=font)
        return canvas
    font = _fit(text, path, height, width)
    flat = Image.new("L", (height, width), 0)
    b = font.getbbox(text)
    ImageDraw.Draw(flat).text(((height - (b[2] - b[0])) / 2 - b[0], (width - (b[3] - b[1])) / 2 - b[1]),
                              text, fill=255, font=font)
    return flat.rotate(90 if orientation == "rot270" else -90, expand=True)


def vertical_orientation(image, box, text, background):
    """How a tall, narrow text box is written: 'stack' (upright characters one
    under another), 'rot270' (whole line turned to read bottom-to-top, the usual
    chart axis title) or 'rot90' (top-to-bottom).

    OCR returns all three as the same tall box with the same text, and typing
    the wrong one is very visible: an axis title like 「AIME 准确率(log)」 came
    out as a column of upright letters. Script decides stacked vs turned; the
    source pixels decide which way a turned line reads (see ROTATED_LATIN_SHARE).
    """
    x0, y0, x1, y1 = [int(round(v)) for v in box]
    width, height = x1 - x0, y1 - y0
    text = "".join(text.split())
    if len(text) < 2 or width < 4 or height < width * VERTICAL_ASPECT:
        return None
    latin = sum(1 for c in text if c.isascii() and c.isalnum())
    if latin < ROTATED_LATIN_SHARE * len(text):
        return "stack"
    source = _ink_mask(image.crop((x0, y0, x1, y1)), background)
    if not source.getbbox():
        return "rot270"
    path, _ = font_path()
    up = _similarity(source, _candidate(text, path, width, height, "rot270"))
    down = _similarity(source, _candidate(text, path, width, height, "rot90"))
    return "rot90" if down > up else "rot270"


def layout(document):
    output, reviews = [], []
    for element in document["elements"]:
        if element["type"] != "text":
            continue
        e = dict(element)
        path, family = font_path(document["font"], e.get("bold", False))
        if family != document["font"]:
            reviews.append({"id": e["id"], "reason": f"字体 {document['font']} 不可用，已回退 {family}"})
        x0, y0, x1, y1 = e["bbox"]
        orientation = e.get("orientation")
        rotated = orientation in ("rot90", "rot270") and "\n" not in e["text"]
        vertical = not rotated and len(e["text"]) > 1 and (
            orientation == "stack" or x1 - x0 < (y1 - y0) * 0.6) and "\n" not in e["text"]
        lines = e.get("lines")
        if rotated:
            lines = [{"text": e["text"], "bbox": [x0, y0, x1, y1]}]
            size = _fit(e["text"], path, y1 - y0, x1 - x0).size
        else:
            if not lines:
                strings = list(e["text"]) if vertical else e["text"].split("\n")
                pitch = (y1 - y0) / max(1, len(strings))
                lines = [{"text": text, "bbox": [x0, y0 + i * pitch, x1, y0 + (i + 1) * pitch]}
                         for i, text in enumerate(strings)]
            size = min(_fit(line["text"], path, line["bbox"][2] - line["bbox"][0],
                            line["bbox"][3] - line["bbox"][1]).size for line in lines)
        e.update(fontFamily=family, fontFile=str(path), fontPx=size, vertical=vertical, lines=lines,
                 rotation=({"rot270": 270, "rot90": 90}[orientation] if rotated else 0))
        output.append(e)
    return output, reviews


def preview(source, document, cutout, destination):
    image = Image.open(cutout["base"]).convert("RGB")
    for graphic in cutout["graphics"]:
        sprite = Image.open(graphic["asset"])
        image.paste(sprite, tuple(graphic["bbox"][:2]), sprite if sprite.mode == "RGBA" else None)
    draw = ImageDraw.Draw(image)
    for e in document["layout"]:
        font = ImageFont.truetype(e["fontFile"], e["fontPx"])
        if e.get("rotation"):
            x0, y0, x1, y1 = [int(round(v)) for v in e["bbox"]]
            b = font.getbbox(e["text"])
            flat = Image.new("L", (y1 - y0, x1 - x0), 0)
            ImageDraw.Draw(flat).text(((y1 - y0 - (b[2] - b[0])) / 2 - b[0], (x1 - x0 - (b[3] - b[1])) / 2 - b[1]),
                                      e["text"], fill=255, font=font)
            mask = flat.rotate(90 if e["rotation"] == 270 else -90, expand=True)
            image.paste(Image.new("RGB", mask.size, e.get("color") or "#202020"), (x0, y0), mask)
            continue
        for line in e["lines"]:
            x0, y0, x1, _ = line["bbox"]
            b = font.getbbox(line["text"])
            width = b[2] - b[0]
            align = e.get("align", "left")
            x = (x0 + x1 - width) / 2 if align == "center" else x1 - width if align == "right" else x0
            draw.text((x - b[0], y0 - b[1]), line["text"], font=font, fill=e.get("color") or "#202020")
    image.save(destination)
    return image


def pixel_gate(source, rebuilt, document, cutout):
    source = Image.open(source).convert("RGB")
    difference = ImageChops.difference(source, rebuilt)
    # Text rendering differences are expected; compare non-text pixels separately.
    mask = Image.new("L", source.size, 255)
    mask_draw = ImageDraw.Draw(mask)
    for e in document["layout"]:
        for line in e["lines"]:
            x0, y0, x1, y1 = line["bbox"]
            mask_draw.rectangle((max(0, x0 - 2), max(0, y0 - 2), x1 + 2, y1 + 2), fill=0)
    stats = ImageStat.Stat(difference, mask)
    nontext = sum(stats.mean) / 3 if stats.count[0] else 0.0
    issues, checks = [], []
    for e in document["layout"]:
        b = tuple(e["bbox"])
        original, generated = source.crop(b), rebuilt.crop(b)
        # A large loss of local contrast detects invisible/covered text; this is
        # a preview heuristic, not a claim of semantic OCR correctness.
        old = sum(ImageStat.Stat(original).stddev)
        new = sum(ImageStat.Stat(generated).stddev)
        ratio = new / old if old else 1.0
        checks.append({"id": e["id"], "kind": "text_contrast", "ratio": round(ratio, 4)})
        if old > 15 and ratio < 0.2:
            issues.append({"id": e["id"], "reason": "文字对比度明显丢失", "severity": "lost"})
        if e["fontPx"] < 3:
            issues.append({"id": e["id"], "reason": "字体缩小到 3 像素以下", "severity": "review"})
    if nontext > 3:
        issues.append({"reason": "非文字区差异偏大", "severity": "review", "meanAbsoluteDifference": round(nontext, 3)})
    return {"passed": not issues, "checks": checks, "issues": issues,
            "nonTextMeanAbsoluteDifference": round(nontext, 4), "previewKind": "PIL approximation",
            "meaning": "像素与布局初筛，非 PowerPoint 回图或文字准确率验收"}


def _picture(index, rid, name, box, scale):
    x0, y0, x1, y1 = box
    return (f'<p:pic><p:nvPicPr><p:cNvPr id="{index}" name={quoteattr(name)}/>'
        '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
        f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        f'<p:spPr><a:xfrm><a:off x="{round(x0*scale)}" y="{round(y0*scale)}"/>'
        f'<a:ext cx="{round((x1-x0)*scale)}" cy="{round((y1-y0)*scale)}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')


def _rotated_text(index, e, scale):
    """A whole line turned 90/270 degrees (chart axis titles).

    DrawingML stores the unrotated box and turns it about the box centre. The
    box is laid out as if the line were horizontal, then moved so that after
    the turn the ink centre lands on the source ink centre.
    """
    import math
    x0, y0, x1, y1 = e["bbox"]
    cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
    long_side = y1 - y0
    font = ImageFont.truetype(e["fontFile"], e["fontPx"])
    ascent, descent = font.getmetrics()
    b = font.getbbox(e["text"])
    width, height = long_side + 2, ascent + descent
    top = cy - (b[3] - b[1]) / 2 - b[1]          # unrotated frame, ink centred on cy
    dy = top + height / 2 - cy                   # box centre minus ink centre
    angle = math.radians(e["rotation"])
    centre = (cx - dy * math.sin(angle), cy + dy * math.cos(angle))
    left, top = centre[0] - width / 2, centre[1] - height / 2
    pt_per_pixel = scale / 12700
    size = max(100, round(e["fontPx"] * pt_per_pixel * 100))
    family = quoteattr(e["fontFamily"])
    rgb = (e.get("color") or "#202020").lstrip("#")
    bold = "1" if e.get("bold") else "0"
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{index}" name={quoteattr(e["id"])}/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm rot="{e["rotation"] * 60000}"><a:off x="{round(left*scale)}" y="{round(top*scale)}"/>'
        f'<a:ext cx="{round(width*scale)}" cy="{round(height*scale)}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>'
        '<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></a:bodyPr>'
        f'<a:lstStyle/><a:p><a:pPr algn="ctr"><a:lnSpc><a:spcPts val="{max(100, round(height * pt_per_pixel * 100))}"/></a:lnSpc>'
        '<a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft></a:pPr>'
        f'<a:r><a:rPr lang="zh-CN" altLang="en-US" sz="{size}" b="{bold}">'
        f'<a:solidFill><a:srgbClr val="{rgb}"/></a:solidFill><a:latin typeface={family}/>'
        f'<a:ea typeface={family}/><a:cs typeface={family}/></a:rPr><a:t>{escape(e["text"])}</a:t></a:r>'
        f'<a:endParaRPr sz="{size}"/></a:p></p:txBody></p:sp>')


def _text(index, e, scale):
    if e.get("rotation"):
        return _rotated_text(index, e, scale)
    x0, y0, x1, y1 = e["bbox"]
    font = ImageFont.truetype(e["fontFile"], e["fontPx"])
    ascent, descent = font.getmetrics()
    # DrawingML top anchors the font cell, PIL measures the actual ink.
    ink_top = font.getbbox(e["lines"][0]["text"])[1]
    top = y0 - ink_top
    pt_per_pixel = scale / 12700
    size = max(100, round(e["fontPx"] * pt_per_pixel * 100))
    family = quoteattr(e["fontFamily"])
    rgb = (e.get("color") or "#202020").lstrip("#")
    bold = "1" if e.get("bold") else "0"
    align = {"left": "l", "center": "ctr", "right": "r"}.get(e.get("align"), "l")
    paragraphs = []
    for i, line in enumerate(e["lines"]):
        pitch = (e["lines"][i + 1]["bbox"][1] - line["bbox"][1]) if i + 1 < len(e["lines"]) else ascent + descent
        spacing = max(100, round(pitch * pt_per_pixel * 100))
        paragraphs.append(f'<a:p><a:pPr algn="{align}"><a:lnSpc><a:spcPts val="{spacing}"/></a:lnSpc>'
            '<a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft></a:pPr>'
            f'<a:r><a:rPr lang="zh-CN" altLang="en-US" sz="{size}" b="{bold}">'
            f'<a:solidFill><a:srgbClr val="{rgb}"/></a:solidFill><a:latin typeface={family}/>'
            f'<a:ea typeface={family}/><a:cs typeface={family}/></a:rPr><a:t>{escape(line["text"])}</a:t></a:r>'
            f'<a:endParaRPr sz="{size}"/></a:p>')
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{index}" name={quoteattr(e["id"])}/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{round(x0*scale)}" y="{round(top*scale)}"/>'
        f'<a:ext cx="{round((x1-x0+2)*scale)}" cy="{round((y1-top+descent)*scale)}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>'
        '<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></a:bodyPr>'
        '<a:lstStyle/>' + ''.join(paragraphs) + '</p:txBody></p:sp>')


def assemble(document, cutout, destination):
    width, height = document["img_w"], document["img_h"]
    cx = 12192000  # 13 1/3 inches; preserve source aspect ratio.
    scale, cy = cx / width, round(cx * height / width)
    media = [("base", cutout["base"], [0, 0, width, height])]
    media += [(g["id"], g["asset"], g["bbox"]) for g in cutout["graphics"]]
    pictures = [_picture(i + 2, f"rId{i+2}", name, box, scale) for i, (name, _, box) in enumerate(media)]
    texts = [_text(i + len(media) + 2, e, scale) for i, e in enumerate(document["layout"])]
    from .imgtext import _slide_xml
    # _slide_xml supplies a base picture; use our picture list instead.
    slide = _slide_xml(pictures[1:] + texts, cx, cy).replace("rIdImg", "rId2")
    rels = ('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout7.xml"/>')
    for i, _ in enumerate(media):
        rels += f'<Relationship Id="rId{i+2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/assist{i}.png"/>'
    rels += '</Relationships>'
    destination = Path(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)
    # Exclusive open protects user outputs even if another process creates one.
    with destination.open("xb") as file, zipfile.ZipFile(file, "w", zipfile.ZIP_DEFLATED) as out, zipfile.ZipFile(resource_path("assets", "blank_16x9.pptx")) as template:
        for item in template.infolist():
            data = template.read(item.filename)
            if item.filename == "ppt/slides/slide1.xml":
                data = slide.encode("utf-8")
            elif item.filename == "ppt/slides/_rels/slide1.xml.rels":
                data = rels.encode("utf-8")
            elif item.filename == "ppt/presentation.xml":
                data = re.sub(r"<p:sldSz[^>]*/>", f'<p:sldSz cx="{cx}" cy="{cy}"/>', data.decode("utf-8")).encode("utf-8")
            elif item.filename == "[Content_Types].xml" and b'Extension="png"' not in data:
                data = data.replace(b"<Default Extension=", b'<Default Extension="png" ContentType="image/png"/><Default Extension=', 1)
            out.writestr(item, data)
        for i, (_, path, _) in enumerate(media):
            out.write(path, f"ppt/media/assist{i}.png")
    return destination
