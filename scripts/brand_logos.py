#!/usr/bin/env python3
"""Place only the school/lab images supplied for this presentation.

Based on the image and layout routines contributed in PR #1 by tianyouzhao789.
No image registry, history or default institution is consulted.
"""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import math
import posixpath
import shutil
import unicodedata
import zipfile
from collections import deque
from collections.abc import Iterable
from dataclasses import dataclass
from pathlib import Path
from typing import TYPE_CHECKING

from lxml import etree as ET

if __package__:
    from .apply_native_math import SizeLookup, placeholder_sizes
else:
    from apply_native_math import SizeLookup, placeholder_sizes

if TYPE_CHECKING:
    from PIL.Image import Image


P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
NS = {"p": P, "a": A, "r": R, "mc": MC}
EMU = 914400

ROLES = {"school": "学校", "lab": "实验室"}
BLUE = (8, 75, 153)
MARK = "urn:academic-ppt:brand:v1"
EXT_URI = "{DBFA6CBC-4A2A-42CE-BC7F-1E41133DD322}"
MEDIA = "ppt/media/academic-brand-"
Box = tuple[float, float, float, float]
Package = dict[str, bytes]


@dataclass(frozen=True)
class Picture:
    data: bytes
    aspect: float


@dataclass(frozen=True)
class Brand:
    role: str
    name: str
    full: Picture
    light_mark: Picture | None
    dark_mark: Picture | None


def load_rgba(source: Path) -> Image:
    try:
        from PIL import Image
    except ImportError as error:
        raise ValueError("仅处理标识图片时需要 Pillow，请运行 python -m pip install Pillow") from error
    with Image.open(source) as image:
        if image.format not in {"PNG", "JPEG", "WEBP", "BMP", "TIFF", "GIF"}:
            raise ValueError("请提供 PNG、JPG 等位图")
        if image.width * image.height > 12_000_000:
            raise ValueError("标识图片过大，请先缩小到 1200 万像素以内")
        image.thumbnail((2400, 1200))
        return image.convert("RGBA")


def pixels_of(image: Image) -> Iterable:
    """Read pixels across Pillow versions."""
    flattened = getattr(image, "get_flattened_data", None)
    return flattened() if flattened is not None else image.getdata()


def remove_flat_background(image: Image) -> tuple[Image, bool]:
    """Make a flat, uniform border colour transparent (logos saved as JPG on white)."""
    rgba = image.copy()
    alpha = rgba.getchannel("A")
    if alpha.getextrema()[0] < 250:
        return rgba, False
    width, height = rgba.size
    pixels = rgba.load()
    border = [pixels[x, y][:3] for x in range(width) for y in (0, height - 1)]
    border += [pixels[x, y][:3] for y in range(height) for x in (0, width - 1)]
    mean = tuple(sum(c[i] for c in border) / len(border) for i in range(3))
    if max(math.dist(c, mean) for c in border) > 40:
        return rgba, False
    # Only the background connected to a border may be made transparent.
    # White details enclosed by a coloured crest are part of the artwork.
    pending = deque((x, y) for x in range(width) for y in (0, height - 1))
    pending.extend((x, y) for y in range(height) for x in (0, width - 1))
    visited = bytearray(width * height)
    while pending:
        x, y = pending.popleft()
        index = y * width + x
        if visited[index]:
            continue
        visited[index] = 1
        r, g, b, _ = pixels[x, y]
        distance = math.dist((r, g, b), mean)
        if distance >= 52:
            continue
        pixels[x, y] = (r, g, b, int(max(0.0, (distance - 12) / 40) * 255))
        for nx, ny in ((x - 1, y), (x + 1, y), (x, y - 1), (x, y + 1)):
            if 0 <= nx < width and 0 <= ny < height and not visited[ny * width + nx]:
                pending.append((nx, ny))
    return rgba, True


def trim(image: Image) -> Image:
    box = image.getchannel("A").point(lambda v: 255 if v > 8 else 0).getbbox()
    return image.crop(box) if box else image


def analyse(image: Image) -> dict[str, object]:
    """Estimate the dominant tone and whether a white variant is appropriate."""
    import colorsys
    small = image.copy()
    small.thumbnail((400, 400))
    visible = [(r, g, b) for r, g, b, a in pixels_of(small) if a > 128]
    if not visible:
        raise ValueError("图片中没有可见内容")
    luminance = sum(0.2126 * r + 0.7152 * g + 0.0722 * b for r, g, b in visible) / len(visible)
    grey = [c for c in visible if max(c) - min(c) < 40]
    coloured = [c for c in visible if max(c) - min(c) >= 40]
    if coloured and any(min(pixel) >= 230 for pixel in grey):
        monochrome = False
    elif len(grey) >= 0.9 * len(visible):
        monochrome = True
    elif len(grey) <= 0.1 * len(visible):
        hues = sorted(colorsys.rgb_to_hsv(*(v / 255 for v in c))[0] for c in coloured)
        middle = hues[len(hues) // 2]
        near = sum(1 for h in hues if min(abs(h - middle), 1 - abs(h - middle)) < 25 / 360)
        monochrome = near >= 0.9 * len(hues)
    else:
        monochrome = False  # colour with white or grey details: recolouring would lose them
    return {"monochrome": monochrome, "tone": "light" if luminance > 190 else "dark"}


def tinted(image: Image, rgb: tuple[int, int, int], light_source: bool) -> Image:
    """Recolour a one-colour logo; keep its antialiasing and lighter strokes."""
    out = []
    for r, g, b, a in pixels_of(image):
        lum = (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255
        weight = lum if light_source else 1.0
        out.append((*rgb, int(a * weight)))
    result = image.copy()
    result.putdata(out)
    return result


def leading_mark(image: Image) -> Image | None:
    """Return the round or square mark at the left of a wide logo, if it stands apart."""
    width, height = image.size
    if width / height <= 1.6:
        return image
    scale = min(1.0, 800 / width)
    alpha = image.getchannel("A").resize((max(1, int(width * scale)), max(1, int(height * scale))))
    w, h = alpha.size
    values = list(pixels_of(alpha))
    filled = [any(values[y * w + x] > 8 for y in range(h)) for x in range(w)]
    gap_needed = max(2, int(w * 0.01))
    x = int(h * 0.9)
    while x < w:
        if not filled[x]:
            run = x
            while run < w and not filled[run]:
                run += 1
            if run - x >= gap_needed and run < w:
                mark = trim(image.crop((0, 0, int(x / scale), height)))
                ratio = mark.width / mark.height
                return mark if 0.6 <= ratio <= 1.6 else None
            x = run
        x += 1
    return None


def png(image: Image) -> Picture:
    stream = io.BytesIO()
    image.save(stream, format="PNG")
    return Picture(stream.getvalue(), image.width / image.height)


def prepare(role: str, source: Path, name: str) -> Brand:
    """Prepare transparent, full and emblem variants in memory for one run."""
    original = load_rgba(source)
    cleaned, removed = remove_flat_background(original)
    if removed and cleaned.getchannel("A").getextrema()[1] <= 128:
        cleaned = original
    image = trim(cleaned)
    info = analyse(image)
    light = image
    dark = None
    if info["monochrome"]:
        if info["tone"] == "light":
            light = tinted(image, BLUE, True)
            dark = image
        else:
            dark = tinted(image, (255, 255, 255), False)
    light_mark = leading_mark(light)
    dark_mark = leading_mark(dark) if dark is not None else None
    return Brand(
        role, name or ROLES[role], png(light),
        png(light_mark) if light_mark is not None else None,
        png(dark_mark) if dark_mark is not None else None,
    )


def read_package(path: Path) -> Package:
    with zipfile.ZipFile(path) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


def rels_name(part: str) -> str:
    folder, filename = posixpath.split(part)
    return f"{folder}/_rels/{filename}.rels"


def resolve(part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


def relationships(data: dict[str, bytes], part: str) -> list[ET._Element]:
    name = rels_name(part)
    return list(ET.fromstring(data[name])) if name in data else []


def related(data: dict[str, bytes], part: str, kind: str) -> str | None:
    for rel in relationships(data, part):
        if rel.get("Type", "").endswith("/" + kind):
            return resolve(part, rel.get("Target"))
    return None


def slide_order(data: dict[str, bytes]) -> list[str]:
    presentation = ET.fromstring(data["ppt/presentation.xml"])
    rels = {rel.get("Id"): resolve("ppt/presentation.xml", rel.get("Target"))
            for rel in relationships(data, "ppt/presentation.xml")}
    return [rels[node.get(f"{{{R}}}id")] for node in presentation.findall("p:sldIdLst/p:sldId", NS)]


def slide_size(data: dict[str, bytes]) -> tuple[int, int]:
    size = ET.fromstring(data["ppt/presentation.xml"]).find("p:sldSz", NS)
    return int(size.get("cx")), int(size.get("cy"))



def text_em(text: str) -> float:
    return sum(1.0 if unicodedata.east_asian_width(c) in ("W", "F") else 0.55 for c in text)


def find_placeholder(data: dict[str, bytes], part: str, ph: ET._Element) -> ET._Element | None:
    """The layout or master shape a placeholder inherits its position from."""
    kind, idx = ph.get("type"), ph.get("idx")
    for parent_kind in ("slideLayout", "slideMaster"):
        parent = related(data, part, parent_kind)
        if not parent:
            continue
        root = ET.fromstring(data[parent])
        for shape in root.iter(f"{{{P}}}sp"):
            other = shape.find("p:nvSpPr/p:nvPr/p:ph", NS)
            if other is None:
                continue
            same = other.get("idx") == idx if idx else kind and other.get("type") == kind
            if same:
                if shape.find("p:spPr/a:xfrm", NS) is not None:
                    return shape
        part = parent
    return None


def box_of(shape: ET._Element, data: Package, part: str) -> Box | None:
    xfrm = None
    for path in ("p:spPr/a:xfrm", "p:xfrm", "p:grpSpPr/a:xfrm"):
        xfrm = shape.find(path, NS)
        if xfrm is not None:
            break
    if xfrm is None:
        ph = shape.find(".//p:nvPr/p:ph", NS)
        source = find_placeholder(data, part, ph) if ph is not None else None
        xfrm = source.find("p:spPr/a:xfrm", NS) if source is not None else None
    if xfrm is None or any(xfrm.find(t, NS) is None for t in ("a:off", "a:ext")):
        return None
    off, ext = xfrm.find("a:off", NS), xfrm.find("a:ext", NS)
    return (
        int(off.get("x")) / EMU, int(off.get("y")) / EMU,
        int(ext.get("cx")) / EMU, int(ext.get("cy")) / EMU,
    )


def filled(shape: ET._Element) -> bool:
    props = shape.find("p:spPr", NS)
    if props is None:
        return False
    fills = ("solidFill", "gradFill", "pattFill", "blipFill")
    if any(props.find(f"a:{tag}", NS) is not None for tag in fills):
        return True
    line = props.find("a:ln", NS)
    return (line is not None and line.find("a:noFill", NS) is None
            and line.find("a:solidFill", NS) is not None)


def text_lines(
    shape: ET._Element, box: Box, inherited: SizeLookup,
) -> list[Box]:
    """Rough rectangles of each text paragraph, by alignment and anchoring."""
    body = shape.find("p:txBody", NS)
    if body is None:
        return []
    props = body.find("a:bodyPr", NS)

    def get(key: str, default: int) -> float:
        return int(props.get(key, default)) / EMU if props is not None else default / EMU

    left, right = get("lIns", 91440), get("rIns", 91440)
    top, bottom = get("tIns", 45720), get("bIns", 45720)
    anchor = props.get("anchor", "t") if props is not None else "t"
    x, y, w, h = box
    usable = max(0.1, w - left - right)
    placeholder = shape.find("p:nvSpPr/p:nvPr/p:ph", NS)
    default_align = (body.xpath("a:lstStyle/*/@algn", namespaces=NS) or ["l"])[0]
    rows, total = [], 0.0
    for paragraph in body.findall("a:p", NS):
        text = "".join(paragraph.xpath(".//a:t/text()", namespaces=NS))
        ppr = paragraph.find("a:pPr", NS)
        level = int(ppr.get("lvl", "0")) + 1 if ppr is not None else 1
        local = paragraph.find("a:pPr/a:defRPr", NS)
        default = local.get("sz") if local is not None else None
        if not default:
            default = next(iter(body.xpath(
                f"a:lstStyle/a:lvl{level}pPr/a:defRPr/@sz", namespaces=NS,
            )), None)
        if not default and placeholder is not None:
            default = inherited(placeholder.get("idx"), placeholder.get("type"), level)
        sizes = []
        for run in paragraph.findall("a:r", NS) + paragraph.findall("a:fld", NS):
            props_run = run.find("a:rPr", NS)
            size_run = props_run.get("sz") if props_run is not None else None
            if not size_run and not default and placeholder is not None and text.strip():
                return [box]
            sizes.append(float(size_run or default or 1800))
        size = max(sizes, default=float(default or 1800)) / 7200
        align = ppr.get("algn", default_align) if ppr is not None else default_align
        width = text_em(text) * size
        lines = max(1, math.ceil(width / usable)) if text.strip() else 1
        height = lines * 1.2 * size
        rows.append((text, min(width, usable), height, align))
        total += height
    positions = {"t": y + top, "ctr": y + (h - total) / 2, "b": y + h - bottom - total}
    start = positions.get(anchor, y + top)
    rects = []
    for text, width, height, align in rows:
        if text.strip():
            if align == "ctr":
                left_x = x + left + (usable - width) / 2
            elif align == "r":
                left_x = x + w - right - width
            else:
                left_x = x + left
            rects.append((left_x, start, width, height))
        start += height
    return rects


def occupied(root: ET._Element, data: dict[str, bytes], part: str) -> tuple[list, list]:
    """Rectangles taken by shapes and text, plus the text-line rectangles alone."""
    taken, lines = [], []
    inherited = placeholder_sizes(data, part)
    tree = root.find("p:cSld/p:spTree", NS)
    for child in tree:
        shape = child
        if child.tag == f"{{{MC}}}AlternateContent":
            choice = child.find("mc:Choice", NS)
            shape = choice[0] if choice is not None and len(choice) else None
        if shape is None or shape.tag in (f"{{{P}}}nvGrpSpPr", f"{{{P}}}grpSpPr"):
            continue
        box = box_of(shape, data, part)
        if box is None:
            continue
        ph = shape.find(".//p:nvPr/p:ph", NS)
        if ph is not None and ph.get("type") == "sldNum":
            taken.append(box)
            continue
        if shape.tag != f"{{{P}}}sp" or filled(shape):
            taken.append(box)
        if shape.tag == f"{{{P}}}sp" and not filled(shape):
            found = text_lines(shape, box, inherited)
            taken.extend(found)
            lines.extend(found)
    return taken, lines


def too_close(rect: tuple, others: list) -> bool:
    """Clearance by direction: 0.15 in above or below, 0.35 in beside, no touching at a corner."""
    x, y, w, h = rect
    for ox, oy, ow, oh in others:
        dx = max(ox - (x + w), x - (ox + ow), 0.0)
        dy = max(oy - (y + h), y - (oy + oh), 0.0)
        if (dx == 0 and dy < 0.15) or (dy == 0 and dx < 0.35) or (dx < 0.35 and dy < 0.05):
            return True
    return False


def xml(node: ET._Element) -> bytes:
    return ET.tostring(node, encoding="UTF-8", xml_declaration=True, standalone=True)


def is_cover(data: Package, first: str) -> bool:
    """Require evidence of a cover before altering the first slide."""
    root = ET.fromstring(data[first])
    if root.xpath(
        ".//p:sp/p:nvSpPr/p:cNvPr[@name='cover-title'] | .//p:ph[@type='ctrTitle']",
        namespaces=NS,
    ):
        return True
    layout = related(data, first, "slideLayout")
    if not layout or layout not in data:
        return False
    parent = ET.fromstring(data[layout])
    canvas = parent.find("p:cSld", NS)
    return parent.get("type") == "title" or (
        canvas is not None and canvas.get("name", "").casefold() in
        {"封面", "标题幻灯片", "title slide"}
    )


def cover_box(
    root: ET._Element, data: Package, part: str, brand: Brand,
) -> Box | None:
    occupied_boxes, lines = occupied(root, data, part)
    if not lines:
        return None
    width, height = (raw / EMU for raw in slide_size(data))
    lines.sort(key=lambda rect: rect[1])
    ratio = brand.full.aspect
    maximum = min(height * 0.0773, width * 0.24 / ratio)
    for line in (lines[-1], lines[0]):
        for scale in (1.0, 0.85, 0.7):
            h = maximum * scale
            w = h * ratio
            x = 0.46 if brand.role == "school" else width - 0.46 - w
            centre = line[1] + line[3] / 2
            y = min(max(centre - h / 2, 0.15), height - 0.2 - h)
            rect = (x, y, w, h)
            if not too_close(rect, occupied_boxes):
                return rect
    return None


def header_slot(
    root: ET._Element, data: Package, part: str, slides: list[str], brand: Brand,
) -> tuple[Picture, Box] | None:
    """Use a separate slot per role and check the occupied header on every linked slide."""
    width, height = (raw / EMU for raw in slide_size(data))
    tree = root.find("p:cSld/p:spTree", NS)
    for band in tree.findall("p:sp", NS):
        if band.find("p:nvSpPr/p:nvPr/p:ph", NS) is not None:
            continue
        box = box_of(band, data, part)
        fill = band.find("p:spPr/a:solidFill/a:srgbClr", NS)
        if (box and fill is not None and box[1] <= 0.02 * height
                and box[2] >= 0.9 * width and 0 < box[3] <= 0.25 * height):
            break
    else:
        return None
    rgb = bytes.fromhex(fill.get("val"))
    dark = sum(v * c for v, c in zip(rgb, (0.2126, 0.7152, 0.0722))) < 140
    picture = brand.dark_mark if dark else brand.light_mark
    if picture is None:
        return None
    h = box[3] * 0.48
    w = h * picture.aspect
    # Keep the page number clear even when only one of the two roles is supplied.
    right = width - 1.96 - ((1.6 * h + 0.18) if brand.role == "school" else 0)
    slot = (right - w, box[1] + (box[3] - h) / 2, w, h)
    if slot[0] < box[0] or right > box[0] + box[2]:
        return None
    for item in tree:
        if item is band or item.find(".//p:nvPr/p:ph", NS) is not None:
            continue
        taken = box_of(item, data, part)
        if taken and intersects(slot, taken):
            return None
    for slide in slides:
        taken, _ = occupied(ET.fromstring(data[slide]), data, slide)
        if any(intersects(slot, item) for item in taken):
            return None
    return picture, slot


def intersects(rect: Box, other: Box) -> bool:
    x, y, w, h = rect
    ox, oy, ow, oh = other
    return x < ox + ow + 0.1 and ox < x + w + 0.1 and y < oy + oh and oy < y + h


def put_picture(
    data: Package, part: str, brand: Brand, slides: list[str] | None, stale: set[str],
) -> Box | None:
    """Replace only marked pictures for this role. Leave original parts intact on skips."""
    root = ET.fromstring(data[part])
    tree = root.find("p:cSld/p:spTree", NS)
    old_ids: set[str] = set()
    old_shape_id = None
    for pic in tree.findall("p:pic", NS):
        meta = pic.find("p:nvPicPr/p:cNvPr", NS)
        if meta is None:
            continue
        label = meta.find(
            f"a:extLst/a:ext[@uri='{EXT_URI}']/{{{MARK}}}brand", NS
        )
        blip = pic.find("p:blipFill/a:blip", NS)
        if label is None or label.get("role") != brand.role or blip is None:
            continue
        old_shape_id = meta.get("id")
        old_ids.add(blip.get(f"{{{R}}}embed", ""))
        tree.remove(pic)
    if slides is None:
        picture = brand.full
        rect = cover_box(root, data, part, brand)
        if rect is None:
            return None
    else:
        result = header_slot(root, data, part, slides, brand)
        if not result:
            return None
        picture, rect = result

    relations = rels_name(part)
    rels = (ET.fromstring(data[relations]) if relations in data
            else ET.Element(f"{{{PR}}}Relationships", nsmap={None: PR}))
    used = set(root.xpath("//@r:embed | //@r:id | //@r:link", namespaces=NS))
    for rel in list(rels):
        if (rel.get("Id") in old_ids - used and rel.get("Type") == IMAGE
                and rel.get("TargetMode") != "External"):
            path = resolve(part, rel.get("Target"))
            if path.startswith(MEDIA):
                stale.add(path)
            rels.remove(rel)
    digest = hashlib.sha256(picture.data).hexdigest()
    media = f"{MEDIA}{brand.role}-{digest}.png"
    if media in data and data[media] != picture.data:
        raise ValueError("标识图片路径已被其他内容使用")
    data[media] = picture.data
    ids = {item.get("Id") for item in rels}
    rid = next(f"rId{n}" for n in range(1, len(ids) + 2) if f"rId{n}" not in ids)
    ET.SubElement(
        rels, f"{{{PR}}}Relationship", Id=rid, Type=IMAGE,
        Target=posixpath.relpath(media, posixpath.dirname(part)),
    )
    existing = {int(v) for v in root.xpath("//p:cNvPr/@id", namespaces=NS)}
    shape_id = old_shape_id or str(max(existing, default=1) + 1)
    x, y, w, h = (str(round(v * EMU)) for v in rect)
    pic = ET.fromstring(
        f'<p:pic xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}"><p:nvPicPr>'
        '<p:cNvPr/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>'
        '<p:nvPr/></p:nvPicPr><p:blipFill><a:blip/>'
        '<a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
    )
    meta = pic.find("p:nvPicPr/p:cNvPr", NS)
    meta.attrib.update({"id": shape_id, "name": f"academic-brand-{brand.role}",
                        "descr": brand.name})
    ext = ET.SubElement(ET.SubElement(meta, f"{{{A}}}extLst"), f"{{{A}}}ext", uri=EXT_URI)
    ET.SubElement(ext, f"{{{MARK}}}brand", nsmap={"ap": MARK}, role=brand.role)
    pic.find("p:blipFill/a:blip", NS).set(f"{{{R}}}embed", rid)
    end = tree.find("p:extLst", NS)
    tree.insert(tree.index(end) if end is not None else len(tree), pic)
    data[part], data[relations] = xml(root), xml(rels)
    return rect


def save_package(data: Package, stale: set[str], output: Path) -> None:
    types = ET.fromstring(data["[Content_Types].xml"])
    if not any(node.get("Extension", "").lower() == "png" for node in types):
        types.insert(0, ET.Element(f"{{{CT}}}Default", Extension="png", ContentType="image/png"))
    for path, payload in data.items():
        if not stale:
            break
        if path.endswith(".rels"):
            part = path[:-5].replace("/_rels/", "/") if path != "_rels/.rels" else ""
            for rel in ET.fromstring(payload):
                if rel.get("TargetMode") != "External":
                    stale.discard(resolve(part, rel.get("Target")))
    for path in stale:
        data.pop(path, None)
    for node in list(types):
        if node.get("PartName", "").lstrip("/") in stale:
            types.remove(node)
    data["[Content_Types].xml"] = xml(types)
    with zipfile.ZipFile(output, "x", zipfile.ZIP_DEFLATED) as archive:
        for name, value in data.items():
            archive.writestr(name, value)


def apply(
    source: Path, output: Path, *, school_logo: Path | None = None,
    lab_logo: Path | None = None, school_name: str = "", lab_name: str = "",
) -> dict[str, object]:
    """Add only explicit inputs and never overwrite a source or existing output."""
    if source.resolve() == output.resolve() or output.exists():
        raise ValueError("请使用新的输出文件名，保留原始 PPT")
    if not source.is_file():
        raise ValueError("未找到源文件")
    for image in (school_logo, lab_logo):
        if image is not None and not image.is_file():
            raise ValueError(f"未找到指定标识图片 {image}")
    entries = (("school", school_logo, school_name), ("lab", lab_logo, lab_name))
    brands = [prepare(role, path, name) for role, path, name in entries if path is not None]
    placed: list[dict] = []
    skipped: list[dict] = []
    output.parent.mkdir(parents=True, exist_ok=True)
    if brands:
        data = read_package(source)
        order = slide_order(data)
        targets: dict[str, list[str] | None] = {}
        if order and is_cover(data, order[0]):
            targets[order[0]] = None
        else:
            skipped.append({"where": "cover", "reason": "未识别到封面，保留原首页"})
        layouts: dict[str, list[str]] = {}
        for slide in order:
            layout = related(data, slide, "slideLayout")
            if layout and layout in data:
                layouts.setdefault(layout, []).append(slide)
        for layout, slides in layouts.items():
            canvas = ET.fromstring(data[layout]).find("p:cSld", NS)
            if canvas is not None and canvas.get("name", "").strip() == "目录":
                targets[layout] = slides
        stale: set[str] = set()
        for part, slides in targets.items():
            for brand in brands:
                rect = put_picture(data, part, brand, slides, stale)
                detail = {"part": part, "role": brand.role}
                if rect:
                    placed.append(dict(detail, rect_in=[round(v, 2) for v in rect]))
                else:
                    skipped.append(dict(detail, reason="空间不足或没有适配该底色的徽标"))
        if placed:
            save_package(data, stale, output)
    if not placed:
        with source.open("rb") as src, output.open("xb") as dst:
            shutil.copyfileobj(src, dst)
    return {"output": str(output), "placed": placed, "skipped": skipped}


def main() -> None:
    parser = argparse.ArgumentParser(description="仅使用本次提供的学校或实验室标识")
    parser.add_argument("command", choices=["apply"])
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    for role, label in ROLES.items():
        parser.add_argument(f"--{role}-logo", type=Path, help=f"本次提供的{label}图片")
        parser.add_argument(f"--{role}-name", default="", help=f"{label}图片的替代文字")
    args = parser.parse_args()
    try:
        result = apply(
            args.source, args.output, school_logo=args.school_logo, lab_logo=args.lab_logo,
            school_name=args.school_name, lab_name=args.lab_name,
        )
    except (OSError, ValueError, KeyError, zipfile.BadZipFile, ET.XMLSyntaxError) as error:
        parser.exit(1, f"{error}\n")
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
