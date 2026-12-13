#!/usr/bin/env python3
"""Register school or lab logos privately in .local/logos and add them to a finished deck.

Commands:
  status    list registered logos and files waiting in .local/logos/inbox
  find      extract candidate logos from an old PPTX for the user to confirm
  register  trim one logo and prepare variants for light and dark backgrounds
  apply     add the registered logos to a deck without moving existing elements

Placement keeps the template's own layout: full logos go into empty corners of the cover,
aligned with an existing text line; only compact emblems go into the contents title bar;
body pages are left unchanged. Logos stay in .local and never enter shared resources.

find and register need Pillow; status and apply need only lxml.
"""

from __future__ import annotations

import argparse
import io
import json
import math
import posixpath
import re
import sys
import unicodedata
import zipfile
from pathlib import Path

from lxml import etree as ET

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
NS = {"p": P, "a": A, "r": R, "mc": MC}
EMU = 914400
SKILL_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_DIR = SKILL_ROOT / ".local" / "logos"
MAIN_BLUE = "084B99"
ROLE_ORDER = {"school": 0, "lab": 1, "group": 2, "other": 3}
ROLE_NAMES = {"school": "学校/机构", "lab": "实验室", "group": "课题组", "other": "其他"}
IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp"}


# ---------------------------------------------------------------- manifest

def manifest_path(logo_dir: Path) -> Path:
    return logo_dir / "logos.json"


def load_manifest(logo_dir: Path) -> dict:
    path = manifest_path(logo_dir)
    if path.exists():
        return json.loads(path.read_text(encoding="utf-8"))
    return {"version": 1, "logos": []}


def save_manifest(logo_dir: Path, manifest: dict) -> None:
    manifest["logos"].sort(key=lambda item: (ROLE_ORDER.get(item["role"], 9), item.get("registered", 0)))
    manifest_path(logo_dir).write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")


def status(logo_dir: Path) -> dict:
    manifest = load_manifest(logo_dir)
    inbox = logo_dir / "inbox"
    waiting = sorted(str(p) for p in inbox.iterdir()
                     if p.is_file() and (p.suffix.lower() in IMAGE_SUFFIXES or p.suffix.lower() == ".pptx")) \
        if inbox.is_dir() else []
    logos = [{"role": item["role"], "name": item.get("name", ""),
              "on_light": bool(item["files"].get("on_light")), "on_dark": bool(item["files"].get("on_dark")),
              "emblem": bool(item["files"].get("emblem_on_light") or item["files"].get("emblem_on_dark"))}
             for item in manifest["logos"]]
    return {"logo_dir": str(logo_dir), "registered": logos, "inbox_waiting": waiting,
            "hint": "inbox 中的文件需确认角色后用 register 登记；PPTX 先用 find 提取候选" if waiting else ""}


# ---------------------------------------------------------------- image work (Pillow)

def pillow():
    try:
        from PIL import Image
    except ImportError as error:  # pragma: no cover - depends on the environment
        raise SystemExit("find 与 register 需要 Pillow：pip install Pillow") from error
    return Image


def load_rgba(source):
    Image = pillow()
    image = Image.open(source)
    image.load()
    return image.convert("RGBA")


def remove_flat_background(image):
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
    data = []
    for r, g, b, _ in rgba.getdata():
        distance = math.dist((r, g, b), mean)
        data.append((r, g, b, int(max(0.0, min(1.0, (distance - 12) / 40)) * 255)))
    rgba.putdata(data)
    return rgba, True


def trim(image):
    box = image.getchannel("A").point(lambda v: 255 if v > 8 else 0).getbbox()
    return image.crop(box) if box else image


def analyse(image) -> dict:
    """Mean luminance and whether the logo is one colour (greys only, or one hue without white details)."""
    import colorsys
    small = image.copy()
    small.thumbnail((400, 400))
    visible = [(r, g, b) for r, g, b, a in small.getdata() if a > 128]
    if not visible:
        raise ValueError("图片中没有可见内容")
    luminance = sum(0.2126 * r + 0.7152 * g + 0.0722 * b for r, g, b in visible) / len(visible)
    grey = [c for c in visible if max(c) - min(c) < 40]
    coloured = [c for c in visible if max(c) - min(c) >= 40]
    if len(grey) >= 0.9 * len(visible):
        monochrome = True
    elif len(grey) <= 0.1 * len(visible):
        hues = sorted(colorsys.rgb_to_hsv(*(v / 255 for v in c))[0] for c in coloured)
        middle = hues[len(hues) // 2]
        near = sum(1 for h in hues if min(abs(h - middle), 1 - abs(h - middle)) < 25 / 360)
        monochrome = near >= 0.9 * len(hues)
    else:
        monochrome = False  # colour with white or grey details: recolouring would lose them
    return {"luminance": luminance, "monochrome": monochrome, "tone": "light" if luminance > 190 else "dark"}


def tinted(image, rgb: tuple[int, int, int], light_source: bool):
    """Recolour a one-colour logo; keep its antialiasing and lighter strokes."""
    out = []
    for r, g, b, a in image.getdata():
        lum = (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255
        weight = lum if light_source else 1.0
        out.append((*rgb, int(a * weight)))
    result = image.copy()
    result.putdata(out)
    return result


def leading_mark(image):
    """Return the round or square mark at the left of a wide logo, if it stands apart."""
    width, height = image.size
    if width / height <= 1.6:
        return image
    scale = min(1.0, 800 / width)
    alpha = image.getchannel("A").resize((max(1, int(width * scale)), max(1, int(height * scale))))
    w, h = alpha.size
    values = list(alpha.getdata())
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


def save_png(image, path: Path) -> None:
    image.save(path, format="PNG", optimize=True)


def register(logo_dir: Path, role: str, source: Path, name: str, color: str, tint: bool) -> dict:
    if source.suffix.lower() not in IMAGE_SUFFIXES:
        raise ValueError("请提供 PNG/JPG 等位图；SVG 或 PDF 请先导出为透明背景的 PNG")
    logo_dir.mkdir(parents=True, exist_ok=True)
    image, background_removed = remove_flat_background(load_rgba(source))
    image = trim(image)
    info = analyse(image)
    rgb = tuple(int(color[i:i + 2], 16) for i in (0, 2, 4))
    files: dict[str, str | None] = {}
    stem = role

    def write(key: str, picture) -> None:
        if picture is None:
            files[key] = None
            return
        filename = f"{stem}-{key.replace('_', '-')}.png"
        save_png(picture, logo_dir / filename)
        files[key] = filename

    write("original", image)
    if info["monochrome"]:
        light = info["tone"] == "light"
        on_light = tinted(image, rgb, True) if light else (tinted(image, rgb, False) if tint else image)
        on_dark = image if light else tinted(image, (255, 255, 255), False)
    else:
        on_light, on_dark = image, None
    write("on_light", on_light)
    write("on_dark", on_dark)
    mark = leading_mark(image)
    if mark is not None:
        write("emblem_on_light", leading_mark(on_light))
        write("emblem_on_dark", leading_mark(on_dark) if on_dark is not None else None)
    else:
        files["emblem_on_light"] = files["emblem_on_dark"] = None

    def ratio(key: str) -> float | None:
        if not files.get(key):
            return None
        picture = load_rgba(logo_dir / files[key])
        return round(picture.width / picture.height, 4)

    manifest = load_manifest(logo_dir)
    manifest["logos"] = [item for item in manifest["logos"] if item["role"] != role]
    entry = {"role": role, "name": name, "source_name": source.name, "files": files,
             "aspect": {"full": ratio("on_light"), "emblem": ratio("emblem_on_light")},
             "monochrome": info["monochrome"], "tone": info["tone"], "main_color": color,
             "background_removed": background_removed, "registered": len(manifest["logos"])}
    manifest["logos"].append(entry)
    save_manifest(logo_dir, manifest)
    notes = []
    if background_removed:
        notes.append("原图无透明背景，已去除纯色底；请查看生成的图片边缘")
    if not info["monochrome"]:
        notes.append("全彩标识保持原色；未生成深色底反白版，目录栏不会放置它")
    if mark is None:
        notes.append("未找到可单独使用的圆形/方形徽标，目录栏不会放置它")
    return {"registered": entry, "notes": notes, "preview_files": [str(logo_dir / f) for f in files.values() if f]}


# ---------------------------------------------------------------- package helpers

def read_package(path: Path) -> tuple[list[str], dict[str, bytes]]:
    with zipfile.ZipFile(path) as archive:
        names = archive.namelist()
        return names, {name: archive.read(name) for name in names}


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


# ---------------------------------------------------------------- find

def find(source: Path, out_dir: Path) -> dict:
    Image = pillow()
    names, data = read_package(source)
    width, height = slide_size(data)
    order = slide_order(data)
    parts = [n for n in names if re.match(r"ppt/(slides|slideLayouts|slideMasters)/[^/]+\.xml$", n)]
    usages: dict[str, list] = {}
    for part in parts:
        rels = {rel.get("Id"): resolve(part, rel.get("Target")) for rel in relationships(data, part)
                if rel.get("Type") == IMAGE}
        root = ET.fromstring(data[part])
        for pic in root.iter(f"{{{P}}}pic"):
            blip = pic.find(".//a:blip", NS)
            off, ext = pic.find("p:spPr/a:xfrm/a:off", NS), pic.find("p:spPr/a:xfrm/a:ext", NS)
            if blip is None or off is None or ext is None:
                continue
            media = rels.get(blip.get(f"{{{R}}}embed"))
            if media:
                box = tuple(int(v) for v in (off.get("x"), off.get("y"), ext.get("cx"), ext.get("cy")))
                usages.setdefault(media, []).append((part, box))
    candidates = []
    for media, uses in usages.items():
        x, y, cx, cy = uses[0][1]
        area = cx * cy / (width * height)
        near_edge = any(b[1] < 0.2 * height or b[1] + b[3] > 0.8 * height for _, b in uses)
        # Logos are at least about 0.3 in tall; shorter strips are usually formula images.
        if area > 0.2 or area < 0.0015 or cy < 0.3 * EMU or not near_edge or media not in data:
            continue
        try:
            image = load_rgba(io.BytesIO(data[media]))
        except Exception:
            continue
        slides = {order.index(p) + 1 for p, _ in uses if p in order}
        everywhere = any(not p.startswith("ppt/slides/") for p, _ in uses)
        transparent = image.getchannel("A").getextrema()[0] < 250
        score = (20 if everywhere else 2 * len(slides)) + (3 if 1 in slides else 0) + (2 if transparent else 0)
        candidates.append({"media": media, "score": score, "slides": sorted(slides), "in_master_or_layout": everywhere,
                           "position_in": [round(v / EMU, 2) for v in uses[0][1]], "transparent": transparent,
                           "tone": analyse(image)["tone"], "image": image})
    candidates.sort(key=lambda c: -c["score"])
    out_dir.mkdir(parents=True, exist_ok=True)
    result, tiles = [], []
    for index, candidate in enumerate(candidates[:8], 1):
        path = out_dir / f"candidate-{index:02d}.png"
        image = trim(candidate.pop("image"))
        save_png(image, path)
        candidate["file"] = str(path)
        result.append(candidate)
        tile = image.copy()
        tile.thumbnail((640, 120))
        tiles.append(tile)
    sheet = None
    if tiles:
        sheet = out_dir / "candidates.png"
        canvas = Image.new("RGBA", (680, sum(t.height + 40 for t in tiles)), (190, 190, 190, 255))
        y = 0
        for tile in tiles:
            canvas.alpha_composite(tile, (20, y + 20))
            y += tile.height + 40
        canvas.convert("RGB").save(sheet)
    return {"source": str(source), "candidates": result, "contact_sheet": str(sheet) if sheet else None,
            "next": "确认每个候选是学校还是实验室标识后，用 register --role ... --image <candidate> 登记"}


# ---------------------------------------------------------------- geometry for apply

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
            if other is not None and ((idx and other.get("idx") == idx) or (kind and other.get("type") == kind)):
                if shape.find("p:spPr/a:xfrm", NS) is not None:
                    return shape
        part = parent
    return None


def box_of(shape: ET._Element, data: dict[str, bytes], part: str) -> tuple[float, float, float, float] | None:
    xfrm = None
    for path in ("p:spPr/a:xfrm", "p:xfrm", "p:grpSpPr/a:xfrm"):
        xfrm = shape.find(path, NS)
        if xfrm is not None:
            break
    if xfrm is None:
        ph = shape.find(".//p:nvPr/p:ph", NS)
        source = find_placeholder(data, part, ph) if ph is not None else None
        xfrm = source.find("p:spPr/a:xfrm", NS) if source is not None else None
    if xfrm is None or xfrm.find("a:off", NS) is None:
        return None
    off, ext = xfrm.find("a:off", NS), xfrm.find("a:ext", NS)
    return (int(off.get("x")) / EMU, int(off.get("y")) / EMU, int(ext.get("cx")) / EMU, int(ext.get("cy")) / EMU)


def filled(shape: ET._Element) -> bool:
    props = shape.find("p:spPr", NS)
    if props is None:
        return False
    if any(props.find(f"a:{tag}", NS) is not None for tag in ("solidFill", "gradFill", "pattFill", "blipFill")):
        return True
    line = props.find("a:ln", NS)
    return line is not None and line.find("a:noFill", NS) is None and line.find("a:solidFill", NS) is not None


def text_lines(shape: ET._Element, box: tuple) -> list[tuple[float, float, float, float]]:
    """Rough rectangles of each text paragraph, by alignment and anchoring."""
    body = shape.find("p:txBody", NS)
    if body is None:
        return []
    props = body.find("a:bodyPr", NS)
    get = (lambda key, default: int(props.get(key, default)) / EMU) if props is not None else (lambda key, default: default / EMU)
    left, top, right, bottom = get("lIns", 91440), get("tIns", 45720), get("rIns", 91440), get("bIns", 45720)
    anchor = props.get("anchor", "t") if props is not None else "t"
    x, y, w, h = box
    usable = max(0.1, w - left - right)
    default_size = (body.xpath("a:lstStyle/*/a:defRPr/@sz", namespaces=NS) or ["1800"])[0]
    default_align = (body.xpath("a:lstStyle/*/@algn", namespaces=NS) or ["l"])[0]
    rows, total = [], 0.0
    for paragraph in body.findall("a:p", NS):
        text = "".join(paragraph.xpath(".//a:t/text()", namespaces=NS))
        size = float((paragraph.xpath(".//a:rPr/@sz", namespaces=NS) or [default_size])[0]) / 7200
        ppr = paragraph.find("a:pPr", NS)
        align = ppr.get("algn", default_align) if ppr is not None else default_align
        width = text_em(text) * size
        lines = max(1, math.ceil(width / usable)) if text.strip() else 1
        height = lines * 1.2 * size
        rows.append((text, min(width, usable), height, align))
        total += height
    start = {"t": y + top, "ctr": y + (h - total) / 2, "b": y + h - bottom - total}.get(anchor, y + top)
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
    tree = root.find("p:cSld/p:spTree", NS)
    for child in tree:
        shape = child
        if child.tag == f"{{{MC}}}AlternateContent":
            choice = child.find("mc:Choice", NS)
            shape = choice[0] if choice is not None and len(choice) else None
        if shape is None or shape.tag in (f"{{{P}}}nvGrpSpPr", f"{{{P}}}grpSpPr"):
            continue
        name = shape.find(".//p:cNvPr", NS)
        if name is not None and name.get("name", "").startswith("logo-"):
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
            found = text_lines(shape, box)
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


# ---------------------------------------------------------------- apply

class Placer:
    def __init__(self, data: dict[str, bytes], logo_dir: Path) -> None:
        self.data = data
        self.logo_dir = logo_dir
        self.placed: list[dict] = []
        self.skipped: list[dict] = []

    def clear(self, part: str) -> ET._Element:
        """Remove logos added by an earlier run so applying again replaces them."""
        root = ET.fromstring(self.data[part])
        rels = ET.fromstring(self.data[rels_name(part)]) if rels_name(part) in self.data else None
        for pic in root.xpath("//p:pic[p:nvPicPr/p:cNvPr[starts-with(@name, 'logo-')]]", namespaces=NS):
            rid = pic.find(".//a:blip", NS).get(f"{{{R}}}embed")
            pic.getparent().remove(pic)
            if rels is not None and not root.xpath(f"//*[@r:embed='{rid}' or @r:link='{rid}' or @r:id='{rid}']", namespaces=NS):
                for rel in rels:
                    if rel.get("Id") == rid:
                        rels.remove(rel)
        if rels is not None:
            self.data[rels_name(part)] = ET.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True)
        return root

    def add(self, root: ET._Element, part: str, filename: str, rect: tuple, name: str, descr: str) -> None:
        media = f"ppt/media/logo-{filename}"
        self.data[media] = (self.logo_dir / filename).read_bytes()
        rels_part = rels_name(part)
        rels = ET.fromstring(self.data[rels_part]) if rels_part in self.data else ET.Element(f"{{{PR}}}Relationships", nsmap={None: PR})
        target = posixpath.relpath(media, posixpath.dirname(part))
        rid = next((rel.get("Id") for rel in rels if rel.get("Target") == target), None)
        if rid is None:
            used = {rel.get("Id") for rel in rels}
            rid = next(f"rId{i}" for i in range(1, 10000) if f"rId{i}" not in used)
            ET.SubElement(rels, f"{{{PR}}}Relationship", Id=rid, Type=IMAGE, Target=target)
        self.data[rels_part] = ET.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True)
        shape_id = max([int(v) for v in root.xpath("//p:cNvPr/@id", namespaces=NS)] or [1]) + 1
        x, y, w, h = (str(int(round(v * EMU))) for v in rect)
        pic = ET.fromstring(
            f'<p:pic xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}"><p:nvPicPr>'
            f'<p:cNvPr id="{shape_id}" name="{name}" descr=""/>'
            '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
            f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')
        pic.find("p:nvPicPr/p:cNvPr", NS).set("descr", descr)
        root.find("p:cSld/p:spTree", NS).append(pic)

    def cover(self, part: str, logos: list[dict], row: str, slide_w: float, slide_h: float) -> None:
        usable = [item for item in logos if item["files"].get("on_light")][:2]
        if not usable:
            return
        root = self.clear(part)
        taken, lines = occupied(root, self.data, part)
        number = [box_of(s, self.data, part) for s in root.iter(f"{{{P}}}sp")
                  if s.find("p:nvSpPr/p:nvPr/p:ph[@type='sldNum']", NS) is not None]
        number = [b for b in number if b]
        margin = max(0.3, slide_w - (number[0][0] + number[0][2])) if number else 0.46
        target, widest = slide_h * 0.0773, slide_w * 0.24
        sizes = []
        for index, item in enumerate(usable):
            ratio = item["aspect"]["full"]
            height = min(target * (0.8 if index and ratio > 5 else 1.0), widest / ratio)
            sizes.append((height * ratio, height))
        rows = sorted(lines, key=lambda r: r[1])
        candidates = []
        if rows and row in ("auto", "bottom"):
            candidates.append(("bottom", rows[-1][1] + rows[-1][3] / 2))
        if rows and row in ("auto", "top"):
            candidates.append(("top", rows[0][1] + rows[0][3] / 2))
        attempts = [(label, centre, scale) for label, centre in candidates for scale in (1.0, 0.85, 0.7)]
        for label, centre, scale in attempts:
            rects = []
            for index, (w, h) in enumerate(sizes):
                w, h = w * scale, h * scale
                x = margin if index == 0 else slide_w - margin - w
                y = min(max(centre - h / 2, 0.15), slide_h - 0.2 - h)
                rects.append((x, y, w, h))
            if not any(too_close(r, taken) for r in rects):
                for item, rect in zip(usable, rects):
                    self.add(root, part, item["files"]["on_light"], rect, f"logo-{item['role']}",
                             item.get("name") or ROLE_NAMES.get(item["role"], ""))
                    self.placed.append({"part": part, "where": f"cover-{label}", "role": item["role"],
                                        "rect_in": [round(v, 2) for v in rect]})
                self.data[part] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                return
        self.data[part] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        self.skipped.append({"part": part, "where": "cover", "reason": "封面上下两行都没有足够空白，未放置；请先调整封面或手动放置"})

    def contents(self, part: str, logos: list[dict], slides_using: list[str], slide_w: float, slide_h: float) -> None:
        root = self.clear(part)
        bar, bar_color = None, None
        for shape in root.findall("p:cSld/p:spTree/p:sp", NS):
            if shape.find("p:nvSpPr/p:nvPr/p:ph", NS) is not None:
                continue
            box = box_of(shape, self.data, part)
            color = shape.find("p:spPr/a:solidFill/a:srgbClr", NS)
            if box and color is not None and box[1] <= 0.02 * slide_h and box[2] >= 0.9 * slide_w and box[3] <= 0.25 * slide_h:
                bar, bar_color = box, color.get("val")
                break
        if bar is None:
            self.data[part] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            self.skipped.append({"part": part, "where": "contents", "reason": "目录版式顶部没有通栏色块，未放置"})
            return
        rgb = [int(bar_color[i:i + 2], 16) for i in (0, 2, 4)]
        dark = (0.2126 * rgb[0] + 0.7152 * rgb[1] + 0.0722 * rgb[2]) < 140
        key = "emblem_on_dark" if dark else "emblem_on_light"
        marks = [item for item in logos if item["files"].get(key)]
        for item in logos:
            if not item["files"].get(key):
                self.skipped.append({"part": part, "where": "contents", "role": item["role"],
                                     "reason": "没有可用于该底色的独立徽标，目录栏不放完整标识"})
        number = next((box_of(s, self.data, part) for s in root.iter(f"{{{P}}}sp")
                       if s.find("p:nvSpPr/p:nvPr/p:ph[@type='sldNum']", NS) is not None), None)
        right = (number[0] + number[2] - 0.1 - 0.8) if number else slide_w - 1.2
        height = bar[3] * 0.48
        x = right - 0.22
        rects = []
        for item in reversed(marks):
            ratio = item["aspect"]["emblem"] or 1.0
            w = height * ratio
            x -= w
            rects.append((item, (x, bar[1] + (bar[3] - height) / 2, w, height)))
            x -= 0.14
        title_end = 0.0
        for slide in slides_using:
            for shape in ET.fromstring(self.data[slide]).iter(f"{{{P}}}sp"):
                ph = shape.find("p:nvSpPr/p:nvPr/p:ph", NS)
                if ph is not None and ph.get("type") != "sldNum" and (box := box_of(shape, self.data, slide)) and box[1] < bar[1] + bar[3]:
                    title_end = max([title_end] + [r[0] + r[2] for r in text_lines(shape, box)])
        if rects and title_end > min(r[1][0] for r in rects) - 0.2:
            self.skipped.append({"part": part, "where": "contents", "reason": "目录标题较长，与徽标位置冲突，未放置"})
            rects = []
        for item, rect in reversed(rects):
            self.add(root, part, item["files"][key], rect, f"logo-{item['role']}-emblem",
                     item.get("name") or ROLE_NAMES.get(item["role"], ""))
            self.placed.append({"part": part, "where": "contents-bar", "role": item["role"],
                                "rect_in": [round(v, 2) for v in rect]})
        self.data[part] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def apply(source: Path, output: Path, logo_dir: Path, where: set[str], row: str) -> dict:
    if output.exists() or output.resolve() == source.resolve():
        raise ValueError("请使用新的输出文件名，保留原始PPT")
    logos = load_manifest(logo_dir)["logos"]
    if not logos:
        raise ValueError(f"尚未登记logo：先运行 register（登记目录 {logo_dir}）")
    names, data = read_package(source)
    width, height = (v / EMU for v in slide_size(data))
    order = slide_order(data)
    placer = Placer(data, logo_dir)
    if "cover" in where and order:
        placer.cover(order[0], logos, row, width, height)
    if "contents" in where:
        layouts = {}
        for slide in order:
            layout = related(data, slide, "slideLayout")
            layouts.setdefault(layout, []).append(slide)
        for layout, slides in layouts.items():
            match = re.search(rb'<p:cSld[^>]*name="([^"]*)"', data[layout])
            if match and match.group(1).decode("utf-8") == "目录":
                placer.contents(layout, logos, slides, width, height)
    types = ET.fromstring(data["[Content_Types].xml"])
    if not types.xpath("c:Default[@Extension='png']", namespaces={"c": CT}):
        ET.SubElement(types, f"{{{CT}}}Default", Extension="png", ContentType="image/png")
        data["[Content_Types].xml"] = ET.tostring(types, xml_declaration=True, encoding="UTF-8", standalone=True)
    referenced = {resolve(part[:-len(".rels")].replace("/_rels/", "/"), rel.get("Target"))
                  for part in data if part.endswith(".rels")
                  for rel in ET.fromstring(data[part]) if rel.get("TargetMode") != "External"}
    for media in [n for n in data if n.startswith("ppt/media/logo-") and n not in referenced]:
        del data[media]
    order_out = [n for n in names if n in data] + [n for n in data if n not in names]
    with zipfile.ZipFile(output, "x", zipfile.ZIP_DEFLATED) as archive:
        for name in order_out:
            archive.writestr(name, data[name])
    return {"output": str(output), "placed": placer.placed, "skipped": placer.skipped,
            "check": "渲染封面与目录页，确认标识与原有元素协调、不遮挡、不拥挤"}


# ---------------------------------------------------------------- CLI

def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--logo-dir", type=Path, default=DEFAULT_DIR, help="登记目录，默认本技能的 .local/logos")
    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("status", help="列出已登记的logo与inbox中待处理的文件")
    p_find = sub.add_parser("find", help="从旧PPT中提取候选logo")
    p_find.add_argument("--source", type=Path, required=True)
    p_find.add_argument("--out-dir", type=Path, required=True, help="候选图片输出目录（建议用临时目录）")
    p_reg = sub.add_parser("register", help="登记一个logo")
    p_reg.add_argument("--role", choices=sorted(ROLE_ORDER), required=True)
    p_reg.add_argument("--image", type=Path, required=True)
    p_reg.add_argument("--name", default="", help="机构名称，写入图片的替代文字")
    p_reg.add_argument("--color", default=MAIN_BLUE, help="单色浅色logo在白底上改用的颜色，默认主蓝 084B99")
    p_reg.add_argument("--tint", action="store_true", help="深色单色logo也改为 --color（默认保留原色）")
    p_apply = sub.add_parser("apply", help="把已登记的logo加入PPT")
    p_apply.add_argument("--source", type=Path, required=True)
    p_apply.add_argument("--output", type=Path, required=True)
    p_apply.add_argument("--where", default="cover,contents", help="cover、contents，逗号分隔")
    p_apply.add_argument("--cover-row", choices=("auto", "bottom", "top"), default="auto",
                         help="封面放置的行：默认先试最底一行文字的两侧，再试最上一行")
    args = parser.parse_args()
    try:
        if args.command == "status":
            result = status(args.logo_dir)
        elif args.command == "find":
            result = find(args.source, args.out_dir)
        elif args.command == "register":
            result = register(args.logo_dir, args.role, args.image, args.name, args.color.lstrip("#").upper(), args.tint)
        else:
            where = {w.strip() for w in args.where.split(",") if w.strip()}
            result = apply(args.source, args.output, args.logo_dir, where, args.cover_row)
    except (ValueError, KeyError, zipfile.BadZipFile, OSError) as error:
        print(json.dumps({"error": str(error)}, ensure_ascii=False))
        sys.exit(1)
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
