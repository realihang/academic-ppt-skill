"""Checks for per-presentation, explicitly supplied institution images."""

import importlib.util
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from lxml import etree as ET

from scripts import brand_logos as logos

ASSETS = Path(__file__).resolve().parents[1] / "assets"
REFERENCE = ASSETS / "reference.pptx"
NS = logos.NS


def write_package(path: Path, data: logos.Package) -> None:
    with zipfile.ZipFile(path, "x", zipfile.ZIP_DEFLATED) as archive:
        for part, content in data.items():
            archive.writestr(part, content)


def roles(data: logos.Package, name: str) -> list[str]:
    root = ET.fromstring(data[name])
    return sorted(node.get("role") for node in root.iter(f"{{{logos.MARK}}}brand"))


class NoLogoTest(unittest.TestCase):
    def test_no_images_means_exact_copy(self) -> None:
        with tempfile.TemporaryDirectory() as tmp, patch.object(logos, "prepare") as prep:
            target = Path(tmp) / "copy.pptx"
            result = logos.apply(REFERENCE, target)
            self.assertEqual(target.read_bytes(), REFERENCE.read_bytes())
            self.assertEqual(result["placed"], [])
            self.assertEqual(result["skipped"], [])
            prep.assert_not_called()

    def test_invalid_inputs_never_overwrite(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "copy.pptx"
            with self.assertRaises(ValueError):
                logos.apply(REFERENCE, target, lab_logo=Path(tmp) / "missing.png")
            self.assertFalse(target.exists())
            target.write_bytes(b"existing")
            with self.assertRaises(ValueError):
                logos.apply(REFERENCE, target)
            self.assertEqual(target.read_bytes(), b"existing")


@unittest.skipUnless(importlib.util.find_spec("PIL"), "optional image tests need Pillow")
class LogoTest(unittest.TestCase):
    def setUp(self) -> None:
        from PIL import Image

        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.school = self.root / "school.png"
        self.lab = self.root / "lab.png"
        Image.new("RGB", (48, 48), "#084B99").save(self.school)
        Image.new("RGB", (48, 48), "#B94714").save(self.lab)

    def test_only_supplied_roles_appear_in_both_aspect_ratios(self) -> None:
        for template in (REFERENCE, ASSETS / "reference-4x3.pptx"):
            before = logos.read_package(template)
            cover, contents, *body = logos.slide_order(before)
            layout = logos.related(before, contents, "slideLayout")
            for selected in (["school"], ["lab"], ["lab", "school"]):
                with self.subTest(template=template.name, selected=selected):
                    target = self.root / (template.stem + "-".join(selected) + ".pptx")
                    options = {role + "_logo": getattr(self, role) for role in selected}
                    logos.apply(template, target, **options)
                    after = logos.read_package(target)
                    self.assertEqual(roles(after, cover), selected)
                    self.assertEqual(roles(after, layout), selected)
                    for name in [contents, *body]:
                        self.assertEqual(before[name], after[name])
                    for name in before:
                        if name.startswith("ppt/notesSlides/"):
                            self.assertEqual(before[name], after[name])

    def test_reapply_only_replaces_requested_role(self) -> None:
        first, second = self.root / "a.pptx", self.root / "b.pptx"
        logos.apply(REFERENCE, first, lab_logo=self.lab, school_logo=self.school)
        logos.apply(first, second, school_logo=self.lab)
        data = logos.read_package(second)
        cover, contents = logos.slide_order(data)[:2]
        for name in [cover, logos.related(data, contents, "slideLayout")]:
            self.assertEqual(roles(data, name), ["lab", "school"])
            root = ET.fromstring(data[name])
            ids = root.xpath(".//p:cNvPr/@id", namespaces=NS)
            self.assertEqual(len(ids), len(set(ids)))
            rels = {rel.get("Id"): rel for rel in logos.relationships(data, name)}
            for rid in root.xpath(".//a:blip/@r:embed", namespaces=NS):
                self.assertIn(logos.resolve(name, rels[rid].get("Target")), data)
        third = self.root / "c.pptx"
        logos.apply(second, third)
        self.assertEqual(second.read_bytes(), third.read_bytes())

    def test_original_picture_with_logo_prefix_is_preserved(self) -> None:
        first, second = self.root / "a.pptx", self.root / "b.pptx"
        logos.apply(REFERENCE, first, school_logo=self.school)
        data = logos.read_package(first)
        cover = logos.slide_order(data)[0]
        page = ET.fromstring(data[cover])
        meta = page.find(".//p:pic/p:nvPicPr/p:cNvPr", NS)
        meta.set("name", "logo-sponsor")
        meta.remove(meta.find("a:extLst", NS))
        data[cover] = logos.xml(page)
        original = self.root / "sponsor.pptx"
        write_package(original, data)
        logos.apply(original, second, lab_logo=self.lab)
        result = logos.read_package(second)
        self.assertIn(b"logo-sponsor", result[cover])
        self.assertEqual(roles(result, cover), ["lab"])

    def test_long_contents_title_uses_layout_font_size(self) -> None:
        data = logos.read_package(REFERENCE)
        cover, contents = logos.slide_order(data)[:2]
        root = ET.fromstring(data[contents])
        heading = root.xpath(
            ".//p:sp[p:nvSpPr/p:nvPr/p:ph[@idx='10']]//a:t", namespaces=NS,
        )[0]
        heading.text = "长" * 21
        data[contents] = logos.xml(root)
        source, target = self.root / "long.pptx", self.root / "marked.pptx"
        write_package(source, data)
        report = logos.apply(source, target, school_logo=self.school)
        result = logos.read_package(target)
        layout = logos.related(result, contents, "slideLayout")
        self.assertEqual(roles(result, cover), ["school"])
        self.assertEqual(roles(result, layout), [])
        self.assertEqual(report["skipped"][0]["part"], layout)

    def test_only_border_connected_background_is_removed(self) -> None:
        from PIL import Image

        crest = Image.new("RGBA", (64, 64), "white")
        crest.paste("red", (4, 4, 60, 60))
        crest.paste("white", (28, 28, 36, 36))
        clean, removed = logos.remove_flat_background(crest)
        self.assertTrue(removed)
        self.assertEqual(clean.getpixel((0, 0))[3], 0)
        self.assertEqual(clean.getpixel((30, 30)), (255, 255, 255, 255))
        crest.save(self.school)
        brand = logos.prepare("school", self.school, "School")
        self.assertIsNone(brand.dark_mark)

    def test_body_only_section_stays_unchanged(self) -> None:
        data = logos.read_package(REFERENCE)
        root = ET.fromstring(data["ppt/presentation.xml"])
        slides = root.find("p:sldIdLst", NS)
        for child in list(slides)[:2]:
            slides.remove(child)
        data["ppt/presentation.xml"] = logos.xml(root)
        short = self.root / "short.pptx"
        target = self.root / "result.pptx"
        write_package(short, data)
        result = logos.apply(short, target, school_logo=self.school)
        self.assertFalse(result["placed"])
        self.assertEqual(short.read_bytes(), target.read_bytes())


if __name__ == "__main__":
    unittest.main()
