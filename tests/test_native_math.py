"""Regression checks for PowerPoint math conversion, using only lxml and unittest."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as ET

from scripts import apply_native_math as math
from scripts.finalize_presentation import contains_content, set_text_bold

STYLE = {
    "math_font": "Cambria Math",
    "text_font": "Cambria",
    "accent_mode": "acc",
}
NS = math.NS


def make_slide(*runs: str, width: int = 9000000) -> bytes:
    """Create a real DrawingML paragraph with one text run per argument."""
    slide = ET.fromstring(
        f'<p:sld xmlns:p="{math.P}" xmlns:a="{math.A}">'
        '<p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="7" name="sample"/>'
        '</p:nvSpPr><p:spPr><a:xfrm>'
        f'<a:ext cx="{width}" cy="800000"/>'
        '</a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p>'
        '<a:pPr algn="ctr"><a:defRPr sz="2400"/></a:pPr>'
        '</a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>'
    )
    paragraph = slide.find(".//a:p", NS)
    for value in runs:
        run = ET.SubElement(paragraph, math.a("r"))
        ET.SubElement(run, math.a("t")).text = value
    return ET.tostring(slide)


def converted(text: str) -> ET._Element:
    data, report = math.convert_slide(make_slide(text), 1, STYLE, {})
    if not data or report.errors:
        raise AssertionError(report.errors)
    return ET.fromstring(data)


class NativeMathTest(unittest.TestCase):
    def test_indexed_root_keeps_degree_in_both_views(self) -> None:
        root = converted(r"$\sqrt[3]{8}=2$")
        self.assertEqual(root.findtext(".//m:deg/m:r/m:t", namespaces=NS), "3")
        self.assertEqual(root.findtext(".//mc:Fallback//a:t", namespaces=NS), "³√(8)=2")
        self.assertEqual(root.find(".//mc:Choice//p:cNvPr", NS).get("id"), "7")

    def test_inline_math_with_literal_dollar(self) -> None:
        root = converted(r"\$5，$x_1^2$ 和 $\alpha$")
        self.assertEqual(len(root.findall(".//m:oMath", NS)), 2)
        self.assertIsNotNone(root.find(".//m:sSubSup", NS))
        self.assertIsNone(root.find(".//m:oMathPara", NS))
        self.assertEqual(root.findtext(".//mc:Choice//a:t", namespaces=NS), "$5，")
        self.assertEqual(root.find(".//m:oMath//a:rPr", NS).get("sz"), "2400")

    def test_multiple_complete_runs_and_repeat_conversion(self) -> None:
        first, report = math.convert_slide(make_slide("$x$", " and ", "$y$"), 1, STYLE, {})
        self.assertEqual(report.count, 2)
        second, repeated = math.convert_slide(first, 1, STYLE, {})
        self.assertIsNone(second)
        self.assertEqual(repeated.count, 0)

    def test_adjacent_equations_both_remain_inline(self) -> None:
        data, report = math.convert_slide(make_slide("$x$", "$y$"), 1, STYLE, {})
        self.assertEqual(report.count, 2)
        self.assertIsNone(ET.fromstring(data).find(".//m:oMathPara", NS))

    def test_invisible_delimiters_are_not_periods(self) -> None:
        for text in (r"$\left.\frac{df}{dx}\right|_{x=0}$", r"$\left|x\right.$"):
            with self.subTest(text=text):
                root = converted(text)
                self.assertNotIn(".", "".join(root.xpath(".//m:t/text()", namespaces=NS)))
                self.assertNotIn(".", "".join(root.xpath(".//a:t/text()", namespaces=NS)))

    def test_hyperlinks_survive_in_both_views(self) -> None:
        root = ET.fromstring(make_slide(r"$\frac{a}{b}$"))
        run = root.find(".//a:r", NS)
        props = ET.Element(math.a("rPr"))
        run.insert(0, props)
        rid = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        for name in ["hlinkClick", "hlinkMouseOver"]:
            ET.SubElement(props, math.a(name)).set(rid, "rId9")
        data, _ = math.convert_slide(ET.tostring(root), 1, STYLE, {})
        new = ET.fromstring(data)
        runs = new.xpath(".//mc:Choice//m:r | .//mc:Fallback//a:r", namespaces=NS)
        self.assertGreaterEqual(len(runs), 3)
        for item in runs:
            for name in ["hlinkClick", "hlinkMouseOver"]:
                self.assertEqual(item.find("a:rPr/a:" + name, NS).get(rid), "rId9")

    def test_percentage_spacing_is_not_reduced(self) -> None:
        root = ET.fromstring(make_slide(r"$\frac{x}{y}$"))
        body = root.find(".//p:txBody", NS)
        body.insert(1, ET.Element(math.a("p")))
        props = root.find(".//a:pPr", NS)
        for index, tag in enumerate(("spcBef", "spcAft")):
            spacing = ET.Element(math.a(tag))
            ET.SubElement(spacing, math.a("spcPct"), val="200000")
            props.insert(index, spacing)
        data, _ = math.convert_slide(ET.tostring(root), 1, STYLE, {})
        pct = ET.fromstring(data).xpath(".//mc:Choice//a:spcPct/@val", namespaces=NS)
        self.assertEqual(pct, ["200000", "200000"])

    def test_bold_defaults_preserve_math(self) -> None:
        root = converted(r"结果为 $\frac{1}{2}$")
        set_text_bold(root, True)
        native = root.xpath(".//m:oMath//a:rPr/@b", namespaces=NS)
        self.assertEqual(set(native), {"0"})
        self.assertEqual(root.find(".//mc:Choice//a:r/a:rPr", NS).get("b"), "1")

    def test_native_equation_is_not_an_empty_placeholder(self) -> None:
        root = converted(r"$\frac{1}{2}$")
        choice_shape = root.find(".//mc:Choice/p:sp", NS)
        self.assertTrue(contains_content(choice_shape))

    def test_spacing_and_width_warning(self) -> None:
        slide = make_slide(r"$\frac{123456}{7}$", width=400000)
        data, report = math.convert_slide(slide, 1, STYLE, {})
        self.assertTrue(report.spacing)
        self.assertTrue(any("宽度" in row["check"] for row in report.warnings))
        self.assertIsNotNone(ET.fromstring(data).find(".//m:f", NS))
        _, off = math.convert_slide(slide, 1, dict(STYLE, tall_spacing=False), {})
        self.assertFalse(off.spacing)

    def test_source_errors_report_location(self) -> None:
        for source in (
            r"$\unknown{x}$", r"$x_1_2$", r"$x^2^3$", r"$\mathbf{\alpha}$",
            r"$\color[HTML]{abc}{x}$", r"$\color[RGB]{1,2,3}{x}$", "$中文$",
        ):
            with self.subTest(source=source):
                _, report = math.convert_slide(make_slide(source), 3, STYLE, {})
                self.assertIn("第3页 sample", report.errors[0])
        self.assertIsNotNone(converted(r"$\text{中文}$").find(".//m:oMath", NS))

    def test_valid_colors(self) -> None:
        root = converted(r"$\color[HTML]{ff0000}{x}+\textcolor{blue}{y}$")
        colors = root.xpath(".//m:oMath//a:srgbClr/@val", namespaces=NS)
        self.assertEqual(colors, ["FF0000", "084B99"])

    def test_macro_files_and_expansion_limits(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            macros = Path(tmp) / "symbols.tex"
            macros.write_text(r"\newcommand{\R}{\mathbb{R}}", encoding="utf-8")
            tree = math.parse(r"\R", math.load_macros(macros))
            self.assertEqual(math.plain_spans(tree)[0][0], "ℝ")
            config = Path(tmp) / "symbols.json"
            config.write_text(r'{"\\A":"\\alpha"}', encoding="utf-8")
            self.assertEqual(math.load_macros(config), {"A": r"\alpha"})
            config.write_text('{"A": 0}', encoding="utf-8")
            with self.assertRaises(ValueError):
                math.load_macros(config)
        for body in (r"\A", r"\A" * 8):
            with self.assertRaises(ValueError):
                math.expand_macros(r"\A", {"A": body})

    def test_bad_input_does_not_create_an_output(self) -> None:
        template = Path(__file__).resolve().parents[1] / "assets" / "reference.pptx"
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "input.pptx"
            target = Path(tmp) / "output.pptx"
            with ZipFile(template) as archive:
                parts = {name: archive.read(name) for name in archive.namelist()}
            first = next(iter(math.slide_order(parts)))
            for runs in [(r"$\unknown$",), ("$x_", "1^2$"), ("$x$ and $", "y$")]:
                with self.subTest(runs=runs):
                    parts[first] = make_slide(*runs)
                    with ZipFile(source, "w") as archive:
                        for name, value in parts.items():
                            archive.writestr(name, value)
                    with self.assertRaisesRegex(ValueError, "第1页 sample"):
                        math.apply(source, target, STYLE, {})
                    self.assertFalse(target.exists())
            target.write_bytes(b"keep")
            with self.assertRaises(ValueError):
                math.apply(source, target, STYLE, {})
            self.assertEqual(target.read_bytes(), b"keep")


if __name__ == "__main__":
    unittest.main()
