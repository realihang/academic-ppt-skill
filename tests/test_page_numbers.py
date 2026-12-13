"""Check numbering with hidden slides in both bundled templates."""
import sys
import unittest
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from refresh_page_numbers import NS, NUMBER_NAME, apply_page_numbers, ordered_slides


class PageNumberTest(unittest.TestCase):
    def test_visible_numbers(self) -> None:
        for template in ('reference.pptx', 'reference-4x3.pptx'):
            with ZipFile(ROOT / 'assets' / template) as archive:
                base = {key: archive.read(key) for key in archive.namelist()}
            parts = ordered_slides(base)
            last = len(parts) - 1
            for hidden in ({last}, set(), {1}, {1, last}, set(range(len(parts)))):
                with self.subTest(template=template, hidden=hidden):
                    data = base.copy()
                    for i, part in enumerate(parts):
                        page = ET.fromstring(data[part])
                        page.set('show', ('false' if i == 1 else '0') if i in hidden else '1')
                        data[part] = ET.tostring(page)
                    total = len(parts) - len(hidden)
                    for _ in range(2):
                        result = apply_page_numbers(data)
                        self.assertEqual(result['visible_slide_count'], total)
                        self.assertEqual(result['slide_count'], len(parts))
                        index = 0
                        for i, part in enumerate(parts):
                            root = ET.fromstring(data[part])
                            shapes = root.xpath(
                                './/p:sp[p:nvSpPr/p:cNvPr[@name=$name]]',
                                name=NUMBER_NAME, namespaces=NS,
                            )
                            if i in hidden:
                                self.assertFalse(shapes)
                                continue
                            index += 1
                            self.assertEqual(len(shapes), 1)
                            value = ''.join(shapes[0].xpath('.//a:t/text()', namespaces=NS))
                            self.assertEqual(value, f'{index}/{total}')
                            field = shapes[0].find('.//a:fld[@type="slidenum"]', NS)
                            self.assertEqual(field is not None, i + 1 == index)
