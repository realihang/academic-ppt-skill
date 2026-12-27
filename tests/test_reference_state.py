"""Check catalog selection, relationship resolution and private state."""

import json
import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from scripts import inspect_reference_state as catalog


class ReferenceStateTest(unittest.TestCase):
    def setUp(self) -> None:
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name).resolve()
        self.local = self.root / ".local"
        self.installed = self.root / "assets/element-reference.pptx"
        self.installed.parent.mkdir()
        self.installed.write_bytes(b"baseline")
        self.working = self.root / "copy.pptx"

    def test_missing_config_uses_library_without_creating_local_state(self) -> None:
        clean = {"pending_pages": [], "needs_reconciliation": False}
        with patch.object(catalog, "inspect_catalog", return_value=clean):
            result = catalog.inspect_state(self.root)
        self.assertTrue(result["ready_for_use"])
        self.assertEqual(Path(result["catalog_path"]), self.installed)
        self.assertFalse(self.local.exists())

    def test_select_edited_copy_and_flag_independent_changes(self) -> None:
        self.local.mkdir()
        config = {
            "catalog_working_copy": str(self.working),
            "last_synced_catalog_sha256": catalog.sha256(self.installed),
        }
        (self.local / "resource-paths.json").write_text(
            json.dumps(config), encoding="utf-8"
        )
        self.working.write_bytes(b"edited")
        clean = {"pending_pages": [], "needs_reconciliation": False}
        with patch.object(catalog, "inspect_catalog", return_value=clean):
            selected = catalog.inspect_state(self.root)
            self.assertFalse(selected["copy_conflict"])
            self.assertFalse(selected["ready_for_use"])
            self.assertTrue(selected["needs_sync"])
            self.assertEqual(Path(selected["catalog_path"]), self.working)
            self.assertEqual(selected["catalog_sha256"], catalog.sha256(self.working))
            self.installed.write_bytes(b"separate edit")
            conflict = catalog.inspect_state(self.root)
            self.assertTrue(conflict["copy_conflict"])
            self.assertFalse(conflict["ready_for_use"])
            self.assertEqual(Path(conflict["catalog_path"]), self.installed)
            self.assertEqual(self.working.read_bytes(), b"edited")

    def test_invalid_config_reports_a_clear_error(self) -> None:
        self.local.mkdir()
        for invalid in ([], {"catalog_working_copy": 1}):
            with self.subTest(invalid=invalid):
                (self.local / "resource-paths.json").write_text(
                    json.dumps(invalid), encoding="utf-8"
                )
                with self.assertRaisesRegex(ValueError, "resource-paths.json"):
                    catalog.inspect_state(self.root)

    def test_redirected_local_state_is_rejected_even_inside_the_repo(self) -> None:
        # Simulate a directory link on Windows without requiring link privileges.
        def resolve(path: Path) -> Path:
            if path.parent == self.local:
                return self.root / "assets" / path.name
            return path

        with patch.object(Path, "resolve", resolve):
            for reader in (catalog.read_history, catalog.read_config):
                with self.subTest(reader=reader.__name__):
                    with self.assertRaisesRegex(ValueError, r"\.local"):
                        reader(self.root)

    def test_absolute_and_relative_package_links_ignore_external_targets(self) -> None:
        rels = (
            '<Relationships>'
            '<Relationship Id="r1" Type="slide" Target="/ppt/slides/1.xml"/>'
            '<Relationship Id="r2" Type="slide" Target="slides/2.xml"/>'
            '<Relationship Id="r3" TargetMode="External" Target="outside"/>'
            '</Relationships>'
        )
        with ZipFile(BytesIO(), "w") as package:
            package.writestr("ppt/_rels/presentation.xml.rels", rels)
            self.assertEqual(
                catalog.relationship_map(package, "ppt/presentation.xml"),
                {
                    "r1": ("ppt/slides/1.xml", "slide"),
                    "r2": ("ppt/slides/2.xml", "slide"),
                },
            )
            self.assertEqual(catalog.relationship_map(package, "other.xml"), {})


if __name__ == "__main__":
    unittest.main()
