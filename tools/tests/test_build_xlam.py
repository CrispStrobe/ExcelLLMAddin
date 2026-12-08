"""Tests for the pure-Python checks; CI additionally rebuilds the real XLAM."""
from __future__ import annotations

import hashlib
import json
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import build_xlam as builder


class SourceTests(unittest.TestCase):
    def test_git_blob(self):
        self.assertEqual(builder.git_blob(b""), "e69de29bb2d1d6434b8b29ae775ad8c2e48c5391")

    def test_class_export_normalizes_without_losing_member_attributes(self):
        header = 'Attribute VB_Name = "Foo"\r\n'
        code = 'Option Explicit\r\nPublic Property Get Item() As String\r\nAttribute Item.VB_UserMemId = 0\r\nEnd Property\r\n'
        exported = "VERSION 1.0 CLASS\r\nBEGIN\r\nEND\r\n" + header + code
        stored = header + 'Attribute VB_Base = "0{GUID}"\r\n' + code
        self.assertEqual(builder.canonical(exported), builder.canonical(stored))
        self.assertIn("Attribute Item.VB_UserMemId = 0", builder.canonical(exported))
        self.assertNotEqual(builder.canonical(exported), builder.canonical(exported.replace(" = 0", " = 1")))

    def test_form_designer_preamble_does_not_count_as_code(self):
        export = 'VERSION 5.00\nBegin Form Foo\nEnd\nAttribute VB_Name = "Foo"\nAttribute VB_PredeclaredId = True\nPrivate Sub Ping()\nEnd Sub\n'
        stored = 'Attribute VB_Name = "Foo"\nAttribute VB_Base = "0{GUID}"\nAttribute VB_PredeclaredId = True\nPrivate Sub Ping()\nEnd Sub'
        self.assertEqual(builder.code_body(export), builder.code_body(stored))

    def test_rejects_missing_or_unexpected_header(self):
        for source in ["Option Explicit", 'nonsense\nAttribute VB_Name = "Foo"']:
            with self.subTest(source=source), self.assertRaises(ValueError):
                builder.stream_source(source)

    def test_discovery_rejects_case_insensitive_duplicate_names(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            (root / "vendor").mkdir()
            (root / "Foo.bas").write_text('Attribute VB_Name = "Foo"\n')
            (root / "vendor/foo.cls").write_text('Attribute VB_Name = "foo"\n')
            with self.assertRaisesRegex(ValueError, "Duplicate"):
                builder.source_files(root)

    def test_discovery_rejects_filename_mismatch(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            (root / "Foo.bas").write_text('Attribute VB_Name = "Bar"\n')
            with self.assertRaisesRegex(ValueError, "does not match"):
                builder.source_files(root)


class HostModuleTests(unittest.TestCase):
    def test_host_modules_are_recognised_by_class_not_localised_name(self):
        workbook = 'Attribute VB_Name = "DieseArbeitsmappe"\r\nAttribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"\r\n'
        sheet = 'Attribute VB_Name = "Tabelle1"\nAttribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"\n'
        chart = 'Attribute VB_Name = "Diagramm1"\nAttribute VB_Base = "0{00020821-0000-0000-C000-000000000046}"\n'
        cls = 'Attribute VB_Name = "Sheet1"\nAttribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"\n'
        std = 'Attribute VB_Name = "ThisWorkbook"\nOption Explicit\n'
        for source in (workbook, sheet, chart):
            self.assertTrue(builder.is_host_module(source))
        for source in (cls, std):
            self.assertFalse(builder.is_host_module(source))


class PackageTests(unittest.TestCase):
    def make_package(self, path, *, vba=True, signed=False, addin=True, payload=b"old"):
        with ZipFile(path, "w") as book:
            book.writestr("[Content_Types].xml",
                          b"application/vnd.ms-excel.addin.macroEnabled.main+xml" if addin else b"xlsx")
            book.writestr("xl/workbook.xml", b"<workbook/>")
            if vba:
                book.writestr(builder.VBA_PART, payload)
            if signed:
                book.writestr("xl/vbaProjectSignature.bin", b"signature")

    def test_only_vba_payload_can_change(self):
        with tempfile.TemporaryDirectory() as temp:
            a = Path(temp) / "old.xlam"
            b = Path(temp) / "new.xlam"
            self.make_package(a)
            self.make_package(b, payload=b"new")
            self.assertEqual(builder.package_parts(a), builder.package_parts(b))

    def test_rejects_invalid_packages(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "test.xlam"
            for kwargs in [{"vba": False}, {"signed": True}, {"addin": False}]:
                with self.subTest(kwargs=kwargs):
                    self.make_package(path, **kwargs)
                    with self.assertRaises(ValueError):
                        builder.package_parts(path)

    def test_lock_rejects_drift(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            (root / "tools").mkdir()
            names = ["ExcelLLMAddin.xlam", "frmLLMPane.frm", "frmLLMPane.frx"]
            for name in names:
                (root / name).write_bytes(name.encode())
            lock = {"template_commit": "test", "git_blobs": {
                name: builder.git_blob((root / name).read_bytes()) for name in names}}
            (root / "tools/xlam-template.json").write_text(json.dumps(lock))
            self.assertEqual(builder.verify_template(root), lock)
            (root / names[2]).write_bytes(b"changed")
            with self.assertRaisesRegex(ValueError, "lock mismatch"):
                builder.verify_template(root)

    def test_lock_validates_renamed_modules(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            (root / "tools").mkdir()
            names = ["ExcelLLMAddin.xlam", "frmLLMPane.frm", "frmLLMPane.frx"]
            for name in names:
                (root / name).write_bytes(name.encode())
            blobs = {name: builder.git_blob((root / name).read_bytes()) for name in names}
            for renames in [["Modul1"], {"Modul1": 1}, {"Modul1": "modA", "Modul2": "MODA"}]:
                with self.subTest(renames=renames):
                    lock = {"template_commit": "t", "git_blobs": blobs, "renamed_modules": renames}
                    (root / "tools/xlam-template.json").write_text(json.dumps(lock))
                    with self.assertRaisesRegex(ValueError, "renamed_modules"):
                        builder.verify_template(root)

    def test_repo_import_lists_and_template_lock(self):
        root = builder.ROOT
        names = {path.relative_to(root).as_posix() for path, _ in builder.source_files(root).values()}
        for script in ("Build-Addin.ps1", "Run-Tests.ps1"):
            text = (root / "tools" / script).read_text(encoding="utf-8-sig")
            import re
            listed = {name.replace("\\", "/") for name in
                      re.findall(r'^\s*"([^"]+\.(?:bas|cls|frm))"\s*,?\s*$', text, re.MULTILINE)}
            self.assertEqual(listed, names, script)
        builder.verify_template(root)


if __name__ == "__main__":
    unittest.main()
