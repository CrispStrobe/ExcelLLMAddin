"""Source-only XLAM packaging, with no Excel installation.

Use the reviewed, Excel-authored template to retain UserForm designer streams,
workbook metadata and project references. The text files remain authoritative.
This is not a native VBA compiler or an Excel runtime test.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import tempfile
from pathlib import Path
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
VBA_PART = "xl/vbaProject.bin"
# Workbook, worksheet and chart document modules, recognised by their host class
# (VB_Base) rather than their name: Excel localises those names (DieseArbeitsmappe,
# Tabelle1, ...), and the reviewed template was authored in a German Excel.
HOST_BASE = re.compile(
    r'^Attribute VB_Base = "0\{000208(?:19|20|21)-0000-0000-C000-000000000046\}"$',
    re.MULTILINE | re.IGNORECASE)
NAME_ATTR = re.compile(r'^Attribute VB_Name = "([^"]+)"$', re.MULTILINE)
BASE_ATTR = re.compile(r"^Attribute VB_Base = .*\n", re.MULTILINE)


def git_blob(data: bytes) -> str:
    return hashlib.sha1(f"blob {len(data)}\0".encode("ascii") + data).hexdigest()


def lf(text: str) -> str:
    return text.replace("\r\n", "\n").replace("\r", "\n")


def stream_source(text: str) -> str:
    """Drop the VBE-only class/form designer preamble, not member attributes."""
    text = lf(text)
    name = NAME_ATTR.search(text)
    if name is None:
        raise ValueError("Missing Attribute VB_Name")
    if text[:name.start()].strip() and not text.startswith("VERSION "):
        raise ValueError("Unexpected text before Attribute VB_Name")
    return text[name.start():]


def code_body(text: str) -> str:
    """Separate the leading attribute block from actual form/host code."""
    lines = stream_source(text).splitlines(keepends=True)
    i = 0
    while i < len(lines) and lines[i].startswith("Attribute "):
        i += 1
    return "".join(lines[i:]).strip("\n")


def canonical(text: str) -> str:
    """Compare module source, ignoring only generated class base and EOLs."""
    return BASE_ATTR.sub("", stream_source(text)).rstrip("\n")


def source_files(root: Path) -> dict[str, tuple[Path, str]]:
    paths = sorted([*root.glob("*.bas"), *root.glob("*.cls"),
                    *root.glob("*.frm"), *root.glob("vendor/*.bas"),
                    *root.glob("vendor/*.cls")])
    result = {}
    for path in paths:
        raw = path.read_text(encoding="utf-8-sig")
        name = NAME_ATTR.search(lf(raw))
        if not name or name[1].casefold() != path.stem.casefold():
            raise ValueError(f"{path}: module name does not match file name")
        key = name[1].casefold()
        if key in result:
            raise ValueError(f"Duplicate module: {name[1]}")
        result[key] = (path, raw)
    if not result:
        raise ValueError("No VBA source files")
    return result


def is_host_module(source: str) -> bool:
    return bool(HOST_BASE.search(lf(source)))


def verify_template(root: Path) -> dict:
    lock = json.loads((root / "tools/xlam-template.json").read_text(encoding="utf-8"))
    required = {"ExcelLLMAddin.xlam", "frmLLMPane.frm", "frmLLMPane.frx"}
    if set(lock["git_blobs"]) != required:
        raise ValueError("Invalid template lock: expected workbook and form pair")
    renames = lock.get("renamed_modules", {})
    if not isinstance(renames, dict) or not all(
            isinstance(k, str) and isinstance(v, str) for k, v in renames.items()):
        raise ValueError("Invalid template lock: renamed_modules must map old to new names")
    if len({v.casefold() for v in renames.values()}) != len(renames):
        raise ValueError("Invalid template lock: renamed_modules targets must be unique")
    for rel, expected in lock["git_blobs"].items():
        if git_blob((root / rel).read_bytes()) != expected:
            raise ValueError(f"{rel}: template/form lock mismatch; refresh in Desktop Excel first")
    return lock


def package_parts(path: Path) -> dict[str, str]:
    with ZipFile(path) as book:
        if len(set(book.namelist())) != len(book.namelist()):
            raise ValueError(f"{path}: duplicate ZIP part")
        bad = book.testzip()
        if bad:
            raise ValueError(f"{path}: CRC failure in {bad}")
        if VBA_PART not in book.namelist():
            raise ValueError(f"{path}: missing VBA project")
        types = book.read("[Content_Types].xml")
        if b"application/vnd.ms-excel.addin.macroEnabled.main+xml" not in types:
            raise ValueError(f"{path}: not a macro-enabled Excel add-in")
        if any("vbaprojectsignature" in name.casefold() or name.startswith("_xmlsignatures/")
               for name in book.namelist()):
            raise ValueError("Signed templates are not supported by source-only packaging")
        return {name: hashlib.sha256(book.read(name)).hexdigest()
                for name in book.namelist() if name != VBA_PART}


def build(root: Path, output: Path) -> None:
    from pyopenvba import ExcelFile, VBAModuleKind, check_file

    lock = verify_template(root)
    template = root / "ExcelLLMAddin.xlam"
    if output.resolve() == template.resolve():
        raise ValueError("Output must not overwrite the reviewed XLAM template")
    if output.suffix.lower() != ".xlam":
        raise ValueError("Output must end in .xlam")
    sources = source_files(root)
    parts = package_parts(template)
    output.parent.mkdir(parents=True, exist_ok=True)

    # Work in a temporary directory, publish only a completely checked artifact.
    with tempfile.TemporaryDirectory(dir=output.parent) as temp:
        candidate = Path(temp) / "ExcelLLMAddin.xlam"
        with ExcelFile(template) as book:
            existing = {name.casefold(): name for name in book.module_names()}
            # Modules the template holds under a stale name (e.g. Modul1, imported
            # before its source carried Attribute VB_Name) take their source name.
            for old, new in lock.get("renamed_modules", {}).items():
                if old.casefold() not in existing:
                    raise ValueError(f"Locked rename source missing from template: {old}")
                if new.casefold() not in sources or new.casefold() in existing:
                    raise ValueError(f"Locked rename target invalid: {old} -> {new}")
                book.vba_project().rename_module(existing.pop(old.casefold()), new)
                existing[new.casefold()] = new
            for key, name in existing.items():
                if key not in sources:
                    source = book.get_module(name)
                    if not is_host_module(source) or code_body(source).strip():
                        raise ValueError(f"Untracked executable template module: {name}")
            form_names = {form.name.casefold() for form in book.forms()}
            expected_forms = {key for key, (path, _) in sources.items() if path.suffix == ".frm"}
            if form_names != expected_forms:
                raise ValueError(f"Template form mismatch: {form_names} vs {expected_forms}")
            for key, (path, raw) in sources.items():
                name = path.stem
                if path.suffix == ".frm":
                    # Preserve the locked designer and all host-specific attributes.
                    # Compare the exported code to the template, then rewrite its
                    # existing source so the compiled cache cannot remain stale.
                    original = book.get_module(existing[key])
                    if code_body(original) != code_body(raw):
                        raise ValueError(f"{name}: form code differs from locked template")
                    book.set_module(existing[key], original)
                    continue
                full = lf(raw).replace("\n", "\r\n")
                if key in existing:
                    book.set_module(existing[key], full)
                else:
                    kind = VBAModuleKind.other if path.suffix == ".cls" else VBAModuleKind.standard
                    book.vba_project().add_module(name, full, kind=kind)
            # Rewrite even empty workbook/sheet modules to clear their old caches.
            for key, name in existing.items():
                if key not in sources:
                    book.set_module(name, book.get_module(name))
            expected = {name.casefold(): lf(book.get_module(name)).rstrip("\n")
                        for name in book.module_names()}
            book.save(candidate, full_rebuild=True)

        if package_parts(candidate) != parts:
            raise ValueError("Non-VBA package content changed unexpectedly")
        integrity = check_file(candidate)
        if not integrity.ok:
            raise ValueError(f"XLAM integrity check failed: {integrity.issues}")
        with ExcelFile(candidate) as book:
            actual = {name.casefold(): lf(book.get_module(name)).rstrip("\n")
                      for name in book.module_names()}
            if actual != expected:
                raise ValueError("Module source changed during serialization")
            for key, (path, raw) in sources.items():
                if path.suffix == ".frm":
                    if code_body(actual[key]) != code_body(raw):
                        raise ValueError(f"{path}: form code round-trip mismatch")
                elif canonical(actual[key]) != canonical(raw):
                    raise ValueError(f"{path}: source round-trip mismatch")
            if {form.name.casefold() for form in book.forms()} != expected_forms:
                raise ValueError("UserForm inventory changed during build")
            # MS-OVBA source-only modules have offset zero (no cached p-code).
            if any(module.text_offset != 0 for module in book.vba_project().modules):
                raise ValueError("Stale compiled VBA module cache remains")
        candidate.replace(output)

    metadata = {
        "build": "source-only; requires Desktop Excel smoke testing",
        "template_commit": lock["template_commit"],
        "sha256": hashlib.sha256(output.read_bytes()).hexdigest(),
        "modules": sorted(sources),
        "sources_sha256": {str(path.relative_to(root)): hashlib.sha256(path.read_bytes()).hexdigest()
                           for path, _ in sources.values()},
    }
    output.with_suffix(".build.json").write_text(json.dumps(metadata, indent=2) + "\n", encoding="utf-8")
    print(f"Built {output}: {len(sources)} source modules round-tripped; SHA256 {metadata['sha256']}")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=ROOT)
    parser.add_argument("--output", type=Path, default=ROOT / "dist/ExcelLLMAddin.xlam")
    args = parser.parse_args()
    build(args.root.resolve(), args.output.resolve())


if __name__ == "__main__":
    main()
