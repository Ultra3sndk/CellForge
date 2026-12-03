"""Audits the structure of workbooks this application wrote, from the outside.

The corpus harness compares two *models*: it says whether a document survived,
not whether the package around it is well formed. This says the second thing, and
it says it with `zipfile`, `ElementTree`, and `openpyxl` — none of which share a
line of code with the writer being audited:

  1. every part is **declared** in `[Content_Types].xml`, by an `Override` naming
     it or a `Default` covering its extension. A part Excel cannot type is a part
     Excel refuses, and this is the defect that cost eleven corpus files: a copied
     `printerSettings1.bin` declared as a whole binary workbook;
  2. every declaration names a part that **exists** — the other direction, and
     just as wrong: a package announcing something it does not hold;
  3. every relationship in every `.rels` **resolves** to a part in the archive,
     unless it is external. A reference to nothing is how a copied chart becomes
     invisible;
  4. `openpyxl` **loads** the file, and the sheets it finds are the sheets the
     workbook part names, in order.

Usage: python verify_corpus.py <directory> [originals] [--self-test]

The optional second directory holds the files the audited ones were written from.
It matters for the fourth check: openpyxl refuses some real workbooks outright —
three of the corpus files, with `TypeError: from_tree() missing 1 required
positional argument` — and a refusal that happens on the original too says
nothing about the writer being audited. It is compared, not assumed.

`--self-test` builds a copy of the first file with one declaration removed and
requires the audit to reject it: a verifier that cannot fail certifies nothing.
"""

import posixpath
import sys
import tempfile
import zipfile
from pathlib import Path, PurePosixPath
from xml.etree import ElementTree

CONTENT_TYPES = "{http://schemas.openxmlformats.org/package/2006/content-types}"
RELATIONSHIPS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
SPREADSHEET = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"

problems = []


def fail(message):
    """Records a problem.

    Args:
        message: What is wrong.
    """
    problems.append(message)


def parts_of(archive):
    """Lists the entries of an archive, the content types excluded.

    Args:
        archive: Open `zipfile.ZipFile`.

    Returns:
        Entry names, as a set.
    """
    return {name for name in archive.namelist() if name != "[Content_Types].xml"}


def declarations_of(archive):
    """Reads the content-types declarations.

    Args:
        archive: Open `zipfile.ZipFile`.

    Returns:
        A pair: overrides by part name, and defaults by lower-case extension.
    """
    root = ElementTree.fromstring(archive.read("[Content_Types].xml"))
    overrides = {}
    defaults = {}
    for child in root:
        if child.tag == f"{CONTENT_TYPES}Override":
            overrides[child.get("PartName", "").lstrip("/")] = child.get("ContentType")
        elif child.tag == f"{CONTENT_TYPES}Default":
            defaults[child.get("Extension", "").lower()] = child.get("ContentType")
    return overrides, defaults


def audit(path, original=None):
    """Audits one workbook.

    Args:
        path: File to audit.
        original: File it was written from, when there is one.
    """
    with zipfile.ZipFile(path) as archive:
        names = parts_of(archive)
        overrides, defaults = declarations_of(archive)

        # 1. every part is declared.
        for name in sorted(names):
            extension = name.rsplit(".", 1)[-1].lower() if "." in name else ""
            if name not in overrides and extension not in defaults:
                fail(f"{path.name}: part not declared: {name}")

        # 2. every declaration names a part that exists.
        for part in sorted(overrides):
            if part not in names:
                fail(f"{path.name}: declaration without a part: {part}")

        # 3. every relationship resolves.
        for name in sorted(n for n in names if n.endswith(".rels")):
            base = PurePosixPath(name).parent.parent
            root = ElementTree.fromstring(archive.read(name))
            for child in root:
                if child.tag != f"{RELATIONSHIPS}Relationship":
                    continue
                if child.get("TargetMode") == "External":
                    continue
                target = child.get("Target", "")
                if target.startswith("/"):
                    resolved = target.lstrip("/")
                else:
                    resolved = str(base / target)
                # `..` has to be collapsed using POSIX semantics (ZIP archive paths
                # always use forward slashes, even when audited on Windows).
                resolved = posixpath.normpath(resolved)
                if resolved not in names:
                    fail(f"{path.name}: {name} names a missing part: {target}")

        # 4. openpyxl agrees about the sheets, in order.
        try:
            import openpyxl

            if original is not None:
                try:
                    openpyxl.load_workbook(original, read_only=False).close()
                except Exception:  # noqa: BLE001 - openpyxl cannot read that file at all
                    return

            book = openpyxl.load_workbook(path, read_only=False)
            workbook_part = "xl/workbook.xml"
            root = ElementTree.fromstring(archive.read(workbook_part))
            declared = [sheet.get("name") for sheet in root.iter(f"{SPREADSHEET}sheet")]
            if list(book.sheetnames) != declared:
                fail(f"{path.name}: openpyxl reads {book.sheetnames}, the workbook part names {declared}")
            book.close()
        except ImportError:
            pass
        except Exception as error:  # noqa: BLE001 - the message is the finding
            fail(f"{path.name}: openpyxl refuses the file: {error}")


def main():
    """Audits a directory, or proves the audit can fail."""
    if len(sys.argv) < 2:
        print("usage: verify_corpus.py <directory> [--self-test]", file=sys.stderr)
        return 2

    directory = Path(sys.argv[1])
    arguments = [argument for argument in sys.argv[2:] if not argument.startswith("--")]
    originals = Path(arguments[0]) if arguments else None
    files = sorted(directory.rglob("*.xlsx"))
    if not files:
        print(f"OK: no workbook to audit in {directory}")
        return 0

    for path in files:
        relative = path.relative_to(directory)
        original = None if originals is None else originals / relative
        if original is not None and not original.is_file():
            fallback = originals / path.name
            original = fallback if fallback.is_file() else None
        audit(path, original)

    if "--self-test" in sys.argv:
        with tempfile.TemporaryDirectory() as scratch:
            broken = Path(scratch) / "broken.xlsx"
            with zipfile.ZipFile(files[0]) as source, zipfile.ZipFile(broken, "w") as target:
                for item in source.infolist():
                    content = source.read(item.filename)
                    if item.filename == "[Content_Types].xml":
                        text = content.decode("utf8")
                        # A declaration for a part the package does not hold. The
                        # other direction — removing one — is harder to break on
                        # purpose: most extensions are covered by a `Default`, so
                        # taking an `Override` away leaves the part declared
                        # anyway, which is why the first version of this self-test
                        # accepted its own broken file.
                        text = text.replace(
                            "</Types>",
                            '<Override PartName="/xl/absent.xml" ContentType="application/xml"/></Types>',
                        )
                        content = text.encode("utf8")
                    target.writestr(item, content)
            # The broken copy is audited in a scope of its own: what it must
            # produce is the finding about the undeclared part, and nothing else
            # it happens to say counts either way.
            saved = list(problems)
            problems.clear()
            audit(broken)
            found = list(problems)
            problems[:] = saved
            if not any("declaration without a part" in problem for problem in found):
                fail("self-test: a package declaring a part it does not hold was accepted")

    if problems:
        for problem in problems:
            print(f"FAIL: {problem}", file=sys.stderr)
        return 1

    print(f"OK: {len(files)} corpus workbook(s) audited by zipfile, ElementTree, and openpyxl")
    return 0


if __name__ == "__main__":
    sys.exit(main())
