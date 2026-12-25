"""Has a chart sheet Excella created been changed since?

A copy of the whole workbook is saved to a private temporary folder, the
sheet's own parts of that file are hashed, and the rest of the file is searched
for references to the sheet. The folder is removed afterwards; if the process
is killed in between, the copy stays in the user's temporary directory
(``excella-fp-*``).

Not detected: VBA held elsewhere, links from other workbooks, references built
as text (``INDIRECT("Ch"&"art!A1")``), a 3D reference that only spans the sheet,
and theme changes. Meant for a sheet that started with no cells: cell text is
not resolved from the shared string table, because any cell at all is a change.
"""

import hashlib
import html
import logging
import posixpath
import re
import shutil
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree

logger = logging.getLogger(__name__)

XLSX = 51  # xlOpenXMLWorkbook

MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RELATION_ID = (
    "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
)

# Elements and attributes Excel rewrites without the user editing anything.
VOLATILE_ELEMENTS = {"selection", "dimension", "numCache", "strCache"}
VOLATILE_ATTRIBUTES = {
    "uid", "tabSelected", "zoomScale", "zoomScaleNormal", "topLeftCell",
    "workbookViewId", "spans", "dyDescent",
}
# Parts that mention sheet names as plain words, not as references.
NOT_REFERENCES = ("docProps/app.xml", "xl/sharedStrings.xml")


class UncheckableSheet(Exception):
    """The sheet cannot be compared reliably, so it must not be deleted."""


def _relations(archive: zipfile.ZipFile, part: str) -> dict[str, str]:
    path = posixpath.join(
        posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels"
    )

    if path not in archive.namelist():
        return {}

    found = {}

    for relation in ElementTree.fromstring(archive.read(path)):
        target = relation.get("Target", "")

        if relation.get("TargetMode") == "External":
            found[relation.get("Id", "")] = "external:" + target
        elif target.startswith("/"):
            found[relation.get("Id", "")] = target.lstrip("/")
        else:
            found[relation.get("Id", "")] = posixpath.normpath(
                posixpath.join(posixpath.dirname(part), target)
            )

    return found


def _local(name: str) -> str:
    return name.split("}")[-1]


def _default_styles(archive: zipfile.ZipFile) -> set[str]:
    """Cell style numbers that look exactly like no style at all.

    Writing a cell and restoring it leaves a copy of the default style which
    differs only in the ``applyNumberFormat`` flag.
    """

    styles = ElementTree.fromstring(archive.read("xl/styles.xml"))
    formats = styles.find(f"{MAIN}cellXfs")

    def look(xf) -> tuple:
        attributes = {
            k: v for k, v in xf.attrib.items() if k != "applyNumberFormat"
        }
        return (
            sorted(attributes.items()),
            [ElementTree.tostring(child) for child in xf],
        )

    if formats is None or not len(formats):
        return set()

    return {str(i) for i, xf in enumerate(formats) if look(xf) == look(formats[0])}


def _canonical(data: bytes, default_styles: set[str]) -> bytes:
    try:
        root = ElementTree.fromstring(data)
    except ElementTree.ParseError:
        return data

    def clean(element) -> None:
        for name in list(element.attrib):
            if _local(name) in VOLATILE_ATTRIBUTES:
                del element.attrib[name]

        for child in list(element):
            clean(child)
            kind = _local(child.tag)
            bare_cell = kind == "c" and set(child.attrib) <= {"r", "s"} and (
                child.get("s", "0") in default_styles | {"0"}
            )
            bare_row = kind == "row" and set(child.attrib) <= {"r"}

            if kind in VOLATILE_ELEMENTS or (
                (bare_cell or bare_row) and len(child) == 0
            ):
                element.remove(child)

    clean(root)
    return ElementTree.tostring(root)


def _read_copy(path: Path, sheet_name: str) -> tuple[tuple, list[str]]:
    with zipfile.ZipFile(path) as archive:
        workbook = ElementTree.fromstring(archive.read("xl/workbook.xml"))
        links = _relations(archive, "xl/workbook.xml")
        sheets = list(workbook.iter(f"{MAIN}sheet"))
        default_styles = _default_styles(archive)
        position, sheet = next(
            (i, s) for i, s in enumerate(sheets) if s.get("name") == sheet_name
        )

        parts: dict[str, str] = {}
        pending = [links[sheet.get(RELATION_ID, "")]]

        while pending:
            part = pending.pop()

            if part in parts:
                continue

            if part.startswith("external:"):
                parts[part] = part
                continue

            parts[part] = hashlib.sha256(
                _canonical(archive.read(part), default_styles)
            ).hexdigest()
            pending.extend(_relations(archive, part).values())

        name = re.escape(sheet_name.casefold())
        quoted = re.escape(sheet_name.replace("'", "''").casefold())
        reference = re.compile(
            rf"(?<![\w.'\]]){name}(!|:[^!'<>\"]*!)"
            rf"|'{quoted}(':|'!|:[^!<>\"]*'!)"
            rf"|sheet=\"{name}\""
        )
        references = [
            item
            for item in archive.namelist()
            if item not in parts
            and item not in NOT_REFERENCES
            and item.endswith((".xml", ".vml"))
            and "comments" not in item.lower()
            and reference.search(
                html.unescape(archive.read(item).decode("utf-8", "replace")).casefold()
            )
        ]

        scoped = sorted(
            (defined.get("name", ""), defined.text or "")
            for defined in workbook.iter(f"{MAIN}definedName")
            if defined.get("localSheetId") == str(position)
        )

        # Part file names are renumbered when other charts appear: compare
        # contents only.
        content = (sorted(parts.values()), sheet.get("state"), scoped)

    return content, sorted(references)


def fingerprint_sheet(book, sheet_name: str) -> tuple[tuple, list[str]]:
    """Return ``(content, parts elsewhere that refer to the sheet)``."""

    if book.api.FileFormat != XLSX:
        raise UncheckableSheet("only .xlsx workbooks can be checked")

    folder = tempfile.mkdtemp(prefix="excella-fp-")

    try:
        copy = Path(folder) / "copy.xlsx"
        book.api.SaveCopyAs(str(copy))
        return _read_copy(copy, sheet_name)

    except Exception as exc:
        raise UncheckableSheet(f"the workbook copy could not be read ({exc})") from exc

    finally:
        try:
            shutil.rmtree(folder)
        except OSError:
            logger.warning("A temporary workbook copy was left in %s", folder)
