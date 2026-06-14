from __future__ import annotations

import shutil
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image
from PIL import Image as PILImage

from markbundle.xlsx import export_xlsx_to_folder

FIXTURE_DIR = Path(__file__).resolve().parents[1] / "data" / "xlsx"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
SHEET_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/threadedComment"

ET.register_namespace("", REL_NS)
ET.register_namespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")


def build() -> None:
    if FIXTURE_DIR.exists():
        shutil.rmtree(FIXTURE_DIR)
    FIXTURE_DIR.mkdir(parents=True)

    _build_basic()
    _build_comments()
    _build_images()
    _build_threaded_comments()
    _build_metadata()

    for workbook_path in sorted(FIXTURE_DIR.glob("*/*.xlsx")):
        export_xlsx_to_folder(workbook_path, workbook_path.parent / f"{workbook_path.stem}.markbundle")


def _fixture_path(name: str) -> Path:
    path = FIXTURE_DIR / name
    path.mkdir(parents=True, exist_ok=True)
    return path


def _build_basic() -> None:
    fixture_path = _fixture_path("basic")
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Summary"
    summary["A1"] = "Task"
    summary["B1"] = "Status"
    summary["A2"] = "Write fixture"
    summary["B2"] = "Done"
    summary["A3"] = "Review output"
    summary["B3"] = "Pending"

    details = workbook.create_sheet("Details")
    details["A1"] = "Item"
    details["B1"] = "Quantity"
    details["A2"] = "Apple"
    details["B2"] = "3"
    details["A3"] = "Orange"
    details["B3"] = "5"
    workbook.save(fixture_path / "basic.xlsx")
    workbook.close()


def _build_comments() -> None:
    fixture_path = _fixture_path("comments")
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Comments"
    sheet["A1"] = "value"
    sheet["A1"].comment = Comment("remember this", "Tam")
    sheet["A2"] = "name|details"
    sheet["B2"] = "first line\nsecond|line"
    sheet["A3"] = "<sub>💬 keep me</sub>"
    sheet["B3"] = '<img src="x">'
    sheet["C3"] = "plain"
    sheet["C3"].comment = Comment("line 1\nA|B <script>", "Ann <Admin>")
    workbook.save(fixture_path / "comments.xlsx")
    workbook.close()


def _build_images() -> None:
    fixture_path = _fixture_path("images")
    with TemporaryDirectory() as temp_dir:
        temp_path = Path(temp_dir)
        first = temp_path / "first.png"
        second = temp_path / "second.png"
        PILImage.new("RGB", (120, 60), "#ffcc00").save(first)
        PILImage.new("RGB", (80, 40), "#3366ff").save(second)

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Images"
        sheet["A1"] = "before image"
        first_image = Image(first)
        first_image.width = 120
        first_image.height = 60
        sheet.add_image(first_image, "B2")
        second_image = Image(second)
        second_image.width = 80
        second_image.height = 40
        sheet.add_image(second_image, "D4")
        workbook.save(fixture_path / "images.xlsx")
        workbook.close()


def _build_metadata() -> None:
    fixture_path = _fixture_path("metadata")
    workbook_path = fixture_path / "metadata.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Metadata"
    sheet["A1"] = "Label"
    sheet["B1"] = "Value"
    sheet["A2"] = "Formula source"
    sheet["B2"] = "2"
    sheet["C2"] = "3"
    sheet["A3"] = "Internal link"
    sheet["B3"] = "Go to A1"
    sheet["B3"].hyperlink = "#Metadata!A1"
    sheet["A4"] = "External link"
    sheet["B4"] = "Example"
    sheet["B4"].hyperlink = "https://example.com"
    sheet["A5"] = "Google style comment"
    sheet["B5"] = "commented value"
    sheet["B5"].comment = Comment(
        "======\n"
        "ID#comment-001\n"
        "Analyst Nova    (2026-06-05 03:14:11)\n"
        "Please verify the totals after refreshing the sample dashboard.",
        "",
    )
    sheet["D2"] = "=SUM(B2:C2)"
    sheet.sheet_format.defaultRowHeight = 18
    sheet.sheet_format.defaultColWidth = 12
    sheet.column_dimensions["A"].width = 24
    sheet.column_dimensions["D"].width = 10
    sheet.column_dimensions["D"].hidden = True
    sheet.row_dimensions[2].height = 36
    sheet.row_dimensions[8].hidden = True
    workbook.save(workbook_path)
    workbook.close()
    _patch_formula_cached_value(workbook_path, sheet_path="xl/worksheets/sheet1.xml", cell="D2", value="5")


def _build_threaded_comments() -> None:
    fixture_path = _fixture_path("threaded-comments")
    workbook_path = fixture_path / "threaded-comments.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Threaded"
    sheet["A1"] = "resolved cell"
    sheet["A1"].comment = Comment(
        "[Threaded comment]\n"
        " Your version of Excel allows you to read this threaded comment; however, any edits to it will get removed "
        "if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n"
        "Comment:\n"
        "\tResolved text\n",
        "tc={person-resolved}",
    )
    sheet["B2"] = "open cell"
    sheet["B2"].comment = Comment(
        "[Threaded comment]\n"
        " Your version of Excel allows you to read this threaded comment; however, any edits to it will get removed "
        "if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n"
        "Comment:\n"
        "\tOpen text\n",
        "tc={person-open}",
    )
    workbook.save(workbook_path)
    workbook.close()

    _patch_threaded_comment_parts(workbook_path)


def _patch_formula_cached_value(workbook_path: Path, *, sheet_path: str, cell: str, value: str) -> None:
    with ZipFile(workbook_path) as archive:
        worksheet = ET.fromstring(archive.read(sheet_path))
        namespace = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        cell_element = worksheet.find(f".//main:c[@r='{cell}']", namespace)
        if cell_element is None:
            raise ValueError(f"Missing cell {cell} in {sheet_path}")
        value_element = cell_element.find("main:v", namespace)
        if value_element is None:
            value_element = ET.SubElement(
                cell_element,
                "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v",
            )
        value_element.text = value
        replacement = ET.tostring(worksheet, encoding="utf-8", xml_declaration=True)

        with TemporaryDirectory() as temp_dir:
            temp_path = Path(temp_dir) / workbook_path.name
            with ZipFile(temp_path, "w", ZIP_DEFLATED) as output:
                for item in archive.infolist():
                    if item.filename == sheet_path:
                        output.writestr(sheet_path, replacement)
                    else:
                        output.writestr(item, archive.read(item.filename))
            shutil.move(temp_path, workbook_path)


def _patch_threaded_comment_parts(workbook_path: Path) -> None:
    replacements: dict[str, bytes] = {}
    additions = {
        "xl/persons/person.xml": _people_xml(),
        "xl/threadedComments/threadedComment1.xml": _threaded_comments_xml(),
    }

    with ZipFile(workbook_path) as archive:
        sheet_rels_path = "xl/worksheets/_rels/sheet1.xml.rels"
        relationships = ET.fromstring(archive.read(sheet_rels_path))
        existing_ids = {relationship.attrib["Id"] for relationship in relationships}
        rel_id = _next_relationship_id(existing_ids)
        ET.SubElement(
            relationships,
            f"{{{REL_NS}}}Relationship",
            {
                "Id": rel_id,
                "Type": SHEET_REL_TYPE,
                "Target": "../threadedComments/threadedComment1.xml",
            },
        )
        replacements[sheet_rels_path] = ET.tostring(relationships, encoding="utf-8", xml_declaration=True)

        with TemporaryDirectory() as temp_dir:
            temp_path = Path(temp_dir) / workbook_path.name
            with ZipFile(temp_path, "w", ZIP_DEFLATED) as output:
                for item in archive.infolist():
                    if item.filename in replacements:
                        output.writestr(item.filename, replacements[item.filename])
                    else:
                        output.writestr(item, archive.read(item.filename))
                for filename, data in additions.items():
                    output.writestr(filename, data)
            shutil.move(temp_path, workbook_path)


def _next_relationship_id(existing_ids: set[str]) -> str:
    index = 1
    while f"rId{index}" in existing_ids:
        index += 1
    return f"rId{index}"


def _people_xml() -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">'
        '<person displayName="Resolved User" id="{person-resolved}" userId="resolved@example.test" providerId="None"/>'
        '<person displayName="Open User" id="{person-open}" userId="open@example.test" providerId="None"/>'
        '</personList>'
    ).encode("utf-8")


def _threaded_comments_xml() -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">'
        '<threadedComment ref="A1" id="{comment-resolved}" personId="{person-resolved}" '
        'dT="2026-06-01T10:00:00.00" done="1"><text>Resolved text</text></threadedComment>'
        '<threadedComment ref="B2" id="{comment-open}" personId="{person-open}" '
        'dT="2026-06-01T11:00:00.00" done="0"><text>Open text</text></threadedComment>'
        '</ThreadedComments>'
    ).encode("utf-8")


if __name__ == "__main__":
    build()
