import json
import posixpath
from pathlib import Path, PurePosixPath
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font
from typer.testing import CliRunner

from markbundle import app, main
from markbundle import xlsx
from markbundle.xlsx import export_xlsx_to_folder


runner = CliRunner()
FIXTURE_DIR = Path(__file__).parent / "data" / "xlsx"
BASIC_XLSX = FIXTURE_DIR / "basic" / "basic.xlsx"
BASIC_BUNDLE = FIXTURE_DIR / "basic" / "basic.markbundle"
COMMENTS_XLSX = FIXTURE_DIR / "comments" / "comments.xlsx"
COMMENTS_BUNDLE = FIXTURE_DIR / "comments" / "comments.markbundle"
IMAGES_XLSX = FIXTURE_DIR / "images" / "images.xlsx"
IMAGES_BUNDLE = FIXTURE_DIR / "images" / "images.markbundle"
THREADED_COMMENTS_XLSX = FIXTURE_DIR / "threaded-comments" / "threaded-comments.xlsx"
THREADED_COMMENTS_BUNDLE = FIXTURE_DIR / "threaded-comments" / "threaded-comments.markbundle"
METADATA_XLSX = FIXTURE_DIR / "metadata" / "metadata.xlsx"
METADATA_BUNDLE = FIXTURE_DIR / "metadata" / "metadata.markbundle"
FIXTURE_PAIRS = [
    (BASIC_XLSX, BASIC_BUNDLE),
    (COMMENTS_XLSX, COMMENTS_BUNDLE),
    (IMAGES_XLSX, IMAGES_BUNDLE),
    (THREADED_COMMENTS_XLSX, THREADED_COMMENTS_BUNDLE),
    (METADATA_XLSX, METADATA_BUNDLE),
]
OFFICE_RELATIONSHIPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
TEST_NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}


def _relationships(archive: ZipFile, path: str, include_types: bool = False):
    root = ET.fromstring(archive.read(path))
    if include_types:
        return {
            relationship.attrib["Id"]: {
                "target": relationship.attrib["Target"],
                "type": relationship.attrib["Type"],
            }
            for relationship in root
        }
    return {relationship.attrib["Id"]: relationship.attrib["Target"] for relationship in root}


def _package_path(base_path: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(base_path), target))


def _rels_path(package_path: str) -> str:
    package = PurePosixPath(package_path)
    return str(package.parent / "_rels" / f"{package.name}.rels")


def _column_letter(zero_based_index: int) -> str:
    index = zero_based_index + 1
    letters = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def _anchor_cell(anchor) -> str:
    marker = anchor.find("xdr:from", TEST_NS)
    if marker is None:
        return "A1"
    col = int(marker.findtext("xdr:col", default="0", namespaces=TEST_NS))
    row = int(marker.findtext("xdr:row", default="0", namespaces=TEST_NS))
    return f"{_column_letter(col)}{row + 1}"


def _image_extents_by_sheet_cell(path: Path) -> dict[tuple[str, str], tuple[int, int]]:
    extents: dict[tuple[str, str], tuple[int, int]] = {}
    with ZipFile(path) as archive:
        names = set(archive.namelist())
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        workbook_rels = _relationships(archive, "xl/_rels/workbook.xml.rels")
        sheets_element = workbook.find("main:sheets", TEST_NS)
        assert sheets_element is not None
        for sheet in sheets_element:
            rel_id = sheet.attrib[f"{{{OFFICE_RELATIONSHIPS}}}id"]
            sheet_path = _package_path("xl/workbook.xml", workbook_rels[rel_id])
            sheet_rels_path = _rels_path(sheet_path)
            if sheet_rels_path not in names:
                continue
            sheet_rels = _relationships(archive, sheet_rels_path, include_types=True)
            for relationship in sheet_rels.values():
                if not relationship["type"].endswith("/drawing"):
                    continue
                drawing_path = _package_path(sheet_path, relationship["target"])
                if drawing_path not in names:
                    continue
                drawing = ET.fromstring(archive.read(drawing_path))
                for anchor in list(drawing):
                    if anchor.find(".//a:blip", TEST_NS) is None:
                        continue
                    ext = anchor.find("xdr:ext", TEST_NS)
                    assert ext is not None
                    extents[(sheet.attrib["name"], _anchor_cell(anchor))] = (int(ext.attrib["cx"]), int(ext.attrib["cy"]))
    return extents


def _bundle_files(bundle: Path) -> list[Path]:
    return sorted(path.relative_to(bundle) for path in bundle.rglob("*") if path.is_file())


def _assert_bundle_matches_expected(actual: Path, expected: Path) -> None:
    actual_files = _bundle_files(actual)
    expected_files = _bundle_files(expected)
    assert actual_files == expected_files
    for relative_path in expected_files:
        actual_file = actual / relative_path
        expected_file = expected / relative_path
        if relative_path.suffix in {".json", ".md"}:
            assert actual_file.read_text(encoding="utf-8") == expected_file.read_text(encoding="utf-8")
        else:
            assert actual_file.read_bytes() == expected_file.read_bytes()


def _sheet_values(path: Path) -> dict[str, list[list[object]]]:
    workbook = load_workbook(path, data_only=True)
    try:
        return {
            sheet.title: [[cell.value for cell in row] for row in sheet.iter_rows()]
            for sheet in workbook.worksheets
        }
    finally:
        workbook.close()


@pytest.mark.parametrize(("source", "expected_bundle"), FIXTURE_PAIRS)
def test_fixture_xlsx_exports_to_expected_markbundle(source: Path, expected_bundle: Path, tmp_path: Path):
    actual_bundle = export_xlsx_to_folder(source, tmp_path / expected_bundle.name)

    _assert_bundle_matches_expected(actual_bundle, expected_bundle)


@pytest.mark.parametrize(("source", "bundle"), FIXTURE_PAIRS)
def test_fixture_markbundle_imports_to_expected_workbook_values(source: Path, bundle: Path, tmp_path: Path):
    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / source.name)

    assert _sheet_values(rebuilt) == _sheet_values(source)


def test_metadata_fixture_records_dimensions(tmp_path: Path):
    output_dir = export_xlsx_to_folder(METADATA_XLSX, tmp_path / "metadata.markbundle")
    metadata = json.loads((output_dir / "metadata" / "Metadata.json").read_text(encoding="utf-8"))

    assert metadata["dimensions"] == {
        "defaults": {"default_row_height": 18.0, "default_column_width": 12.0},
        "columns": [
            {"column": "A", "width": 24.0},
            {"column": "D", "width": 10.0, "hidden": True},
        ],
        "rows": [
            {"row": 2, "height": 36.0},
            {"row": 8, "hidden": True},
        ],
    }


def test_xlsx_input_exports_to_default_folder_in_current_directory(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)

    result = runner.invoke(app, [str(BASIC_XLSX)])

    assert result.exit_code == 0, result.output
    assert (tmp_path / "basic.markbundle").is_dir()
    assert ((tmp_path / "basic.markbundle") / "manifest.json").is_file()
    assert ((tmp_path / "basic.markbundle") / "index.md").is_file()
    assert "Write fixture" in ((tmp_path / "basic.markbundle") / "index.md").read_text(encoding="utf-8")


def test_export_xlsx_to_folder_default_uses_current_directory(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)

    output_dir = export_xlsx_to_folder(BASIC_XLSX)

    assert output_dir == tmp_path / "basic.markbundle"
    assert (output_dir / "manifest.json").is_file()


def test_xlsx_input_exports_single_workbook_markdown_by_default(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)

    result = runner.invoke(app, [str(BASIC_XLSX)])

    assert result.exit_code == 0, result.output
    output_dir = tmp_path / "basic.markbundle"
    workbook_markdown = output_dir / "index.md"
    assert workbook_markdown.is_file()
    assert not (output_dir / "sheets" / "Details.md").exists()
    markdown = workbook_markdown.read_text(encoding="utf-8")
    assert '## Summary' in markdown
    assert '## Details' in markdown
    assert '# Sheet:' not in markdown
    assert '<!-- markbundle:sheet {"anchor":"sheet1","name":"Summary"} -->' in markdown
    assert '<!-- markbundle:sheet {"anchor":"sheet2","name":"Details"} -->' in markdown
    assert "Write fixture" in markdown


def test_export_manifest_records_shared_workbook_markdown_and_sheet_anchors(tmp_path: Path):
    output_dir = export_xlsx_to_folder(BASIC_XLSX, tmp_path / "basic.markbundle")

    manifest = json.loads((output_dir / "manifest.json").read_text(encoding="utf-8"))

    assert manifest["markdown_mode"] == "combined"
    assert {sheet["sheet_file"] for sheet in manifest["sheets"]} == {"index.md"}
    assert [sheet["sheet_anchor"] for sheet in manifest["sheets"]] == [
        f"sheet{index}" for index in range(1, len(manifest["sheets"]) + 1)
    ]


def test_export_omits_empty_metadata_files_for_plain_sheets(tmp_path: Path):
    output_dir = export_xlsx_to_folder(BASIC_XLSX, tmp_path / "basic.markbundle")

    manifest = json.loads((output_dir / "manifest.json").read_text(encoding="utf-8"))

    assert all("metadata_file" not in sheet for sheet in manifest["sheets"])
    assert not list((output_dir / "metadata").glob("*.json"))


def test_xlsx_export_split_sheets_flag_preserves_per_sheet_markdown_layout(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)

    result = runner.invoke(app, [str(BASIC_XLSX), "--split-sheets"])

    assert result.exit_code == 0, result.output
    output_dir = tmp_path / "basic.markbundle"
    assert (output_dir / "sheets" / "Details.md").is_file()
    assert not (output_dir / "index.md").exists()
    manifest = json.loads((output_dir / "manifest.json").read_text(encoding="utf-8"))
    assert manifest["markdown_mode"] == "split"
    assert all("sheet_anchor" not in sheet for sheet in manifest["sheets"])


def test_project_script_main_dispatches_typer_app(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr("sys.argv", ["markbundle", str(BASIC_XLSX)])

    with pytest.raises(SystemExit) as exit_info:
        main()

    assert exit_info.value.code == 0
    assert (tmp_path / "basic.markbundle").is_dir()
    assert ((tmp_path / "basic.markbundle") / "manifest.json").is_file()


def test_export_uses_safe_sheet_filenames_and_records_them_in_manifest(tmp_path: Path):
    workbook_path = tmp_path / "reserved.xlsx"
    workbook = Workbook()
    workbook.active.title = "CON"
    workbook.active["A1"] = "reserved"
    workbook.create_sheet("A|B<C")["A1"] = "unsafe"
    workbook.save(workbook_path)
    workbook.close()

    output_dir = export_xlsx_to_folder(workbook_path, tmp_path / "reserved_bundle", split_sheets=True)

    manifest = json.loads((output_dir / "manifest.json").read_text(encoding="utf-8"))
    assert manifest["markdown_mode"] == "split"
    assert manifest["sheets"] == [
        {"name": "CON", "sheet_file": "sheets/CON_.md"},
        {"name": "A|B<C", "sheet_file": "sheets/A_B_C.md"},
    ]
    assert (output_dir / "sheets" / "CON_.md").is_file()
    assert (output_dir / "sheets" / "A_B_C.md").is_file()
    assert not list((output_dir / "metadata").glob("*.json"))


def test_export_disambiguates_duplicate_safe_sheet_filenames(tmp_path: Path):
    workbook_path = tmp_path / "duplicate_safe_names.xlsx"
    workbook = Workbook()
    workbook.active.title = "A|B"
    workbook.active["A1"] = "pipe"
    workbook.create_sheet("A_B")["A1"] = "underscore"
    workbook.save(workbook_path)
    workbook.close()

    output_dir = export_xlsx_to_folder(workbook_path, tmp_path / "duplicate_bundle", split_sheets=True)

    manifest = json.loads((output_dir / "manifest.json").read_text(encoding="utf-8"))
    assert manifest["sheets"] == [
        {"name": "A|B", "sheet_file": "sheets/A_B.md"},
        {"name": "A_B", "sheet_file": "sheets/A_B-2.md"},
    ]
    assert "pipe" in (output_dir / "sheets" / "A_B.md").read_text(encoding="utf-8")
    assert "underscore" in (output_dir / "sheets" / "A_B-2.md").read_text(encoding="utf-8")


def test_export_disambiguates_case_insensitive_sheet_filename_collisions():
    used_stems: dict[str, int] = {}

    first = xlsx._unique_stem("Data", used_stems)
    second = xlsx._unique_stem("data", used_stems)
    third = xlsx._unique_stem("DATA", used_stems)

    assert first == "Data"
    assert second == "data-2"
    assert third == "DATA-3"


def test_export_escapes_markdown_pipes_and_embedded_newlines(tmp_path: Path):
    workbook_path = tmp_path / "markdown.xlsx"
    workbook = Workbook()
    workbook.active.title = "Sheet1"
    workbook.active["A1"] = "name|details"
    workbook.active["A2"] = "first line\nsecond|line"
    workbook.save(workbook_path)
    workbook.close()

    output_dir = export_xlsx_to_folder(workbook_path, tmp_path / "markdown_bundle")

    sheet = (output_dir / "index.md").read_text(encoding="utf-8")
    assert "name\\|details" in sheet
    assert "first line<br>second\\|line" in sheet
    assert "first line\nsecond|line" not in sheet


def test_export_closes_workbooks(tmp_path: Path, monkeypatch):
    workbook_path = tmp_path / "close.xlsx"
    workbook = Workbook()
    workbook.active.title = "Sheet1"
    workbook.active["A1"] = "value"
    workbook.save(workbook_path)
    workbook.close()
    closed: list[str] = []

    class TrackingSheet:
        title = "Sheet1"

    class TrackingWorkbook:
        worksheets = [TrackingSheet()]

        def __getitem__(self, key: str):
            assert key == "Sheet1"
            return TrackingSheet()

        def close(self):
            closed.append("closed")

    monkeypatch.setattr("markbundle.xlsx.load_workbook", lambda *args, **kwargs: TrackingWorkbook())
    monkeypatch.setattr("markbundle.xlsx._sheet_comments", lambda *args, **kwargs: [])
    monkeypatch.setattr("markbundle.xlsx._sheet_formulas", lambda *args, **kwargs: [])
    monkeypatch.setattr("markbundle.xlsx._sheet_hyperlinks", lambda *args, **kwargs: [])
    monkeypatch.setattr("markbundle.xlsx._sheet_dimensions", lambda *args, **kwargs: {})
    monkeypatch.setattr("markbundle.xlsx._internal_hyperlink_cell_anchors", lambda *args, **kwargs: {})
    monkeypatch.setattr("markbundle.xlsx._sheet_to_markdown", lambda *args, **kwargs: "")
    monkeypatch.setattr("markbundle.xlsx._extract_images", lambda *args, **kwargs: {})
    monkeypatch.setattr("markbundle.xlsx._extract_threaded_comments", lambda *args, **kwargs: {})

    export_xlsx_to_folder(workbook_path, tmp_path / "close_bundle")

    assert closed == ["closed", "closed"]


def test_export_renders_standard_comments_without_metadata_file(tmp_path: Path):
    output_dir = export_xlsx_to_folder(COMMENTS_XLSX, tmp_path / "comments.markbundle")

    manifest = json.loads((output_dir / "manifest.json").read_text(encoding="utf-8"))
    markdown = (output_dir / "index.md").read_text(encoding="utf-8")

    assert "metadata_file" not in manifest["sheets"][0]
    assert "<sub>💬 Tam: remember this</sub>" in markdown
    assert "<sub>💬 Ann &lt;Admin&gt;: line 1<br>A\\|B &lt;script&gt;</sub>" in markdown


def test_export_cleans_google_style_comment_author_and_text(tmp_path: Path):
    output_dir = export_xlsx_to_folder(METADATA_XLSX, tmp_path / "metadata.markbundle")
    metadata = json.loads((output_dir / "metadata" / "Metadata.json").read_text(encoding="utf-8"))

    assert metadata["comments"] == [
        {
            "cell": "B5",
            "text": "Please verify the totals after refreshing the sample dashboard.",
            "author": "Analyst Nova",
            "id": "comment-001",
            "created_at": "2026-06-05 03:14:11",
            "source": "google_sheets_comment",
        }
    ]
    markdown = (output_dir / "index.md").read_text(encoding="utf-8")
    assert "💬 None" not in markdown
    assert "ID#comment-001" not in markdown
    assert "<sub>💬 Analyst Nova: Please verify the totals after refreshing the sample dashboard.</sub>" in markdown


def test_export_records_formula_metadata_while_markdown_uses_display_value(tmp_path: Path):
    output_dir = export_xlsx_to_folder(METADATA_XLSX, tmp_path / "metadata.markbundle")
    metadata = json.loads((output_dir / "metadata" / "Metadata.json").read_text(encoding="utf-8"))

    assert metadata["formulas"] == [{"cell": "D2", "formula": "=SUM(B2:C2)", "value": "5", "value_type": "n"}]
    markdown = (output_dir / "index.md").read_text(encoding="utf-8")
    assert "=SUM(B2:C2)" not in markdown
    assert "| 2 | Formula source | 2 | 3 | 5 |" in markdown


def test_minimal_export_omits_roundtrip_metadata_but_keeps_markdown_display(tmp_path: Path):
    output_dir = export_xlsx_to_folder(METADATA_XLSX, tmp_path / "metadata.markbundle", minimal=True)
    manifest = json.loads((output_dir / "manifest.json").read_text(encoding="utf-8"))
    markdown = (output_dir / "index.md").read_text(encoding="utf-8")

    assert all("metadata_file" not in sheet for sheet in manifest["sheets"])
    assert not (output_dir / "metadata").exists()
    assert "[Go to A1](#sheet1-cell-a1)" in markdown
    assert "[Example](https://example.com)" in markdown
    assert "<sub>💬 Analyst Nova: Please verify the totals after refreshing the sample dashboard.</sub>" in markdown
    assert "=SUM(B2:C2)" not in markdown
    assert "| 2 | Formula source | 2 | 3 | 5 |" in markdown

    rebuilt = xlsx.import_folder_to_xlsx(output_dir, tmp_path / "minimal.xlsx")
    workbook = load_workbook(rebuilt, data_only=False)
    try:
        sheet = workbook["Metadata"]
        assert sheet["D2"].value == "5"
        assert sheet["B4"].hyperlink.target == "https://example.com"
        assert sheet.row_dimensions[2].height is None
    finally:
        workbook.close()


def test_export_records_custom_sheet_dimensions(tmp_path: Path):
    workbook_path = tmp_path / "dimensions.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Dimensions"
    sheet["A1"] = "wide"
    sheet["B2"] = "tall"
    sheet.sheet_format.defaultRowHeight = 18
    sheet.sheet_format.defaultColWidth = 12
    sheet.column_dimensions["A"].width = 24
    sheet.column_dimensions["D"].width = 10
    sheet.column_dimensions["D"].hidden = True
    sheet.row_dimensions[2].height = 36
    sheet.row_dimensions[8].hidden = True
    workbook.save(workbook_path)
    workbook.close()

    output_dir = export_xlsx_to_folder(workbook_path, tmp_path / "dimensions.markbundle")
    metadata = json.loads((output_dir / "metadata" / "Dimensions.json").read_text(encoding="utf-8"))

    assert metadata["dimensions"] == {
        "defaults": {
            "default_row_height": 18.0,
            "default_column_width": 12.0,
        },
        "columns": [
            {"column": "A", "width": 24.0},
            {"column": "D", "width": 10.0, "hidden": True},
        ],
        "rows": [
            {"row": 2, "height": 36.0},
            {"row": 8, "hidden": True},
        ],
    }


def test_export_does_not_record_rows_only_because_they_have_values(tmp_path: Path):
    workbook_path = tmp_path / "auto-rows.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "AutoRows"
    sheet["A1"] = "normal row"
    sheet["A2"] = "another normal row"
    workbook.save(workbook_path)
    workbook.close()

    output_dir = export_xlsx_to_folder(workbook_path, tmp_path / "auto-rows.markbundle")
    manifest = json.loads((output_dir / "manifest.json").read_text(encoding="utf-8"))

    assert "metadata_file" not in manifest["sheets"][0]


def test_export_collapses_dominant_repeated_row_height_into_default(tmp_path: Path):
    workbook_path = tmp_path / "dominant-row-height.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "DominantRowHeight"
    sheet.sheet_format.defaultRowHeight = 15
    for row_index in range(1, 11):
        sheet.cell(row=row_index, column=1, value=f"row {row_index}")
        sheet.row_dimensions[row_index].height = 15.75
    sheet.row_dimensions[1].height = 28.5
    workbook.save(workbook_path)
    workbook.close()

    output_dir = export_xlsx_to_folder(workbook_path, tmp_path / "dominant-row-height.markbundle")
    metadata = json.loads((output_dir / "metadata" / "DominantRowHeight.json").read_text(encoding="utf-8"))

    assert metadata["dimensions"]["defaults"]["default_row_height"] == 15.75
    assert metadata["dimensions"]["rows"] == [{"row": 1, "height": 28.5}]


def test_export_groups_adjacent_rows_with_same_height(tmp_path: Path):
    workbook_path = tmp_path / "grouped-row-heights.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "GroupedRowHeights"
    for row_index in range(1, 15):
        sheet.cell(row=row_index, column=1, value=f"row {row_index}")
    for row_index in range(2, 5):
        sheet.row_dimensions[row_index].height = 28.5
    for row_index in range(7, 9):
        sheet.row_dimensions[row_index].height = 28.5
    for row_index in range(10, 15):
        sheet.row_dimensions[row_index].height = 35
    sheet.row_dimensions[5].height = 42
    workbook.save(workbook_path)
    workbook.close()

    output_dir = export_xlsx_to_folder(workbook_path, tmp_path / "grouped-row-heights.markbundle")
    metadata = json.loads((output_dir / "metadata" / "GroupedRowHeights.json").read_text(encoding="utf-8"))

    assert metadata["dimensions"]["rows"] == [
        {"row": "2-4", "height": 28.5},
        {"row": 5, "height": 42.0},
        {"row": "7-8", "height": 28.5},
        {"row": "10-14", "height": 35.0},
    ]


def test_import_expands_grouped_row_dimension_ranges(tmp_path: Path):
    bundle = tmp_path / "grouped-row-heights.markbundle"
    (bundle / "metadata").mkdir(parents=True)
    (bundle / "media").mkdir()
    (bundle / "manifest.json").write_text(
        json.dumps(
            {
                "source": "grouped-row-heights.xlsx",
                "type": "xlsx",
                "markdown_mode": "combined",
                "sheets": [
                    {
                        "name": "GroupedRowHeights",
                        "sheet_file": "index.md",
                        "sheet_anchor": "sheet1",
                        "metadata_file": "metadata/GroupedRowHeights.json",
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "index.md").write_text(
        "## GroupedRowHeights\n"
        '<!-- markbundle:sheet {"anchor":"sheet1","name":"GroupedRowHeights"} -->\n\n'
        "|  | A |\n"
        "| --- | --- |\n"
        "| 1-8 | value |\n",
        encoding="utf-8",
    )
    (bundle / "metadata" / "GroupedRowHeights.json").write_text(
        json.dumps(
            {
                "comments": [],
                "images": [],
                "formulas": [],
                "hyperlinks": [],
                "dimensions": {
                    "defaults": {"default_row_height": 15.75},
                    "columns": [],
                    "rows": [
                        {"row": "2-4", "height": 28.5},
                        {"row": 5, "height": 42.0},
                        {"row": "7-8", "height": 28.5},
                    ],
                },
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "grouped-row-heights.xlsx")
    workbook = load_workbook(rebuilt)
    try:
        sheet = workbook["GroupedRowHeights"]
        assert [sheet.row_dimensions[row_index].height for row_index in range(2, 5)] == [28.5, 28.5, 28.5]
        assert sheet.row_dimensions[5].height == 42.0
        assert sheet.row_dimensions[6].height is None
        assert [sheet.row_dimensions[row_index].height for row_index in range(7, 9)] == [28.5, 28.5]
    finally:
        workbook.close()


def test_unique_media_name_disambiguates_reused_basename_from_different_paths():
    used_names: dict[str, str] = {}

    first = xlsx._unique_media_name("xl/media/image.png", used_names)
    second = xlsx._unique_media_name("xl/embeddings/image.png", used_names)
    repeat_first = xlsx._unique_media_name("xl/media/image.png", used_names)

    assert first == "image.png"
    assert second == "image-2.png"
    assert repeat_first == "image.png"


def test_unique_stem_disambiguates_case_insensitive_collisions():
    used_stems: dict[str, int] = {}

    first = xlsx._unique_stem("Data", used_stems)
    second = xlsx._unique_stem("data", used_stems)
    repeat_first = xlsx._unique_stem("Data", used_stems)

    assert first == "Data"
    assert second == "data-2"
    assert repeat_first == "Data-3"



def test_unique_media_name_disambiguates_case_insensitive_output_collisions():
    used_names: dict[str, str] = {}

    first = xlsx._unique_media_name("xl/media/image.png", used_names)
    second = xlsx._unique_media_name("xl/embeddings/IMAGE.png", used_names)
    repeat_first = xlsx._unique_media_name("xl/media/image.png", used_names)

    assert first == "image.png"
    assert second == "IMAGE-2.png"
    assert repeat_first == "image.png"


def test_export_renders_basic_images_without_metadata_file(tmp_path: Path):
    output_dir = export_xlsx_to_folder(IMAGES_XLSX, tmp_path / "images.markbundle")

    manifest = json.loads((output_dir / "manifest.json").read_text(encoding="utf-8"))
    markdown = (output_dir / "index.md").read_text(encoding="utf-8")

    assert "metadata_file" not in manifest["sheets"][0]
    assert (output_dir / "media" / "image1.png").is_file()
    assert (output_dir / "media" / "image2.png").is_file()
    assert 'src="media/image1.png"' in markdown
    assert 'alt="image1.png anchored at B2"' in markdown
    assert 'data-cx="1143000"' in markdown
    assert 'data-cy="571500"' in markdown


def test_export_uses_threaded_comment_display_names(tmp_path: Path):
    output_dir = export_xlsx_to_folder(THREADED_COMMENTS_XLSX, tmp_path / "threaded-comments.markbundle")
    metadata = json.loads((output_dir / "metadata" / "Threaded.json").read_text(encoding="utf-8"))

    assert {comment["cell"]: comment["author"] for comment in metadata["comments"]} == {
        "A1": "Resolved User",
        "B2": "Open User",
    }


def test_export_uses_threaded_comment_text_without_excel_compatibility_wrapper(tmp_path: Path):
    output_dir = export_xlsx_to_folder(THREADED_COMMENTS_XLSX, tmp_path / "threaded-comments.markbundle")
    metadata = json.loads((output_dir / "metadata" / "Threaded.json").read_text(encoding="utf-8"))

    assert {comment["cell"]: comment["text"] for comment in metadata["comments"]} == {
        "A1": "Resolved text",
        "B2": "Open text",
    }


def test_import_restores_formulas_from_metadata(tmp_path: Path):
    rebuilt = xlsx.import_folder_to_xlsx(METADATA_BUNDLE, tmp_path / "metadata.xlsx")
    workbook = load_workbook(rebuilt, data_only=False)
    try:
        assert workbook["Metadata"]["D2"].value == "=SUM(B2:C2)"
    finally:
        workbook.close()


def test_import_formula_cached_string_value_is_readable(tmp_path: Path):
    bundle = tmp_path / "formula-string.markbundle"
    (bundle / "metadata").mkdir(parents=True)
    (bundle / "media").mkdir()
    (bundle / "manifest.json").write_text(
        json.dumps(
            {
                "source": "formula-string.xlsx",
                "type": "xlsx",
                "markdown_mode": "combined",
                "sheets": [
                    {
                        "name": "Sheet1",
                        "sheet_file": "index.md",
                        "sheet_anchor": "sheet1",
                        "metadata_file": "metadata/Sheet1.json",
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "metadata" / "Sheet1.json").write_text(
        json.dumps(
            {
                "comments": [],
                "images": [],
                "formulas": [{"cell": "B1", "formula": '="hello"', "value": "hello"}],
                "hyperlinks": [],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "index.md").write_text(
        "## Sheet1\n"
        '<!-- markbundle:sheet {"anchor":"sheet1","name":"Sheet1"} -->\n\n'
        "|  | A | B |\n"
        "| --- | --- | --- |\n"
        "| 1 | label | hello |\n",
        encoding="utf-8",
    )

    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "formula-string.xlsx")

    formula_workbook = load_workbook(rebuilt, data_only=False)
    try:
        assert formula_workbook["Sheet1"]["B1"].value == '="hello"'
    finally:
        formula_workbook.close()
    cached_workbook = load_workbook(rebuilt, data_only=True)
    try:
        assert cached_workbook["Sheet1"]["B1"].value == "hello"
    finally:
        cached_workbook.close()



def test_import_formula_cached_boolean_value_is_readable(tmp_path: Path):
    bundle = tmp_path / "formula-bool.markbundle"
    (bundle / "metadata").mkdir(parents=True)
    (bundle / "media").mkdir()
    (bundle / "manifest.json").write_text(
        json.dumps(
            {
                "source": "formula-bool.xlsx",
                "type": "xlsx",
                "markdown_mode": "combined",
                "sheets": [
                    {
                        "name": "Sheet1",
                        "sheet_file": "index.md",
                        "sheet_anchor": "sheet1",
                        "metadata_file": "metadata/Sheet1.json",
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "metadata" / "Sheet1.json").write_text(
        json.dumps(
            {
                "comments": [],
                "images": [],
                "formulas": [{"cell": "B1", "formula": '=A1="yes"', "value": "True", "value_type": "b"}],
                "hyperlinks": [],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "index.md").write_text(
        "## Sheet1\n"
        '<!-- markbundle:sheet {"anchor":"sheet1","name":"Sheet1"} -->\n\n'
        "|  | A | B |\n"
        "| --- | --- | --- |\n"
        "| 1 | yes | TRUE |\n",
        encoding="utf-8",
    )

    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "formula-bool.xlsx")

    formula_workbook = load_workbook(rebuilt, data_only=False)
    try:
        assert formula_workbook["Sheet1"]["B1"].value == '=A1="yes"'
    finally:
        formula_workbook.close()
    cached_workbook = load_workbook(rebuilt, data_only=True)
    try:
        assert cached_workbook["Sheet1"]["B1"].value is True
    finally:
        cached_workbook.close()


def test_import_restores_sheet_dimensions_from_metadata(tmp_path: Path):
    bundle = tmp_path / "dimensions.markbundle"
    (bundle / "metadata").mkdir(parents=True)
    (bundle / "media").mkdir()
    (bundle / "manifest.json").write_text(
        json.dumps(
            {
                "source": "dimensions.xlsx",
                "type": "xlsx",
                "markdown_mode": "combined",
                "sheets": [
                    {
                        "name": "Dimensions",
                        "sheet_file": "index.md",
                        "sheet_anchor": "sheet1",
                        "metadata_file": "metadata/Dimensions.json",
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "index.md").write_text(
        "## Dimensions\n"
        '<!-- markbundle:sheet {"anchor":"sheet1","name":"Dimensions"} -->\n\n'
        "|  | A | B |\n"
        "| --- | --- | --- |\n"
        "| 1 | wide |  |\n"
        "| 2 |  | tall |\n",
        encoding="utf-8",
    )
    (bundle / "metadata" / "Dimensions.json").write_text(
        json.dumps(
            {
                "comments": [],
                "images": [],
                "formulas": [],
                "hyperlinks": [],
                "dimensions": {
                    "defaults": {"default_row_height": 18.0, "default_column_width": 12.0},
                    "columns": [
                        {"column": "A", "width": 24.0},
                        {"column": "D", "width": 10.0, "hidden": True},
                    ],
                    "rows": [
                        {"row": 2, "height": 36.0},
                        {"row": 8, "hidden": True},
                    ],
                },
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "dimensions.xlsx")
    workbook = load_workbook(rebuilt)
    try:
        sheet = workbook["Dimensions"]
        assert sheet.sheet_format.defaultRowHeight == 18.0
        assert sheet.sheet_format.defaultColWidth == 12.0
        assert sheet.column_dimensions["A"].width == 24.0
        assert sheet.column_dimensions["D"].width == 10.0
        assert sheet.column_dimensions["D"].hidden is True
        assert sheet.row_dimensions[2].height == 36.0
        assert sheet.row_dimensions[8].hidden is True
        assert sheet.row_dimensions[1].height is None
    finally:
        workbook.close()


def test_import_leaves_rows_without_height_as_default_auto(tmp_path: Path):
    bundle = tmp_path / "auto-height.markbundle"
    (bundle / "metadata").mkdir(parents=True)
    (bundle / "media").mkdir()
    (bundle / "manifest.json").write_text(
        json.dumps(
            {
                "source": "auto-height.xlsx",
                "type": "xlsx",
                "markdown_mode": "combined",
                "sheets": [
                    {
                        "name": "AutoHeight",
                        "sheet_file": "index.md",
                        "sheet_anchor": "sheet1",
                        "metadata_file": "metadata/AutoHeight.json",
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "index.md").write_text(
        "## AutoHeight\n"
        '<!-- markbundle:sheet {"anchor":"sheet1","name":"AutoHeight"} -->\n\n'
        "|  | A |\n"
        "| --- | --- |\n"
        "| 1 | auto |\n",
        encoding="utf-8",
    )
    (bundle / "metadata" / "AutoHeight.json").write_text(
        json.dumps(
            {
                "comments": [],
                "images": [],
                "formulas": [],
                "hyperlinks": [],
                "dimensions": {
                    "defaults": {},
                    "columns": [],
                    "rows": [{"row": 1, "hidden": True}],
                },
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "auto-height.xlsx")
    workbook = load_workbook(rebuilt)
    try:
        sheet = workbook["AutoHeight"]
        assert sheet.row_dimensions[1].hidden is True
        assert sheet.row_dimensions[1].height is None
    finally:
        workbook.close()


def test_export_records_and_renders_threaded_comment_resolved_status(tmp_path: Path):
    output_dir = export_xlsx_to_folder(THREADED_COMMENTS_XLSX, tmp_path / "threaded-comments.markbundle")

    metadata = json.loads((output_dir / "metadata" / "Threaded.json").read_text(encoding="utf-8"))
    assert metadata["comments"] == [
        {
            "cell": "A1",
            "text": "Resolved text",
            "author": "Resolved User",
            "id": "{comment-resolved}",
            "person_id": "{person-resolved}",
            "done": True,
            "status": "resolved",
            "created_at": "2026-06-01T10:00:00.00",
        },
        {
            "cell": "B2",
            "text": "Open text",
            "author": "Open User",
            "id": "{comment-open}",
            "person_id": "{person-open}",
            "done": False,
            "status": "open",
            "created_at": "2026-06-01T11:00:00.00",
        },
    ]

    markdown = (output_dir / "index.md").read_text(encoding="utf-8")
    assert "<sub>💬 Resolved User ({person-resolved}) [resolved]: Resolved text</sub>" in markdown
    assert "<sub>💬 Open User ({person-open}): Open text</sub>" in markdown



def test_import_threaded_comment_metadata_restores_standard_comments_only(tmp_path: Path):
    rebuilt = xlsx.import_folder_to_xlsx(THREADED_COMMENTS_BUNDLE, tmp_path / "threaded-comments.xlsx")

    workbook = load_workbook(rebuilt)
    try:
        sheet = workbook["Threaded"]
        assert sheet["A1"].comment is not None
        assert sheet["A1"].comment.text == "Resolved text"
        assert sheet["A1"].comment.author == "Resolved User"
        assert sheet["B2"].comment is not None
        assert sheet["B2"].comment.text == "Open text"
        assert sheet["B2"].comment.author == "Open User"
    finally:
        workbook.close()

    with ZipFile(rebuilt) as archive:
        names = set(archive.namelist())
    assert "xl/threadedComments/threadedComment1.xml" not in names
    assert "xl/persons/person.xml" not in names


def test_export_strips_exact_excel_threaded_comment_warning_from_legacy_text(tmp_path: Path):
    workbook_path = tmp_path / "legacy-threaded-wrapper.xlsx"
    workbook = Workbook()
    workbook.active.title = "Sheet1"
    workbook.active["A1"] = "value"
    workbook.active["A1"].comment = Comment(
        "[Threaded comment]\n"
        " Your version of Excel allows you to read this threaded comment; however, any edits to it will get removed "
        "if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n"
        "Comment:\n"
        "\t要確認\n",
        "tc={abc}",
    )
    workbook.save(workbook_path)
    workbook.close()

    output_dir = export_xlsx_to_folder(workbook_path, tmp_path / "legacy-threaded-wrapper")
    manifest = json.loads((output_dir / "manifest.json").read_text(encoding="utf-8"))
    markdown = (output_dir / "index.md").read_text(encoding="utf-8")

    assert "metadata_file" not in manifest["sheets"][0]
    assert "Your version of Excel allows you to read this threaded comment" not in markdown
    assert "<sub>💬 tc={abc}: 要確認</sub>" in markdown


def test_export_records_image_display_extents(tmp_path: Path):
    output_dir = export_xlsx_to_folder(IMAGES_XLSX, tmp_path / "images.markbundle")
    original_extents = _image_extents_by_sheet_cell(IMAGES_XLSX)
    markdown = (output_dir / "index.md").read_text(encoding="utf-8")

    for (sheet_name, cell), (cx, cy) in original_extents.items():
        filename = "image1.png" if cell == "B2" else "image2.png"
        assert sheet_name == "Images"
        assert f'alt="{filename} anchored at {cell}"' in markdown
        assert f'data-cx="{cx}"' in markdown
        assert f'data-cy="{cy}"' in markdown


def test_import_preserves_image_display_extents(tmp_path: Path):
    bundle = export_xlsx_to_folder(IMAGES_XLSX, tmp_path / "images.markbundle")
    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "images.xlsx")

    assert _image_extents_by_sheet_cell(rebuilt) == _image_extents_by_sheet_cell(IMAGES_XLSX)


def test_folder_input_rebuilds_values_and_images(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)

    export_xlsx_to_folder(IMAGES_XLSX)

    bundle = tmp_path / "images.markbundle"
    rebuilt = tmp_path / "images.xlsx"
    result = runner.invoke(app, [str(bundle)])

    assert result.exit_code == 0, result.output
    assert rebuilt.is_file()
    workbook = load_workbook(rebuilt)
    try:
        assert "Images" in workbook.sheetnames
        assert workbook["Images"]["A1"].value == "before image"
        assert len(getattr(workbook["Images"], "_images", [])) == 2
    finally:
        workbook.close()


def test_import_folder_to_xlsx_preserves_comments_from_metadata(tmp_path: Path):
    workbook_path = tmp_path / "comments.xlsx"
    workbook = Workbook()
    workbook.active.title = "Sheet1"
    workbook.active["A1"] = "value"
    workbook.active["A1"].comment = Comment("remember this", "Tam")
    workbook.save(workbook_path)
    workbook.close()

    bundle = export_xlsx_to_folder(workbook_path, tmp_path / "comments_bundle")
    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "comments_rebuilt.xlsx")

    rebuilt_workbook = load_workbook(rebuilt)
    try:
        assert rebuilt_workbook["Sheet1"]["A1"].value == "value"
        assert rebuilt_workbook["Sheet1"]["A1"].comment.text == "remember this"
        assert rebuilt_workbook["Sheet1"]["A1"].comment.author == "Tam"
    finally:
        rebuilt_workbook.close()


def test_import_restores_standard_comments_from_markdown_without_metadata(tmp_path: Path):
    bundle = tmp_path / "comments.markbundle"
    (bundle / "media").mkdir(parents=True)
    (bundle / "manifest.json").write_text(
        json.dumps(
            {
                "source": "comments.xlsx",
                "type": "xlsx",
                "markdown_mode": "combined",
                "sheets": [
                    {
                        "name": "Sheet1",
                        "sheet_file": "index.md",
                        "sheet_anchor": "sheet1",
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "index.md").write_text(
        "## Sheet1\n"
        '<!-- markbundle:sheet {"anchor":"sheet1","name":"Sheet1"} -->\n\n'
        "|  | A |\n"
        "| --- | --- |\n"
        "| 1 | value<br><sub>💬 Tam: line 1<br>A\\|B &lt;tag&gt;</sub> |\n",
        encoding="utf-8",
    )

    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "comments.xlsx")
    workbook = load_workbook(rebuilt)
    try:
        comment = workbook["Sheet1"]["A1"].comment
        assert workbook["Sheet1"]["A1"].value == "value"
        assert comment is not None
        assert comment.author == "Tam"
        assert comment.text == "line 1\nA|B <tag>"
    finally:
        workbook.close()


def test_import_restores_images_from_markdown_without_metadata(tmp_path: Path):
    bundle = tmp_path / "images.markbundle"
    (bundle / "media").mkdir(parents=True)
    (bundle / "media" / "image1.png").write_bytes((IMAGES_BUNDLE / "media" / "image1.png").read_bytes())
    (bundle / "manifest.json").write_text(
        json.dumps(
            {
                "source": "images.xlsx",
                "type": "xlsx",
                "markdown_mode": "combined",
                "sheets": [
                    {
                        "name": "Images",
                        "sheet_file": "index.md",
                        "sheet_anchor": "sheet1",
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "index.md").write_text(
        "## Images\n"
        '<!-- markbundle:sheet {"anchor":"sheet1","name":"Images"} -->\n\n'
        "|  | A | B |\n"
        "| --- | --- | --- |\n"
        '| 1 | before | <img src="media/image1.png" alt="image1.png anchored at B1" width="120" data-cx="1143000" data-cy="571500"> |\n',
        encoding="utf-8",
    )

    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "images.xlsx")

    assert _image_extents_by_sheet_cell(rebuilt) == {("Images", "B1"): (1143000, 571500)}


def test_export_renders_whole_cell_text_styles_as_markdown(tmp_path: Path):
    workbook_path = tmp_path / "text-styles.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Styles"
    sheet["A1"] = "Bold"
    sheet["A1"].font = Font(bold=True)
    sheet["A2"] = "Italic"
    sheet["A2"].font = Font(italic=True)
    sheet["A3"] = "Strike"
    sheet["A3"].font = Font(strike=True)
    sheet["A4"] = "All"
    sheet["A4"].font = Font(bold=True, italic=True, strike=True)
    sheet["A5"] = "External"
    sheet["A5"].font = Font(bold=True)
    sheet["A5"].hyperlink = "https://example.com"
    sheet["A6"] = "*literal* ~text~"
    workbook.save(workbook_path)
    workbook.close()

    bundle = export_xlsx_to_folder(workbook_path, tmp_path / "text-styles.markbundle")
    markdown = (bundle / "index.md").read_text(encoding="utf-8")

    assert "| 1 | **Bold** |" in markdown
    assert "| 2 | *Italic* |" in markdown
    assert "| 3 | ~~Strike~~ |" in markdown
    assert "| 4 | ~~***All***~~ |" in markdown
    assert "| 5 | [**External**](https://example.com) |" in markdown
    assert r"| 6 | \*literal\* \~text\~ |" in markdown


def test_import_restores_whole_cell_text_styles_from_markdown(tmp_path: Path):
    bundle = tmp_path / "text-styles.markbundle"
    (bundle / "media").mkdir(parents=True)
    (bundle / "manifest.json").write_text(
        json.dumps(
            {
                "source": "text-styles.xlsx",
                "type": "xlsx",
                "markdown_mode": "combined",
                "sheets": [
                    {
                        "name": "Styles",
                        "sheet_file": "index.md",
                        "sheet_anchor": "sheet1",
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "index.md").write_text(
        "## Styles\n"
        '<!-- markbundle:sheet {"anchor":"sheet1","name":"Styles"} -->\n\n'
        "|  | A |\n"
        "| --- | --- |\n"
        "| 1 | **Bold** |\n"
        "| 2 | *Italic* |\n"
        "| 3 | ~~Strike~~ |\n"
        "| 4 | ~~***All***~~ |\n"
        "| 5 | [**External**](https://example.com) |\n"
        r"| 6 | \*literal\* \~text\~ |" "\n",
        encoding="utf-8",
    )

    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "text-styles.xlsx")

    workbook = load_workbook(rebuilt)
    try:
        sheet = workbook["Styles"]
        assert sheet["A1"].value == "Bold"
        assert sheet["A1"].font.bold is True
        assert sheet["A2"].value == "Italic"
        assert sheet["A2"].font.italic is True
        assert sheet["A3"].value == "Strike"
        assert sheet["A3"].font.strike is True
        assert sheet["A4"].value == "All"
        assert sheet["A4"].font.bold is True
        assert sheet["A4"].font.italic is True
        assert sheet["A4"].font.strike is True
        assert sheet["A5"].value == "External"
        assert sheet["A5"].hyperlink.target == "https://example.com"
        assert sheet["A5"].hyperlink.display == "External"
        assert sheet["A5"].font.bold is True
        assert sheet["A6"].value == "*literal* ~text~"
        assert not sheet["A6"].font.bold
        assert not sheet["A6"].font.italic
        assert not sheet["A6"].font.strike
    finally:
        workbook.close()

    with ZipFile(rebuilt) as archive:
        worksheet = archive.read("xl/worksheets/sheet1.xml").decode("utf-8")

    assert 'ref="A5" display="External"' in worksheet
    assert 'display="**External**"' not in worksheet


def test_import_strips_markdown_style_markers_from_hyperlink_formula_display(tmp_path: Path):
    bundle = tmp_path / "hyperlink-formula-style.markbundle"
    (bundle / "metadata").mkdir(parents=True)
    (bundle / "media").mkdir()
    label = "IN-004 店舗（コード/名称） {Cửa hàng (mã / tên)}"
    (bundle / "manifest.json").write_text(
        json.dumps(
            {
                "source": "hyperlink-formula-style.xlsx",
                "type": "xlsx",
                "markdown_mode": "combined",
                "sheets": [
                    {
                        "name": "Styles",
                        "sheet_file": "index.md",
                        "sheet_anchor": "sheet1",
                        "metadata_file": "metadata/Styles.json",
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "metadata" / "Styles.json").write_text(
        json.dumps(
            {
                "formulas": [
                    {
                        "cell": "A1",
                        "formula": f'=HYPERLINK("#gid=1535415628&range=A5","**{label}**")',
                        "value": f"**{label}**",
                        "value_type": "s",
                    }
                ]
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "index.md").write_text(
        "## Styles\n"
        '<!-- markbundle:sheet {"anchor":"sheet1","name":"Styles"} -->\n\n'
        "|  | A |\n"
        "| --- | --- |\n"
        f"| 1 | [**{label}**](#sheet1-cell-a5) |\n"
        "| 5 | <a id=\"sheet1-cell-a5\"></a>Target |\n",
        encoding="utf-8",
    )

    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "hyperlink-formula-style.xlsx")

    formula_workbook = load_workbook(rebuilt, data_only=False)
    try:
        cell = formula_workbook["Styles"]["A1"]
        assert cell.value == f'=HYPERLINK("#gid=1535415628&range=A5","{label}")'
        assert cell.font.bold is True
    finally:
        formula_workbook.close()
    cached_workbook = load_workbook(rebuilt, data_only=True)
    try:
        assert cached_workbook["Styles"]["A1"].value == label
    finally:
        cached_workbook.close()


def test_export_renders_spreadsheet_headers_and_row_labels(tmp_path: Path):
    workbook_path = tmp_path / "headers.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    sheet["A1"] = "alpha"
    sheet["C2"] = "charlie"
    workbook.save(workbook_path)
    workbook.close()

    output_dir = export_xlsx_to_folder(workbook_path, tmp_path / "headers_bundle")

    markdown = (output_dir / "index.md").read_text(encoding="utf-8")
    assert "## Sheet1" in markdown
    assert "|  | A | B | C |" in markdown
    assert "| --- | --- | --- | --- |" in markdown
    assert "| 1 | alpha |  |  |" in markdown
    assert "| 2 |  |  | charlie |" in markdown


def test_export_renders_fixture_images_inline(tmp_path: Path):
    output_dir = export_xlsx_to_folder(IMAGES_XLSX, tmp_path / "images.markbundle")

    markdown = (output_dir / "index.md").read_text(encoding="utf-8")
    assert '<img src="media/image1.png" alt="image1.png anchored at B2" width="480" data-cx="1143000" data-cy="571500" data-anchor-type="oneCellAnchor">' in markdown
    assert '<img src="media/image2.png" alt="image2.png anchored at D4" width="480" data-cx="762000" data-cy="381000" data-anchor-type="oneCellAnchor">' in markdown


def test_inline_comment_rendering_does_not_corrupt_imported_values(tmp_path: Path):
    workbook_path = tmp_path / "inline_comment_check.xlsx"
    workbook = Workbook()
    workbook.active.title = "Sheet1"
    workbook.active["A1"] = "value"
    workbook.active["A1"].comment = Comment("remember this", "Tam")
    workbook.save(workbook_path)
    workbook.close()

    bundle = export_xlsx_to_folder(workbook_path, tmp_path / "inline_comment_check_bundle")
    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "inline_comment_check_rebuilt.xlsx")

    rebuilt_workbook = load_workbook(rebuilt)
    try:
        assert rebuilt_workbook["Sheet1"]["A1"].value == "value"
    finally:
        rebuilt_workbook.close()


def test_literal_html_like_cell_values_are_escaped_and_roundtrip(tmp_path: Path):
    workbook_path = tmp_path / "literal_markers.xlsx"
    workbook = Workbook()
    workbook.active.title = "Sheet1"
    workbook.active["A1"] = "<sub>💬 keep me</sub>"
    workbook.active["B1"] = '<img src="x">'
    workbook.save(workbook_path)
    workbook.close()

    bundle = export_xlsx_to_folder(workbook_path, tmp_path / "literal_markers_bundle")
    markdown = (bundle / "index.md").read_text(encoding="utf-8")
    assert "&lt;sub&gt;💬 keep me&lt;/sub&gt;" in markdown
    assert "&lt;img src=&quot;x&quot;&gt;" in markdown
    assert '<img src="x">' not in markdown

    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "literal_markers_rebuilt.xlsx")
    rebuilt_workbook = load_workbook(rebuilt)
    try:
        assert rebuilt_workbook["Sheet1"]["A1"].value == "<sub>💬 keep me</sub>"
        assert rebuilt_workbook["Sheet1"]["B1"].value == '<img src="x">'
    finally:
        rebuilt_workbook.close()


def test_comment_inline_rendering_escapes_html_pipes_and_newlines(tmp_path: Path):
    workbook_path = tmp_path / "comment_escape.xlsx"
    workbook = Workbook()
    workbook.active.title = "Sheet1"
    workbook.active["A1"] = "value"
    workbook.active["A1"].comment = Comment("line 1\nA|B <script>", "Ann <Admin>")
    workbook.save(workbook_path)
    workbook.close()

    bundle = export_xlsx_to_folder(workbook_path, tmp_path / "comment_escape_bundle")
    markdown = (bundle / "index.md").read_text(encoding="utf-8")

    assert "<script>" not in markdown
    assert "Ann &lt;Admin&gt;" in markdown
    assert "line 1<br>A\\|B &lt;script&gt;" in markdown


def test_padded_cell_values_roundtrip(tmp_path: Path):
    workbook_path = tmp_path / "padded.xlsx"
    workbook = Workbook()
    workbook.active.title = "Sheet1"
    workbook.active["A1"] = "  padded  "
    workbook.save(workbook_path)
    workbook.close()

    bundle = export_xlsx_to_folder(workbook_path, tmp_path / "padded_bundle")
    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "padded_rebuilt.xlsx")

    rebuilt_workbook = load_workbook(rebuilt)
    try:
        assert rebuilt_workbook["Sheet1"]["A1"].value == "  padded  "
    finally:
        rebuilt_workbook.close()


def test_import_combined_markdown_ignores_prose_around_sheet_table(tmp_path: Path):
    bundle = tmp_path / "notes.markbundle"
    (bundle / "metadata").mkdir(parents=True)
    (bundle / "media").mkdir()
    (bundle / "manifest.json").write_text(
        json.dumps(
            {
                "source": "notes.xlsx",
                "type": "xlsx",
                "markdown_mode": "combined",
                "sheets": [
                    {
                        "name": "Sheet1",
                        "sheet_file": "index.md",
                        "sheet_anchor": "sheet1",
                        "metadata_file": "metadata/Sheet1.json",
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "metadata" / "Sheet1.json").write_text(
        '{"comments": [], "images": [], "formulas": [], "hyperlinks": []}\n',
        encoding="utf-8",
    )
    (bundle / "index.md").write_text(
        "## Sheet1\n"
        '<!-- markbundle:sheet {"anchor":"sheet1","name":"Sheet1"} -->\n\n'
        "Notes before the editable grid.\n\n"
        "|  | A | B |\n"
        "| --- | --- | --- |\n"
        "| 1 | alpha | beta |\n\n"
        "Notes after the editable grid.\n",
        encoding="utf-8",
    )

    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "notes.xlsx")

    rebuilt_workbook = load_workbook(rebuilt)
    try:
        assert rebuilt_workbook["Sheet1"]["A1"].value == "alpha"
        assert rebuilt_workbook["Sheet1"]["B1"].value == "beta"
        assert rebuilt_workbook["Sheet1"].max_row == 1
    finally:
        rebuilt_workbook.close()



def test_markdown_to_rows_ignores_non_table_lines_before_and_after_table():
    markdown = (
        "Heading\n\n"
        "Intro notes\n\n"
        "|  | A | B |\n"
        "| --- | --- | --- |\n"
        "| 1 | alpha | beta |\n\n"
        "Tail notes\n"
    )

    assert xlsx._markdown_to_rows(markdown) == [(1, ["alpha", "beta"])]


def test_expand_row_label_allows_padded_ranges():
    assert xlsx._expand_row_label(" 3-4 ") == [3, 4]


@pytest.mark.parametrize("label", ["3-a", "1-2-3"])
def test_expand_row_label_rejects_malformed_labels(label: str):
    with pytest.raises(ValueError, match=f"Invalid row label: {label!r}"):
        xlsx._expand_row_label(label)


@pytest.mark.parametrize("label", ["0", "0-2"])
def test_expand_row_label_rejects_zero_based_labels(label: str):
    with pytest.raises(ValueError, match=f"Invalid row label: {label!r}"):
        xlsx._expand_row_label(label)


def test_expand_row_label_rejects_descending_ranges():
    with pytest.raises(ValueError, match="Invalid descending row range: '5-3'"):
        xlsx._expand_row_label("5-3")


def _write_minimal_manifest_escape_bundle(bundle: Path, sheet_file: str, metadata_file: str) -> None:
    (bundle / "sheets").mkdir(parents=True)
    (bundle / "metadata").mkdir()
    (bundle / "media").mkdir()
    (bundle / "manifest.json").write_text(
        json.dumps(
            {
                "source": "manual.xlsx",
                "type": "xlsx",
                "sheets": [
                    {
                        "name": "Sheet1",
                        "sheet_file": sheet_file,
                        "metadata_file": metadata_file,
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "sheets" / "Sheet1.md").write_text(
        "|  | A |\n| --- | --- |\n| 1 | value |\n",
        encoding="utf-8",
    )
    (bundle / "metadata" / "Sheet1.json").write_text('{"comments": [], "images": []}\n', encoding="utf-8")


def test_import_rejects_manifest_sheet_file_that_escapes_bundle(tmp_path: Path):
    bundle = tmp_path / "manual_xlsx"
    _write_minimal_manifest_escape_bundle(bundle, "../outside.md", "metadata/Sheet1.json")
    (tmp_path / "outside.md").write_text("|  | A |\n| --- | --- |\n| 1 | outside |\n", encoding="utf-8")

    with pytest.raises(ValueError, match="sheet_file path escapes bundle"):
        xlsx.import_folder_to_xlsx(bundle, tmp_path / "manual.xlsx")


def test_import_rejects_manifest_metadata_file_that_escapes_bundle(tmp_path: Path):
    bundle = tmp_path / "manual_xlsx"
    _write_minimal_manifest_escape_bundle(bundle, "sheets/Sheet1.md", "../outside.json")
    (tmp_path / "outside.json").write_text('{"comments": [], "images": []}\n', encoding="utf-8")

    with pytest.raises(ValueError, match="metadata_file path escapes bundle"):
        xlsx.import_folder_to_xlsx(bundle, tmp_path / "manual.xlsx")


def test_import_rejects_metadata_image_file_that_escapes_bundle(tmp_path: Path):
    bundle = tmp_path / "manual_xlsx"
    _write_minimal_manifest_escape_bundle(bundle, "sheets/Sheet1.md", "metadata/Sheet1.json")
    (tmp_path / "outside.png").write_bytes((IMAGES_BUNDLE / "media" / "image1.png").read_bytes())
    (bundle / "metadata" / "Sheet1.json").write_text(
        json.dumps({"comments": [], "images": [{"cell": "A1", "file": "../outside.png"}]}),
        encoding="utf-8",
    )

    with pytest.raises(ValueError, match="image file path escapes bundle"):
        xlsx.import_folder_to_xlsx(bundle, tmp_path / "manual.xlsx")


def test_import_expands_compacted_rows_and_ignores_rendered_markers(tmp_path: Path):
    bundle = tmp_path / "manual_xlsx"
    (bundle / "sheets").mkdir(parents=True)
    (bundle / "metadata").mkdir()
    (bundle / "media").mkdir()
    (bundle / "media" / "missing.png").write_bytes((IMAGES_BUNDLE / "media" / "image1.png").read_bytes())
    (bundle / "manifest.json").write_text(
        json.dumps(
            {
                "source": "manual.xlsx",
                "type": "xlsx",
                "sheets": [
                    {
                        "name": "Sheet1",
                        "sheet_file": "sheets/Sheet1.md",
                        "metadata_file": "metadata/Sheet1.json",
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "metadata" / "Sheet1.json").write_text('{"comments": [], "images": []}\n', encoding="utf-8")
    (bundle / "sheets" / "Sheet1.md").write_text(
        "|  | A | B |\n"
        "| --- | --- | --- |\n"
        "| 1 | value<br><sub>💬 Tam: note</sub> | <img src=\"../media/missing.png\" alt=\"missing.png anchored at B1\" width=\"480\"> |\n"
        "| 3-4 | abc | abc |\n",
        encoding="utf-8",
    )

    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "manual_rebuilt.xlsx")

    workbook = load_workbook(rebuilt)
    try:
        sheet = workbook["Sheet1"]
        assert sheet["A1"].value == "value"
        assert sheet["B1"].value is None
        assert sheet["A3"].value == "abc"
        assert sheet["B3"].value == "abc"
        assert sheet["A4"].value == "abc"
        assert sheet["B4"].value == "abc"
    finally:
        workbook.close()


def test_export_compacts_identical_rendered_rows(tmp_path: Path):
    workbook_path = tmp_path / "compact.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    for row_index in range(3, 35):
        for column_index in range(1, 4):
            sheet.cell(row=row_index, column=column_index, value="abc")
    sheet["A35"] = "done"
    workbook.save(workbook_path)
    workbook.close()

    output_dir = export_xlsx_to_folder(workbook_path, tmp_path / "compact_bundle")

    markdown = (output_dir / "index.md").read_text(encoding="utf-8")
    assert "|  | A | B-C |" in markdown
    assert "| 3-34 | abc | abc |" in markdown
    assert "| 35 | done |  |" in markdown
    assert "| 3 | abc | abc |" not in markdown



def test_export_compacts_identical_rendered_columns(tmp_path: Path):
    workbook_path = tmp_path / "compact-columns.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    sheet["A1"] = "left"
    for column_index in range(2, 12):
        sheet.cell(row=1, column=column_index, value="same")
        sheet.cell(row=2, column=column_index, value="same2")
    sheet["L1"] = "right"
    workbook.save(workbook_path)
    workbook.close()

    output_dir = export_xlsx_to_folder(workbook_path, tmp_path / "compact_columns_bundle")

    markdown = (output_dir / "index.md").read_text(encoding="utf-8")
    assert "|  | A | B-K | L |" in markdown
    assert "| 1 | left | same | right |" in markdown
    assert "| 2 |  | same2 |  |" in markdown
    assert "|  | A | B | C | D | E | F | G | H | I | J | K | L |" not in markdown


def test_import_expands_compacted_column_ranges(tmp_path: Path):
    bundle = tmp_path / "manual_column_range_xlsx"
    (bundle / "metadata").mkdir(parents=True)
    (bundle / "media").mkdir()
    (bundle / "manifest.json").write_text(
        json.dumps(
            {
                "source": "manual.xlsx",
                "type": "xlsx",
                "markdown_mode": "combined",
                "sheets": [
                    {
                        "name": "Sheet1",
                        "sheet_file": "index.md",
                        "sheet_anchor": "sheet1",
                        "metadata_file": "metadata/Sheet1.json",
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "metadata" / "Sheet1.json").write_text('{"comments": [], "images": []}\n', encoding="utf-8")
    (bundle / "index.md").write_text(
        '# Sheet: Sheet1\n'
        '<!-- markbundle:sheet {"anchor":"sheet1","name":"Sheet1"} -->\n\n'
        '|  | A | B-K | L |\n'
        '| --- | --- | --- | --- |\n'
        '| 1 | left | same | right |\n'
        '| 2 |  | same2 |  |\n',
        encoding="utf-8",
    )

    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "manual_column_range.xlsx")

    workbook = load_workbook(rebuilt)
    try:
        sheet = workbook["Sheet1"]
        assert sheet["A1"].value == "left"
        assert sheet["B1"].value == "same"
        assert sheet["K1"].value == "same"
        assert sheet["L1"].value == "right"
        assert sheet["B2"].value == "same2"
        assert sheet["K2"].value == "same2"
    finally:
        workbook.close()


def test_export_compacts_empty_rows(tmp_path: Path):
    workbook_path = tmp_path / "empty-compact.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    sheet["A1"] = "start"
    sheet["A5"] = "end"
    workbook.save(workbook_path)
    workbook.close()

    output_dir = export_xlsx_to_folder(workbook_path, tmp_path / "empty_compact_bundle")

    markdown = (output_dir / "index.md").read_text(encoding="utf-8")
    assert "| 2-4 |  |" in markdown


def test_folder_import_defaults_to_current_directory_and_strips_markbundle_suffix(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)

    result = runner.invoke(app, [str(BASIC_BUNDLE)])

    assert result.exit_code == 0, result.output
    rebuilt = tmp_path / "basic.xlsx"
    assert rebuilt.is_file()
    assert not (tmp_path / "basic.markbundle.xlsx").exists()
    workbook = load_workbook(rebuilt)
    try:
        assert workbook["Summary"]["A2"].value == "Write fixture"
    finally:
        workbook.close()


def test_legacy_xlsx_suffix_bundle_import_still_derives_base_filename(tmp_path: Path, monkeypatch):
    legacy_bundle = tmp_path / "legacy_xlsx"
    export_xlsx_to_folder(BASIC_XLSX, legacy_bundle)
    output_dir = tmp_path / "out"
    output_dir.mkdir()
    monkeypatch.chdir(output_dir)

    result = runner.invoke(app, [str(legacy_bundle)])

    assert result.exit_code == 0, result.output
    assert (output_dir / "legacy.xlsx").is_file()
    assert not (output_dir / "legacy_xlsx.xlsx").exists()


def test_folder_import_output_option_directory_uses_derived_filename(tmp_path: Path):
    output_dir = tmp_path / "out"

    result = runner.invoke(app, [str(BASIC_BUNDLE), "--output", str(output_dir)])

    assert result.exit_code == 0, result.output
    assert (output_dir / "basic.xlsx").is_file()


def test_folder_import_output_option_xlsx_file_uses_exact_file_path(tmp_path: Path):
    output_file = tmp_path / "out" / "custom.xlsx"

    result = runner.invoke(app, [str(BASIC_BUNDLE), "--output", str(output_file)])

    assert result.exit_code == 0, result.output
    assert output_file.is_file()
    assert not (tmp_path / "out" / "basic.xlsx").exists()


def test_folder_import_output_option_existing_directory_uses_derived_filename(tmp_path: Path):
    output_dir = tmp_path / "existing"
    output_dir.mkdir()

    result = runner.invoke(app, [str(BASIC_BUNDLE), "--output", str(output_dir)])

    assert result.exit_code == 0, result.output
    assert (output_dir / "basic.xlsx").is_file()


def test_folder_import_output_option_no_suffix_creates_missing_parent_directories(tmp_path: Path):
    output_dir = tmp_path / "missing" / "out"

    result = runner.invoke(app, [str(BASIC_BUNDLE), "--output", str(output_dir)])

    assert result.exit_code == 0, result.output
    assert (output_dir / "basic.xlsx").is_file()


def test_export_renders_hyperlinks_without_hyperlink_metadata(tmp_path: Path):
    output_dir = export_xlsx_to_folder(METADATA_XLSX, tmp_path / "metadata.markbundle")
    metadata = json.loads((output_dir / "metadata" / "Metadata.json").read_text(encoding="utf-8"))

    assert "hyperlinks" not in metadata
    markdown = (output_dir / "index.md").read_text(encoding="utf-8")
    assert "[Go to A1](#sheet1-cell-a1)" in markdown
    assert '<a id="sheet1-cell-a1"></a>' in markdown
    assert "[Example](https://example.com)" in markdown


def test_export_renders_internal_hyperlink_to_target_sheet_anchor(tmp_path: Path):
    workbook_path = tmp_path / "internal-link.xlsx"
    workbook = Workbook()
    source = workbook.active
    source.title = "Source"
    source["A1"] = "Go to target"
    source["A1"].hyperlink = "#Target!B2"
    target = workbook.create_sheet("Target")
    target["B2"] = "Target cell"
    workbook.save(workbook_path)
    workbook.close()

    output_dir = export_xlsx_to_folder(workbook_path, tmp_path / "internal-link.markbundle")

    markdown = (output_dir / "index.md").read_text(encoding="utf-8")
    assert "[Go to target](#sheet2-cell-b2)" in markdown
    assert '<a id="sheet2-cell-b2"></a>Target cell' in markdown


def test_sheet_to_markdown_does_not_render_empty_string_hyperlink_cell_as_markdown_link():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    sheet["A1"] = ""
    metadata = {
        "comments": [],
        "images": [],
        "hyperlinks": [
            {"cell": "A1", "target": "https://example.com", "location": None, "display": "", "tooltip": None}
        ],
    }

    markdown = xlsx._sheet_to_markdown(sheet, metadata)

    assert "[](" not in markdown


def test_sheet_to_markdown_expands_bounds_for_blank_hyperlink_only_cells():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    sheet["A1"] = "visible"
    metadata = {
        "comments": [],
        "images": [],
        "hyperlinks": [
            {"cell": "C3", "target": "https://example.com", "location": None, "display": "", "tooltip": None}
        ],
    }

    markdown = xlsx._sheet_to_markdown(sheet, metadata)

    assert "[](" not in markdown
    assert "| B-C |" in markdown
    assert "| 3 |  |  |" in markdown


def test_parse_combined_markdown_keeps_headings_inside_sheet_content():
    markdown = (
        '## First\n'
        '<!-- markbundle:sheet {"anchor":"sheet1","name":"First"} -->\n\n'
        '|  | A |\n'
        '| --- | --- |\n'
        '| 1 | before |\n'
        '## Heading typed in a cell\n'
        '| 2 | after |\n\n'
        '<!-- markbundle:sheet {"anchor":"sheet2","name":"Second"} -->\n\n'
        '|  | A |\n'
        '| --- | --- |\n'
        '| 1 | second |\n'
    )

    sections = xlsx._parse_combined_markdown(markdown)

    assert '## Heading typed in a cell' in sections["sheet1"]
    assert '| 2 | after |' in sections["sheet1"]
    assert sections["sheet2"].startswith('|  | A |')


def test_parse_combined_markdown_keeps_trailing_heading_matching_next_sheet_name():
    markdown = (
        '## First\n'
        '<!-- markbundle:sheet {"anchor":"sheet1","name":"First"} -->\n\n'
        '|  | A |\n'
        '| --- | --- |\n'
        '| 1 | before |\n'
        '## Second\n'
        '<!-- markbundle:sheet {"anchor":"sheet2","name":"Second"} -->\n\n'
        '|  | A |\n'
        '| --- | --- |\n'
        '| 1 | second |\n'
    )

    sections = xlsx._parse_combined_markdown(markdown)

    assert '## Second' in sections["sheet1"]
    assert sections["sheet2"].startswith('|  | A |')


def test_parse_combined_markdown_keeps_blank_line_trailing_heading_matching_next_sheet_name():
    markdown = (
        '## First\n'
        '<!-- markbundle:sheet {"anchor":"sheet1","name":"First"} -->\n\n'
        '|  | A |\n'
        '| --- | --- |\n'
        '| 1 | before |\n\n'
        '## Second\n'
        '<!-- markbundle:sheet {"anchor":"sheet2","name":"Second"} -->\n\n'
        '|  | A |\n'
        '| --- | --- |\n'
        '| 1 | second |\n'
    )

    sections = xlsx._parse_combined_markdown(markdown)

    assert '## Second' in sections["sheet1"]
    assert sections["sheet2"].startswith('|  | A |')


def test_import_restores_hyperlink_tooltips_from_metadata(tmp_path: Path):
    bundle = tmp_path / "manual_hyperlink_tooltip.markbundle"
    (bundle / "metadata").mkdir(parents=True)
    (bundle / "media").mkdir()
    (bundle / "manifest.json").write_text(
        json.dumps(
            {
                "source": "manual.xlsx",
                "type": "xlsx",
                "markdown_mode": "combined",
                "sheets": [
                    {
                        "name": "Sheet1",
                        "sheet_file": "index.md",
                        "sheet_anchor": "sheet1",
                        "metadata_file": "metadata/Sheet1.json",
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "metadata" / "Sheet1.json").write_text(
        json.dumps(
            {
                "comments": [],
                "images": [],
                "formulas": [],
                "hyperlinks": [
                    {
                        "cell": "A1",
                        "target": "https://example.com",
                        "location": None,
                        "display": "External",
                        "tooltip": "External tooltip",
                    },
                    {
                        "cell": "A2",
                        "target": None,
                        "location": "Sheet1!A1",
                        "display": "Internal",
                        "tooltip": "Internal tooltip",
                    },
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "index.md").write_text(
        '## Sheet1\n'
        '<!-- markbundle:sheet {"anchor":"sheet1","name":"Sheet1"} -->\n\n'
        '|  | A |\n'
        '| --- | --- |\n'
        '| 1 | [External](https://example.com) |\n'
        '| 2 | [Internal](#Sheet1!A1) |\n',
        encoding="utf-8",
    )

    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "manual_hyperlink_tooltip.xlsx")

    workbook = load_workbook(rebuilt)
    try:
        assert workbook["Sheet1"]["A1"].hyperlink.tooltip == "External tooltip"
        assert workbook["Sheet1"]["A2"].hyperlink.tooltip == "Internal tooltip"
    finally:
        workbook.close()


def test_import_restores_hyperlinks_from_markdown_without_metadata(tmp_path: Path):
    bundle = tmp_path / "manual_hyperlinks.markbundle"
    (bundle / "media").mkdir(parents=True)
    (bundle / "manifest.json").write_text(
        json.dumps(
            {
                "source": "manual.xlsx",
                "type": "xlsx",
                "markdown_mode": "combined",
                "sheets": [
                    {
                        "name": "Sheet1",
                        "sheet_file": "index.md",
                        "sheet_anchor": "sheet1",
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "index.md").write_text(
        '## Sheet1\n'
        '<!-- markbundle:sheet {"anchor":"sheet1","name":"Sheet1"} -->\n\n'
        '|  | A | B |\n'
        '| --- | --- | --- |\n'
        '| 1 | <a id="sheet1-cell-a1"></a>Target |  |\n'
        '| 2 | [Internal](#sheet1-cell-a1) | [External](https://example.com/search?a=1&amp;b=2) |\n',
        encoding="utf-8",
    )

    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "manual_hyperlinks.xlsx")

    workbook = load_workbook(rebuilt)
    try:
        sheet = workbook["Sheet1"]
        assert sheet["A2"].value == "Internal"
        assert sheet["A2"].hyperlink.location == "Sheet1!A1"
        assert sheet["B2"].value == "External"
        assert sheet["B2"].hyperlink.target == "https://example.com/search?a=1&b=2"
    finally:
        workbook.close()


def test_import_restores_hyperlinks_from_metadata(tmp_path: Path):
    rebuilt = xlsx.import_folder_to_xlsx(METADATA_BUNDLE, tmp_path / "metadata.xlsx")
    workbook = load_workbook(rebuilt)
    try:
        internal = workbook["Metadata"]["B3"].hyperlink
        external = workbook["Metadata"]["B4"].hyperlink
        assert internal.location == "Metadata!A1"
        assert internal.target is None
        assert internal.display == "Go to A1"
        assert external.target == "https://example.com"
        assert external.display == "Example"
    finally:
        workbook.close()


def test_import_writes_hyperlink_display_attributes(tmp_path: Path):
    rebuilt = xlsx.import_folder_to_xlsx(METADATA_BUNDLE, tmp_path / "metadata.xlsx")

    with ZipFile(rebuilt) as archive:
        worksheet = archive.read("xl/worksheets/sheet1.xml").decode("utf-8")

    assert 'ref="B3" location="Metadata!A1" display="Go to A1"' in worksheet
    assert 'ref="B4" display="Example" r:id="rId1"' in worksheet


def test_import_uses_hyperlink_display_when_generated_markdown_link_was_parsed(tmp_path: Path):
    bundle = tmp_path / "manual_hyperlink.markbundle"
    (bundle / "metadata").mkdir(parents=True)
    (bundle / "media").mkdir()
    (bundle / "manifest.json").write_text(
        json.dumps(
            {
                "source": "manual.xlsx",
                "type": "xlsx",
                "markdown_mode": "combined",
                "sheets": [
                    {
                        "name": "Sheet1",
                        "sheet_file": "index.md",
                        "sheet_anchor": "sheet1",
                        "metadata_file": "metadata/Sheet1.json",
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "metadata" / "Sheet1.json").write_text(
        json.dumps(
            {
                "comments": [],
                "images": [],
                "formulas": [],
                "hyperlinks": [
                    {
                        "cell": "A1",
                        "target": "https://example.com/search?a=1&b=2",
                        "location": None,
                        "display": "A|B & C",
                        "tooltip": None,
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (bundle / "index.md").write_text(
        '## Sheet1\n'
        '<!-- markbundle:sheet {"anchor":"sheet1","name":"Sheet1"} -->\n\n'
        '|  | A |\n'
        '| --- | --- |\n'
        '| 1 | [A\\|B &amp; C](https://example.com/search?a=1&amp;b=2) |\n',
        encoding="utf-8",
    )

    rebuilt = xlsx.import_folder_to_xlsx(bundle, tmp_path / "manual_hyperlink.xlsx")

    workbook = load_workbook(rebuilt)
    try:
        sheet = workbook["Sheet1"]
        assert sheet["A1"].value == "A|B & C"
        assert sheet["A1"].hyperlink.target == "https://example.com/search?a=1&b=2"
    finally:
        workbook.close()


def test_folder_import_output_option_xlsx_file_creates_missing_parent_directories(tmp_path: Path):
    output_file = tmp_path / "missing" / "out" / "custom.xlsx"

    result = runner.invoke(app, [str(BASIC_BUNDLE), "--output", str(output_file)])

    assert result.exit_code == 0, result.output
    assert output_file.is_file()


def test_folder_without_manifest_is_rejected(tmp_path: Path):
    bundle = tmp_path / "not_a_bundle"
    bundle.mkdir()

    result = runner.invoke(app, [str(bundle)])

    assert result.exit_code != 0
    assert "Expected an .xlsx file, or a markbundle folder with" in result.output
    assert "manifest.json" in result.output


def test_folder_with_unsupported_manifest_type_is_rejected(tmp_path: Path):
    bundle = tmp_path / "notes.markbundle"
    bundle.mkdir()
    (bundle / "manifest.json").write_text(json.dumps({"type": "docx"}), encoding="utf-8")

    result = runner.invoke(app, [str(bundle)])

    assert result.exit_code != 0
    assert "Unsupported bundle type: docx" in result.output


def test_non_xlsx_file_is_rejected(tmp_path: Path):
    source = tmp_path / "notes.txt"
    source.write_text("hello", encoding="utf-8")

    result = runner.invoke(app, [str(source)])

    assert result.exit_code != 0
    assert "Expected an .xlsx file, or a markbundle folder with" in result.output
    assert "manifest.json" in result.output


def test_export_to_existing_destination_removes_stale_managed_files_but_keeps_unrelated_files(tmp_path: Path):
    first_workbook = tmp_path / "first.xlsx"
    workbook = Workbook()
    workbook.active.title = "A"
    workbook.active["A1"] = "keep"
    workbook.create_sheet("B")["A1"] = "stale"
    workbook.save(first_workbook)
    workbook.close()

    second_workbook = tmp_path / "second.xlsx"
    workbook = Workbook()
    workbook.active.title = "A"
    workbook.active["A1"] = "keep"
    workbook.save(second_workbook)
    workbook.close()

    output_dir = tmp_path / "bundle"
    export_xlsx_to_folder(first_workbook, output_dir, split_sheets=True)
    unrelated_file = output_dir / "notes.txt"
    unrelated_file.write_text("do not delete", encoding="utf-8")

    export_xlsx_to_folder(second_workbook, output_dir)

    assert (output_dir / "index.md").is_file()
    assert not (output_dir / "sheets" / "A.md").exists()
    assert not (output_dir / "sheets" / "B.md").exists()
    assert not (output_dir / "metadata" / "B.json").exists()
    assert unrelated_file.read_text(encoding="utf-8") == "do not delete"


def test_xlsx_export_output_option_uses_exact_folder_path(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)

    result = runner.invoke(app, [str(BASIC_XLSX), "--output", "custom_bundle"])

    assert result.exit_code == 0, result.output
    assert (tmp_path / "custom_bundle").is_dir()
    assert not (tmp_path / "custom_bundle" / "basic.markbundle").exists()
    assert ((tmp_path / "custom_bundle") / "manifest.json").is_file()
    assert ((tmp_path / "custom_bundle") / "index.md").is_file()


def test_xlsx_export_existing_output_asks_before_overwrite(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    output_dir = tmp_path / "metadata.markbundle"
    output_dir.mkdir()
    sentinel = output_dir / "sentinel.txt"
    sentinel.write_text("keep", encoding="utf-8")

    result = runner.invoke(app, [str(METADATA_XLSX)], input="n\n")

    assert result.exit_code == 0, result.output
    assert "Overwrite?" in result.output
    assert sentinel.read_text(encoding="utf-8") == "keep"
    assert not (output_dir / "manifest.json").exists()


def test_xlsx_export_force_overwrites_without_prompt(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    output_dir = tmp_path / "metadata.markbundle"
    output_dir.mkdir()

    result = runner.invoke(app, [str(METADATA_XLSX), "--force"])

    assert result.exit_code == 0, result.output
    assert "Overwrite?" not in result.output
    assert (output_dir / "manifest.json").is_file()


def test_xlsx_export_minimal_flag_omits_metadata_files(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)

    result = runner.invoke(app, [str(METADATA_XLSX), "--minimal"])

    assert result.exit_code == 0, result.output
    output_dir = tmp_path / "metadata.markbundle"
    manifest = json.loads((output_dir / "manifest.json").read_text(encoding="utf-8"))
    assert all("metadata_file" not in sheet for sheet in manifest["sheets"])
    assert not (output_dir / "metadata").exists()
    assert "[Example](https://example.com)" in (output_dir / "index.md").read_text(encoding="utf-8")


def test_folder_import_existing_output_asks_before_overwrite(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    output_file = tmp_path / "metadata.xlsx"
    output_file.write_text("keep", encoding="utf-8")

    result = runner.invoke(app, [str(METADATA_BUNDLE)], input="n\n")

    assert result.exit_code == 0, result.output
    assert "Overwrite?" in result.output
    assert output_file.read_text(encoding="utf-8") == "keep"


def test_folder_import_force_overwrites_without_prompt(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    output_file = tmp_path / "metadata.xlsx"
    output_file.write_text("keep", encoding="utf-8")

    result = runner.invoke(app, [str(METADATA_BUNDLE), "--force"])

    assert result.exit_code == 0, result.output
    assert "Overwrite?" not in result.output
    assert output_file.read_bytes() != b"keep"


def test_xlsx_export_existing_output_file_is_rejected_before_prompt(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    output_file = tmp_path / "metadata.markbundle"
    output_file.write_text("keep", encoding="utf-8")

    result = runner.invoke(app, [str(METADATA_XLSX)])

    assert result.exit_code != 0
    assert "Output path exists and is not a directory" in result.output
    assert "Overwrite?" not in result.output
    assert output_file.read_text(encoding="utf-8") == "keep"


def test_folder_import_existing_output_directory_is_rejected_before_prompt(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    output_dir = tmp_path / "metadata.xlsx"
    output_dir.mkdir()

    result = runner.invoke(app, [str(METADATA_BUNDLE)])

    assert result.exit_code != 0
    assert "Output path exists and is not a file" in result.output
    assert "Overwrite?" not in result.output
    assert output_dir.is_dir()


def test_xlsx_export_existing_output_blank_enter_defaults_to_no(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    output_dir = tmp_path / "metadata.markbundle"
    output_dir.mkdir()
    sentinel = output_dir / "sentinel.txt"
    sentinel.write_text("keep", encoding="utf-8")

    result = runner.invoke(app, [str(METADATA_XLSX)], input="\n")

    assert result.exit_code == 0, result.output
    assert "Overwrite?" in result.output
    assert sentinel.read_text(encoding="utf-8") == "keep"
    assert not (output_dir / "manifest.json").exists()


def test_folder_import_existing_output_blank_enter_defaults_to_no(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    output_file = tmp_path / "metadata.xlsx"
    output_file.write_text("keep", encoding="utf-8")

    result = runner.invoke(app, [str(METADATA_BUNDLE)], input="\n")

    assert result.exit_code == 0, result.output
    assert "Overwrite?" in result.output
    assert output_file.read_text(encoding="utf-8") == "keep"
