from __future__ import annotations

import html
import json
import posixpath
import re
import shutil
from collections import Counter
from copy import copy
from pathlib import Path, PurePosixPath
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image
from openpyxl.worksheet.hyperlink import Hyperlink

WINDOWS_RESERVED_BASENAMES = {
    "CON",
    "PRN",
    "AUX",
    "NUL",
    *(f"COM{index}" for index in range(1, 10)),
    *(f"LPT{index}" for index in range(1, 10)),
}

PACKAGE_RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE_RELATIONSHIPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
SPREADSHEET = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
SPREADSHEET_DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
DRAWING_MAIN = "http://schemas.openxmlformats.org/drawingml/2006/main"
EMU_PER_PIXEL = 9525
COMBINED_MARKDOWN_FILE = "index.md"
EXCEL_DEFAULT_ROW_HEIGHT = 15.0
EXCEL_DEFAULT_COLUMN_WIDTH = 8.43

NS = {
    "main": SPREADSHEET,
    "rel": PACKAGE_RELATIONSHIPS,
    "xdr": SPREADSHEET_DRAWING,
    "a": DRAWING_MAIN,
}


def default_folder_for_xlsx(source: Path) -> Path:
    source = source.resolve()
    return Path.cwd() / f"{source.stem}.markbundle"


def bundle_base_name(source: Path) -> str:
    name = source.name
    if name.endswith(".markbundle"):
        name = name[: -len(".markbundle")]
    if name.endswith("_xlsx"):
        name = name[: -len("_xlsx")]
    return name


def default_xlsx_for_folder(source: Path) -> Path:
    source = source.resolve()
    return Path.cwd() / f"{bundle_base_name(source)}.xlsx"


def _clear_managed_output(output_dir: Path) -> None:
    for directory_name in ("sheets", "metadata", "media"):
        shutil.rmtree(output_dir / directory_name, ignore_errors=True)
    for file_name in ("manifest.json", "index.md", "workbook.md"):
        (output_dir / file_name).unlink(missing_ok=True)


def export_xlsx_to_folder(
    source: Path,
    destination: Path | None = None,
    *,
    split_sheets: bool = False,
    minimal: bool = False,
) -> Path:
    source = source.resolve()
    output_dir = destination if destination is not None else default_folder_for_xlsx(source)
    _clear_managed_output(output_dir)
    sheets_dir = output_dir / "sheets"
    metadata_dir = output_dir / "metadata"
    media_dir = output_dir / "media"
    if split_sheets:
        sheets_dir.mkdir(parents=True, exist_ok=True)
    media_dir.mkdir(parents=True, exist_ok=True)

    image_map = _extract_images(source, media_dir)
    threaded_comments = _extract_threaded_comments(source)
    display_workbook = load_workbook(source, data_only=True)
    formula_workbook = load_workbook(source, data_only=False)
    try:
        sheets: list[dict[str, str]] = []
        combined_sections: list[tuple[str, str, str]] = []
        used_sheet_stems: dict[str, int] = {}
        sheet_anchor_by_name = {
            sheet.title: _sheet_anchor(index) for index, sheet in enumerate(display_workbook.worksheets, start=1)
        }
        cell_anchors_by_sheet = _internal_hyperlink_cell_anchors(formula_workbook.worksheets, sheet_anchor_by_name)

        for sheet_index, display_sheet in enumerate(display_workbook.worksheets, start=1):
            formula_sheet = formula_workbook[display_sheet.title]
            file_stem = _unique_stem(_safe_sheet_stem(display_sheet.title), used_sheet_stems)
            metadata_file = f"metadata/{file_stem}.json"

            render_metadata = {
                "comments": _sheet_comments(display_sheet, threaded_comments.get(display_sheet.title, {})),
                "images": image_map.get(display_sheet.title, []),
                "formulas": [] if minimal else _sheet_formulas(display_sheet, formula_sheet),
                "hyperlinks": _sheet_hyperlinks(formula_sheet),
                "dimensions": {} if minimal else _sheet_dimensions(formula_sheet),
            }
            image_path_prefix = "../" if split_sheets else ""
            sheet_markdown = _sheet_to_markdown(
                display_sheet,
                render_metadata,
                image_path_prefix=image_path_prefix,
                sheet_anchor_by_name=sheet_anchor_by_name if not split_sheets else None,
                cell_anchors=cell_anchors_by_sheet.get(display_sheet.title, {}) if not split_sheets else None,
            )
            metadata = {} if minimal else _metadata_for_export(render_metadata, formula_sheet)
            if split_sheets:
                sheet_file = f"sheets/{file_stem}.md"
                (output_dir / sheet_file).write_text(sheet_markdown, encoding="utf-8")
                sheet_entry = {"name": display_sheet.title, "sheet_file": sheet_file}
            else:
                sheet_file = COMBINED_MARKDOWN_FILE
                anchor = _sheet_anchor(sheet_index)
                combined_sections.append((display_sheet.title, anchor, sheet_markdown))
                sheet_entry = {
                    "name": display_sheet.title,
                    "sheet_file": sheet_file,
                    "sheet_anchor": anchor,
                }

            if metadata:
                metadata_dir.mkdir(parents=True, exist_ok=True)
                sheet_entry["metadata_file"] = metadata_file
                (output_dir / metadata_file).write_text(
                    json.dumps(metadata, ensure_ascii=False, indent=2) + "\n",
                    encoding="utf-8",
                )
            sheets.append(sheet_entry)

        if not split_sheets:
            (output_dir / COMBINED_MARKDOWN_FILE).write_text(_combined_workbook_markdown(combined_sections), encoding="utf-8")

        manifest = {
            "source": source.name,
            "type": "xlsx",
            "markdown_mode": "split" if split_sheets else "combined",
            "sheets": sheets,
        }
        (output_dir / "manifest.json").write_text(
            json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
    finally:
        display_workbook.close()
        formula_workbook.close()

    return output_dir


def import_folder_to_xlsx(source_dir: Path, destination: Path | None = None) -> Path:
    source_dir = source_dir.resolve()
    output_file = destination if destination is not None else default_xlsx_for_folder(source_dir)
    output_file.parent.mkdir(parents=True, exist_ok=True)
    manifest = json.loads((source_dir / "manifest.json").read_text(encoding="utf-8"))
    sheet_anchor_by_name = {
        sheet_entry["name"]: sheet_entry["sheet_anchor"]
        for sheet_entry in manifest["sheets"]
        if "sheet_anchor" in sheet_entry
    }

    workbook = Workbook()
    workbook.remove(workbook.active)
    combined_markdown_cache: dict[str, dict[str, str]] = {}
    formula_values_by_sheet_path: dict[str, list[dict[str, str]]] = {}

    for sheet_index, sheet_entry in enumerate(manifest["sheets"], start=1):
        sheet = workbook.create_sheet(sheet_entry["name"])
        sheet_markdown_path = _sheet_markdown_path_for_entry(source_dir, sheet_entry)
        sheet_markdown = _sheet_markdown_for_entry(source_dir, sheet_entry, combined_markdown_cache)
        cell_rows = _markdown_to_cell_entries(sheet_markdown)
        for row_index, row in cell_rows:
            for column_index, entry in enumerate(row, start=1):
                sheet.cell(row=row_index, column=column_index, value=entry["value"] or None)

        metadata = _sheet_metadata_for_entry(source_dir, sheet_entry)
        _apply_sheet_dimensions(sheet, metadata.get("dimensions"))
        _apply_markdown_comments(sheet, cell_rows)
        for comment in metadata.get("comments", []):
            sheet[comment["cell"]].comment = Comment(comment.get("text", ""), comment.get("author", ""))
        _apply_markdown_images(sheet, cell_rows, source_dir=source_dir, sheet_markdown_path=sheet_markdown_path)
        for image in metadata.get("images", []):
            image_path = _resolve_bundle_path(source_dir, image["file"], field_name="image file")
            picture = Image(image_path)
            if "cx" in image and "cy" in image:
                picture.width = _emu_to_pixels(image["cx"])
                picture.height = _emu_to_pixels(image["cy"])
            sheet.add_image(picture, image["cell"])
        formulas = metadata.get("formulas", [])
        imported_formulas = []
        cell_entries_by_coordinate = _markdown_cell_entries_by_coordinate(cell_rows)
        for formula in formulas:
            imported_formula = _formula_metadata_for_import(
                formula,
                cell_entries_by_coordinate.get(str(formula["cell"])),
            )
            sheet[imported_formula["cell"]].value = imported_formula["formula"]
            imported_formulas.append(imported_formula)
        if imported_formulas:
            formula_values_by_sheet_path[f"xl/worksheets/sheet{sheet_index}.xml"] = imported_formulas

        _apply_markdown_hyperlinks(sheet, cell_rows, sheet_anchor_by_name)
        for hyperlink in metadata.get("hyperlinks", []):
            cell = sheet[hyperlink["cell"]]
            parsed_generated_link = _is_generated_hyperlink_markdown(cell.value, hyperlink, sheet_anchor_by_name)
            tooltip = hyperlink.get("tooltip")
            display = hyperlink.get("display")
            if hyperlink.get("target"):
                cell.hyperlink = Hyperlink(
                    ref=cell.coordinate,
                    target=str(hyperlink["target"]),
                    tooltip=tooltip,
                    display=display,
                )
            elif hyperlink.get("location"):
                cell._hyperlink = Hyperlink(
                    ref=cell.coordinate,
                    location=str(hyperlink["location"]),
                    tooltip=tooltip,
                    display=display,
                )
            if display and (cell.value is None or parsed_generated_link):
                cell.value = display
            if cell.hyperlink is not None:
                cell.style = "Hyperlink"
        _apply_markdown_text_styles(sheet, cell_rows)

    if getattr(workbook, "calculation", None) is not None and hasattr(workbook.calculation, "fullCalcOnLoad"):
        workbook.calculation.fullCalcOnLoad = True

    workbook.save(output_file)
    workbook.close()
    if formula_values_by_sheet_path:
        _patch_formula_cached_values(output_file, formula_values_by_sheet_path)
    return output_file


def _resolve_bundle_path(source_dir: Path, relative_path: str, *, field_name: str) -> Path:
    path = Path(relative_path)
    if path.is_absolute():
        raise ValueError(f"{field_name} path escapes bundle: {relative_path!r}")
    resolved_source = source_dir.resolve()
    resolved_path = (resolved_source / path).resolve()
    if not resolved_path.is_relative_to(resolved_source):
        raise ValueError(f"{field_name} path escapes bundle: {relative_path!r}")
    return resolved_path


def _sheet_metadata_for_entry(source_dir: Path, sheet_entry: dict[str, str]) -> dict[str, object]:
    metadata_file = sheet_entry.get("metadata_file")
    if not metadata_file:
        return {}
    metadata_path = _resolve_bundle_path(source_dir, metadata_file, field_name="metadata_file")
    return json.loads(metadata_path.read_text(encoding="utf-8"))


def _sheet_markdown_path_for_entry(source_dir: Path, sheet_entry: dict[str, str]) -> Path:
    return _resolve_bundle_path(source_dir, sheet_entry["sheet_file"], field_name="sheet_file")


def _sheet_markdown_for_entry(
    source_dir: Path, sheet_entry: dict[str, str], combined_markdown_cache: dict[str, dict[str, str]]
) -> str:
    sheet_file = sheet_entry["sheet_file"]
    sheet_path = _sheet_markdown_path_for_entry(source_dir, sheet_entry)
    sheet_anchor = sheet_entry.get("sheet_anchor")
    if sheet_anchor is None:
        return sheet_path.read_text(encoding="utf-8")

    if sheet_file not in combined_markdown_cache:
        combined_markdown_cache[sheet_file] = _parse_combined_markdown(sheet_path.read_text(encoding="utf-8"))
    sections = combined_markdown_cache[sheet_file]
    if sheet_anchor not in sections:
        raise ValueError(f"Missing sheet section: {sheet_anchor!r}")
    return sections[sheet_anchor]


def _parse_combined_markdown(markdown: str) -> dict[str, str]:
    marker_pattern = re.compile(r"<!-- markbundle:sheet (.*?) -->")
    markers = list(marker_pattern.finditer(markdown))
    sections: dict[str, str] = {}
    for index, marker in enumerate(markers):
        marker_data = json.loads(marker.group(1))
        anchor = marker_data.get("anchor")
        if not anchor:
            raise ValueError("Combined sheet marker is missing an anchor")
        if anchor in sections:
            raise ValueError(f"Duplicate sheet section: {anchor!r}")
        section_start = marker.end()
        section_end = len(markdown)
        if index + 1 < len(markers):
            section_end = markers[index + 1].start()
        section = markdown[section_start:section_end]
        sections[anchor] = section.strip()
    return sections


def _sheet_anchor(sheet_index: int) -> str:
    return f"sheet{sheet_index}"


def _combined_sheet_marker(name: str, anchor: str) -> str:
    marker = json.dumps({"anchor": anchor, "name": name}, ensure_ascii=False, separators=(",", ":"))
    return f"<!-- markbundle:sheet {marker} -->"


def _combined_workbook_markdown(sections: list[tuple[str, str, str]]) -> str:
    parts: list[str] = []
    for name, anchor, markdown in sections:
        parts.append(f"## {name}\n{_combined_sheet_marker(name, anchor)}\n\n{markdown.rstrip()}\n")
    return "\n".join(parts)


def _metadata_for_export(metadata: dict[str, object], sheet) -> dict[str, object]:
    exported: dict[str, object] = {}

    comments = [
        comment
        for comment in metadata.get("comments", [])
        if _requires_comment_metadata(comment)
    ]
    if comments:
        exported["comments"] = comments

    formulas = metadata.get("formulas", [])
    if formulas:
        exported["formulas"] = formulas

    hyperlinks = [
        hyperlink
        for hyperlink in metadata.get("hyperlinks", [])
        if _requires_hyperlink_metadata(hyperlink, sheet)
    ]
    if hyperlinks:
        exported["hyperlinks"] = hyperlinks

    dimensions = metadata.get("dimensions")
    if isinstance(dimensions, dict) and _requires_dimension_metadata(dimensions):
        exported["dimensions"] = dimensions

    return exported


def _requires_comment_metadata(comment: dict[str, object]) -> bool:
    return bool(set(comment) - {"cell", "text", "author"})


def _requires_hyperlink_metadata(hyperlink: dict[str, object], sheet) -> bool:
    if hyperlink.get("tooltip"):
        return True
    display = hyperlink.get("display")
    if display in {None, ""}:
        return True
    cell_value = sheet[hyperlink["cell"]].value
    if cell_value is None or str(cell_value) != str(display):
        return True
    return _hyperlink_url(hyperlink) is None


def _requires_dimension_metadata(dimensions: dict[str, object]) -> bool:
    if dimensions.get("columns") or dimensions.get("rows"):
        return True
    defaults = dimensions.get("defaults", {})
    if not isinstance(defaults, dict):
        return False
    default_row_height = defaults.get("default_row_height")
    if default_row_height is not None and float(default_row_height) != EXCEL_DEFAULT_ROW_HEIGHT:
        return True
    default_column_width = defaults.get("default_column_width")
    if default_column_width is not None and float(default_column_width) != EXCEL_DEFAULT_COLUMN_WIDTH:
        return True
    return False


def _internal_hyperlink_cell_anchors(sheets, sheet_anchor_by_name: dict[str, str]) -> dict[str, dict[str, str]]:
    anchors: dict[str, dict[str, str]] = {}
    for sheet in sheets:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.hyperlink is None:
                    continue
                location = cell.hyperlink.location
                if location is None and isinstance(cell.hyperlink.target, str) and cell.hyperlink.target.startswith("#"):
                    location = cell.hyperlink.target[1:]
                if not location:
                    continue
                parsed_location = _parse_internal_location(str(location), current_sheet=sheet.title)
                if parsed_location is None:
                    continue
                sheet_name, coordinate = parsed_location
                sheet_anchor = sheet_anchor_by_name.get(sheet_name)
                if sheet_anchor is None:
                    continue
                anchors.setdefault(sheet_name, {})[coordinate] = _cell_anchor(sheet_anchor, coordinate)
    return anchors


def _cell_anchor_for_location(location: str, sheet_anchor_by_name: dict[str, str]) -> str | None:
    parsed_location = _parse_internal_location(location)
    if parsed_location is None:
        return None
    sheet_name, coordinate = parsed_location
    sheet_anchor = sheet_anchor_by_name.get(sheet_name)
    if sheet_anchor is None:
        return None
    return _cell_anchor(sheet_anchor, coordinate)


def _parse_internal_location(location: str, *, current_sheet: str | None = None) -> tuple[str, str] | None:
    target = location.split("#", 1)[0]
    sheet_name: str | None = current_sheet
    coordinate = target
    if "!" in target:
        sheet_name, coordinate = target.rsplit("!", 1)
        sheet_name = sheet_name.strip("'").replace("''", "'")
    match = re.match(r"\$?([A-Z]+)\$?(\d+)$", coordinate, flags=re.IGNORECASE)
    if sheet_name is None or match is None:
        return None
    return sheet_name, f"{match.group(1).upper()}{match.group(2)}"


def _cell_anchor(sheet_anchor: str, coordinate: str) -> str:
    return f"{sheet_anchor}-cell-{coordinate.lower().replace('$', '')}"


def _safe_sheet_stem(title: str) -> str:
    stem = re.sub(r'[<>:"/\\|?*]+', "_", title).strip(" .") or "sheet"
    if stem.upper() in WINDOWS_RESERVED_BASENAMES:
        stem = f"{stem}_"
    return stem


def _unique_stem(stem: str, used_stems: dict[str, int]) -> str:
    canonical_stem = stem.casefold()
    next_suffix = used_stems.get(canonical_stem, 0) + 1
    used_stems[canonical_stem] = next_suffix
    if next_suffix == 1:
        return stem
    return f"{stem}-{next_suffix}"


def _markdown_cell(value: str) -> str:
    escaped = html.escape(value.replace("\r\n", "\n").replace("\r", "\n"), quote=True)
    return (
        escaped.replace("\\", r"\\")
        .replace("*", r"\*")
        .replace("~", r"\~")
        .replace("\n", "<br>")
        .replace("|", r"\|")
    )


def _unmarkdown_cell(value: str, *, strip_display_markers: bool = False) -> str:
    plain_value = value
    if strip_display_markers:
        plain_value = re.sub(r"(?:<br>)?<img\s+[^>]*>", "", plain_value)
        plain_value = re.sub(r"(?:<br>)?<sub>💬 .*?</sub>", "", plain_value)
    if strip_display_markers:
        plain_value = re.sub(r'<a\s+id="sheet\d+-cell-[a-z]+\d+"></a>', "", plain_value)
        plain_value = _replace_markdown_links_with_text(plain_value)
        plain_value = _remove_markdown_text_style_markers(plain_value)
    plain_value = plain_value.replace("<br>", "\n").replace(r"\|", "|")
    plain_value = plain_value.replace(r"\*", "*").replace(r"\~", "~").replace(r"\\", "\\")
    return html.unescape(plain_value)


def _replace_markdown_links_with_text(value: str) -> str:
    return re.sub(r"\[([^\]]*)\]\(([^)]*)\)", lambda match: match.group(1), value)


def _cell_text_style_markdown(text: str, cell) -> str:
    if cell.font.italic:
        text = f"*{text}*"
    if cell.font.bold:
        text = f"**{text}**"
    if cell.font.strike:
        text = f"~~{text}~~"
    return text


def _markdown_text_style_source(value: str) -> str:
    source = re.sub(r"(?:<br>)?<img\s+[^>]*>", "", value)
    source = re.sub(r"(?:<br>)?<sub>💬 .*?</sub>", "", source)
    source = re.sub(r'<a\s+id="sheet\d+-cell-[a-z]+\d+"></a>', "", source)
    return _replace_markdown_links_with_text(source)


def _markdown_text_styles(value: str) -> dict[str, bool]:
    source = _markdown_text_style_source(value)
    styles = {"bold": False, "italic": False, "strike": False}

    if _is_wrapped_with_unescaped_markers(source, "~~"):
        styles["strike"] = True
        source = source[2:-2]
    if _is_wrapped_with_unescaped_markers(source, "***"):
        styles["bold"] = True
        styles["italic"] = True
        source = source[3:-3]
    else:
        if _is_wrapped_with_unescaped_markers(source, "**"):
            styles["bold"] = True
            source = source[2:-2]
        if _is_wrapped_with_unescaped_markers(source, "*"):
            styles["italic"] = True
    return styles


def _remove_markdown_text_style_markers(value: str) -> str:
    source = value
    if _is_wrapped_with_unescaped_markers(source, "~~"):
        source = source[2:-2]
    if _is_wrapped_with_unescaped_markers(source, "***"):
        return source[3:-3]
    if _is_wrapped_with_unescaped_markers(source, "**"):
        source = source[2:-2]
    if _is_wrapped_with_unescaped_markers(source, "*"):
        source = source[1:-1]
    return source


def _is_wrapped_with_unescaped_markers(value: str, marker: str) -> bool:
    return (
        len(value) >= len(marker) * 2
        and value.startswith(marker)
        and value.endswith(marker)
        and not _is_escaped_marker(value, 0)
        and not _is_escaped_marker(value, len(value) - len(marker))
    )


def _is_escaped_marker(value: str, marker_index: int) -> bool:
    backslashes = 0
    index = marker_index - 1
    while index >= 0 and value[index] == "\\":
        backslashes += 1
        index -= 1
    return backslashes % 2 == 1


def _is_generated_hyperlink_markdown(
    value: object, hyperlink: dict[str, str | None], sheet_anchor_by_name: dict[str, str] | None = None
) -> bool:
    if not isinstance(value, str):
        return False
    expected_url = _hyperlink_url(hyperlink, sheet_anchor_by_name)
    if expected_url is None:
        return False
    match = re.fullmatch(r"\[[^\]]*\]\((.*)\)", value)
    return match is not None and html.unescape(match.group(1)) == expected_url


def _compact_rows(rows: list[tuple[int, list[str]]]) -> list[tuple[str, list[str]]]:
    compacted: list[tuple[str, list[str]]] = []
    for row_index, row in rows:
        if compacted and compacted[-1][1] == row:
            start_text, _ = compacted[-1]
            start = int(start_text.split("-")[0])
            compacted[-1] = (f"{start}-{row_index}", row)
        else:
            compacted.append((str(row_index), row))
    return compacted


def _compact_columns(rows: list[tuple[str, list[str]]]) -> tuple[list[str], list[tuple[str, list[str]]]]:
    width = max((len(row) for _, row in rows), default=0)
    normalized = [(label, row + [""] * (width - len(row))) for label, row in rows]
    labels: list[str] = []
    column_indexes: list[int] = []

    for column_index in range(width):
        column = [row[column_index] for _, row in normalized]
        if column_indexes:
            previous_index = column_indexes[-1]
            previous_column = [row[previous_index] for _, row in normalized]
            if column == previous_column:
                start = int(labels[-1].split("-", 1)[0])
                labels[-1] = f"{start}-{column_index}"
                continue
        column_indexes.append(column_index)
        labels.append(str(column_index))

    compacted_rows = [(label, [row[index] for index in column_indexes]) for label, row in normalized]
    return [_column_range_label(label) for label in labels], compacted_rows


def _column_range_label(label: str) -> str:
    if "-" not in label:
        return _column_letter(int(label))
    start, end = label.split("-", 1)
    return f"{_column_letter(int(start))}-{_column_letter(int(end))}"


def _markdown_table(rows: list[tuple[str, list[str]]]) -> str:
    width = max((len(row) for _, row in rows), default=0)
    if width == 0:
        return ""

    column_labels, compacted_rows = _compact_columns(rows)
    header = ["", *column_labels]
    separator = ["---"] * (len(column_labels) + 1)
    body = [[label, *row] for label, row in compacted_rows]

    lines = [
        "| " + " | ".join(header) + " |",
        "| " + " | ".join(separator) + " |",
    ]
    lines.extend("| " + " | ".join(row) + " |" for row in body)
    return "\n".join(lines) + "\n"


def _sheet_to_markdown(
    sheet,
    metadata: dict[str, list[dict[str, str]]] | None = None,
    *,
    image_path_prefix: str = "../",
    sheet_anchor_by_name: dict[str, str] | None = None,
    cell_anchors: dict[str, str] | None = None,
) -> str:
    metadata = metadata or {"comments": [], "images": [], "hyperlinks": []}
    sheet_anchor_by_name = sheet_anchor_by_name or {}
    cell_anchors = cell_anchors or {}
    comments_by_cell = {comment["cell"]: comment for comment in metadata.get("comments", [])}
    hyperlinks_by_cell = {hyperlink["cell"]: hyperlink for hyperlink in metadata.get("hyperlinks", [])}
    images_by_cell: dict[str, list[dict[str, str]]] = {}
    for image in metadata.get("images", []):
        images_by_cell.setdefault(image["cell"], []).append(image)

    max_row = sheet.max_row
    max_column = sheet.max_column
    metadata_cells = [
        *comments_by_cell.keys(),
        *images_by_cell.keys(),
        *hyperlinks_by_cell.keys(),
    ]
    for coordinate in metadata_cells:
        row = _row_number(coordinate)
        column = _column_number(coordinate)
        max_row = max(max_row, row)
        max_column = max(max_column, column)

    minimum_columns_by_row: dict[int, int] = {}
    for coordinate in metadata_cells:
        row = _row_number(coordinate)
        column = _column_number(coordinate)
        minimum_columns_by_row[row] = max(minimum_columns_by_row.get(row, 0), column)

    rows: list[list[str]] = []
    for row_index in range(1, max_row + 1):
        values: list[str] = []
        for column_index in range(1, max_column + 1):
            cell = sheet.cell(row=row_index, column=column_index)
            coordinate = cell.coordinate
            parts: list[str] = []
            if cell.value is not None:
                cell_markdown = _cell_text_style_markdown(_markdown_cell(str(cell.value)), cell)
                hyperlink = hyperlinks_by_cell.get(coordinate)
                if hyperlink is not None and str(cell.value) != "" and str(cell.value) == (hyperlink.get("display") or ""):
                    cell_markdown = _hyperlink_tag(cell_markdown, hyperlink, sheet_anchor_by_name)
                if coordinate in cell_anchors:
                    cell_markdown = f'<a id="{cell_anchors[coordinate]}"></a>{cell_markdown}'
                parts.append(cell_markdown)
            parts.extend(_image_tag(image, image_path_prefix=image_path_prefix) for image in images_by_cell.get(coordinate, []))
            if coordinate in comments_by_cell:
                parts.append(_comment_tag(comments_by_cell[coordinate]))
            values.append("<br>".join(parts))
        minimum_columns = minimum_columns_by_row.get(row_index, 0)
        while len(values) > minimum_columns and values[-1] == "":
            values.pop()
        rows.append(values)

    numbered_rows = list(enumerate(rows, start=1))
    compacted_rows = _compact_rows(numbered_rows)
    return _markdown_table(compacted_rows)


def _markdown_to_rows(markdown: str) -> list[tuple[int, list[str]]]:
    return [(row_index, [entry["value"] for entry in row]) for row_index, row in _markdown_to_cell_entries(markdown)]


def _markdown_to_cell_entries(markdown: str) -> list[tuple[int, list[dict[str, object]]]]:
    lines = [line.strip() for line in markdown.splitlines()]
    table_start_index = _find_markdown_table_start(lines)
    if table_start_index is None:
        return []

    table_lines = [line for line in lines[table_start_index:] if line.startswith("|")]
    if len(table_lines) < 2:
        return []

    header = _parse_markdown_row_raw(table_lines[0])
    column_spans = [_column_label_span(label) for label in header[1:]] if header else []

    rows: list[tuple[int, list[dict[str, object]]]] = []
    for line in table_lines[2:]:
        parsed = _parse_markdown_row_raw(line)
        if not parsed:
            continue
        row_label, *values = parsed
        expanded_values = _expand_compacted_columns(values, column_spans)
        for row_index in _expand_row_label(row_label):
            rows.append((row_index, [_markdown_cell_entry(value) for value in expanded_values]))
    return rows


def _markdown_cell_entry(value: str) -> dict[str, object]:
    return {
        "value": _strip_display_markers(value),
        "styles": _markdown_text_styles(value),
        "comments": _markdown_cell_comments(value),
        "images": _markdown_cell_images(value),
        "hyperlink": _markdown_cell_hyperlink(value),
    }


def _markdown_cell_hyperlink(value: str) -> dict[str, str] | None:
    match = re.search(r"\[([^\]]*)\]\(([^)]*)\)", value)
    if match is None:
        return None
    return {
        "display": _unmarkdown_cell(match.group(1), strip_display_markers=True),
        "url": html.unescape(match.group(2)),
    }


def _markdown_cell_comments(value: str) -> list[dict[str, str]]:
    comments: list[dict[str, str]] = []
    for match in re.finditer(r"<sub>💬 (.*?): (.*?)</sub>", value):
        author = _unmarkdown_cell(match.group(1))
        if author.endswith(" [resolved]"):
            author = author[: -len(" [resolved]")]
        person_match = re.fullmatch(r"(.+) \((\{.*\})\)", author)
        if person_match is not None:
            author = person_match.group(1)
        comments.append({"author": author, "text": _unmarkdown_cell(match.group(2))})
    return comments


def _markdown_cell_images(value: str) -> list[dict[str, str]]:
    images: list[dict[str, str]] = []
    for match in re.finditer(r"<img\s+[^>]*>", value):
        attributes = _html_tag_attributes(match.group(0))
        if attributes.get("src"):
            images.append(attributes)
    return images


def _html_tag_attributes(tag: str) -> dict[str, str]:
    attributes: dict[str, str] = {}
    for match in re.finditer(r'([A-Za-z_:][-A-Za-z0-9_:.]*)\s*=\s*("([^"]*)"|\'([^\']*)\')', tag):
        value = match.group(3) if match.group(3) is not None else match.group(4)
        attributes[match.group(1).casefold()] = html.unescape(value)
    return attributes


def _find_markdown_table_start(lines: list[str]) -> int | None:
    for index in range(len(lines) - 1):
        header_line = lines[index]
        separator_line = lines[index + 1]
        if not header_line.startswith("|") or not separator_line.startswith("|"):
            continue
        if re.fullmatch(r"\|[-| ]+\|", separator_line):
            return index
    return None


def _expand_compacted_columns(values: list[str], column_spans: list[int]) -> list[str]:
    if not column_spans:
        return values
    expanded: list[str] = []
    for value, span in zip(values, column_spans, strict=False):
        expanded.extend([value] * span)
    return expanded


def _column_label_span(label: str) -> int:
    normalized_label = label.strip()
    match = re.fullmatch(r"([A-Z]+)(?:-([A-Z]+))?", normalized_label)
    if match is None:
        return 1
    start = _column_number(match.group(1))
    end = _column_number(match.group(2)) if match.group(2) else start
    return max(1, end - start + 1)


def _parse_markdown_row(line: str) -> list[str]:
    cells = _parse_markdown_row_raw(line)
    return [cells[0], *(_strip_display_markers(value) for value in cells[1:])] if cells else cells


def _parse_markdown_row_raw(line: str) -> list[str]:
    trimmed = line
    if trimmed.startswith("|"):
        trimmed = trimmed[1:]
    if trimmed.endswith("|"):
        trimmed = trimmed[:-1]

    cells: list[str] = []
    current: list[str] = []
    escaped = False
    for character in trimmed:
        if escaped:
            current.append(character)
            escaped = False
        elif character == "\\":
            current.append(character)
            escaped = True
        elif character == "|":
            cells.append(_unpad_markdown_table_cell("".join(current)))
            current = []
        else:
            current.append(character)
    cells.append(_unpad_markdown_table_cell("".join(current)))
    return cells


def _unpad_markdown_table_cell(value: str) -> str:
    if value.startswith(" "):
        value = value[1:]
    if value.endswith(" "):
        value = value[:-1]
    return value


def _expand_row_label(label: str) -> list[int]:
    normalized_label = label.strip()
    match = re.fullmatch(r"(\d+)(?:-(\d+))?", normalized_label)
    if match is None:
        raise ValueError(f"Invalid row label: {label!r}")

    start = int(match.group(1))
    if start < 1:
        raise ValueError(f"Invalid row label: {label!r}")
    if match.group(2) is None:
        return [start]

    end = int(match.group(2))
    if end < start:
        raise ValueError(f"Invalid descending row range: {label!r}")
    return list(range(start, end + 1))


def _strip_display_markers(value: str) -> str:
    return _unmarkdown_cell(value, strip_display_markers=True)


def _formula_metadata_for_import(
    formula: dict[str, str],
    cell_entry: dict[str, object] | None,
) -> dict[str, str]:
    imported_formula = dict(formula)
    if cell_entry is None:
        return imported_formula
    formula_text = str(imported_formula.get("formula", ""))
    normalized_formula = _hyperlink_formula_without_markdown_display_markers(formula_text, cell_entry)
    if normalized_formula == formula_text:
        return imported_formula
    imported_formula["formula"] = normalized_formula
    imported_formula["value"] = str(cell_entry.get("value", ""))
    return imported_formula


def _hyperlink_formula_without_markdown_display_markers(
    formula: str,
    cell_entry: dict[str, object],
) -> str:
    match = re.match(r"=\s*HYPERLINK\s*\(", formula, flags=re.IGNORECASE)
    if match is None:
        return formula
    open_parenthesis_index = match.end() - 1
    close_parenthesis_index = _matching_formula_parenthesis(formula, open_parenthesis_index)
    if close_parenthesis_index is None:
        return formula
    inner = formula[open_parenthesis_index + 1:close_parenthesis_index]
    arguments = _split_formula_arguments(inner)
    if len(arguments) != 2:
        return formula

    friendly_name = _formula_string_literal_text(arguments[1])
    if friendly_name is None:
        return formula
    plain_friendly_name = _unmarkdown_cell(friendly_name, strip_display_markers=True)
    if plain_friendly_name == friendly_name:
        return formula

    display = str(cell_entry.get("value", "")) or plain_friendly_name
    friendly_argument = _formula_string_literal_argument(arguments[1], display)
    return f"{formula[:open_parenthesis_index + 1]}{arguments[0]},{friendly_argument}{formula[close_parenthesis_index:]}"


def _matching_formula_parenthesis(formula: str, open_parenthesis_index: int) -> int | None:
    depth = 0
    in_string = False
    index = open_parenthesis_index
    while index < len(formula):
        character = formula[index]
        if character == '"':
            if in_string and index + 1 < len(formula) and formula[index + 1] == '"':
                index += 2
                continue
            in_string = not in_string
        elif not in_string:
            if character == "(":
                depth += 1
            elif character == ")":
                depth -= 1
                if depth == 0:
                    return index
        index += 1
    return None


def _split_formula_arguments(arguments: str) -> list[str]:
    parts: list[str] = []
    current: list[str] = []
    depth = 0
    in_string = False
    index = 0
    while index < len(arguments):
        character = arguments[index]
        if character == '"':
            current.append(character)
            if in_string and index + 1 < len(arguments) and arguments[index + 1] == '"':
                current.append(arguments[index + 1])
                index += 2
                continue
            in_string = not in_string
        elif not in_string:
            if character == "(":
                depth += 1
                current.append(character)
            elif character == ")":
                depth -= 1
                current.append(character)
            elif character == "," and depth == 0:
                parts.append("".join(current))
                current = []
            else:
                current.append(character)
        else:
            current.append(character)
        index += 1
    parts.append("".join(current))
    return parts


def _formula_string_literal_text(argument: str) -> str | None:
    match = re.fullmatch(r'\s*"((?:[^"]|"")*)"\s*', argument)
    if match is None:
        return None
    return match.group(1).replace('""', '"')


def _formula_string_literal_argument(original_argument: str, value: str) -> str:
    match = re.fullmatch(r'(\s*)"((?:[^"]|"")*)"(\s*)', original_argument)
    escaped_value = value.replace('"', '""')
    if match is None:
        return f'"{escaped_value}"'
    return f'{match.group(1)}"{escaped_value}"{match.group(3)}'


def _patch_formula_cached_values(workbook_path: Path, values_by_sheet_path: dict[str, list[dict[str, str]]]) -> None:
    with ZipFile(workbook_path) as archive:
        replacements: dict[str, bytes] = {}
        for sheet_path, formulas in values_by_sheet_path.items():
            worksheet = ET.fromstring(archive.read(sheet_path))
            namespace = {"main": SPREADSHEET}
            for formula in formulas:
                cell_element = worksheet.find(f".//main:c[@r='{formula['cell']}']", namespace)
                if cell_element is None:
                    continue
                value_element = cell_element.find("main:v", namespace)
                if value_element is None:
                    value_element = ET.SubElement(cell_element, f"{{{SPREADSHEET}}}v")
                value = formula.get("value", "")
                value_element.text = value
                _set_formula_cached_value_type(cell_element, formula, value)
            replacements[sheet_path] = ET.tostring(worksheet, encoding="utf-8", xml_declaration=True)
        with TemporaryDirectory() as temp_dir:
            temp_path = Path(temp_dir) / workbook_path.name
            with ZipFile(temp_path, "w", ZIP_DEFLATED) as output:
                for item in archive.infolist():
                    if item.filename in replacements:
                        output.writestr(item.filename, replacements[item.filename])
                    else:
                        output.writestr(item, archive.read(item.filename))
            shutil.move(temp_path, workbook_path)


def _set_formula_cached_value_type(cell_element, formula: dict[str, str], value: str) -> None:
    value_type = formula.get("value_type") or _infer_formula_cached_value_type(value)
    if value_type in {"str", "s"}:
        cell_element.set("t", "str")
    elif value_type in {"b", "e"}:
        cell_element.set("t", value_type)
        if value_type == "b":
            value_element = cell_element.find(f"{{{SPREADSHEET}}}v")
            if value_element is not None:
                value_element.text = _cached_boolean_value_xml_text(value_element.text)
    else:
        cell_element.attrib.pop("t", None)


def _infer_formula_cached_value_type(value: str) -> str:
    if value == "":
        return "n"
    try:
        float(value)
    except ValueError:
        return "str"
    return "n"


def _cached_boolean_value_xml_text(value: str | None) -> str:
    normalized = (value or "").strip().casefold()
    if normalized in {"1", "true", "yes", "t", "y"}:
        return "1"
    return "0"


def _sheet_formulas(display_sheet, formula_sheet) -> list[dict[str, str]]:
    formulas: list[dict[str, str]] = []
    for row in formula_sheet.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                display_cell = display_sheet[cell.coordinate]
                display_value = display_cell.value
                formula_metadata = {
                    "cell": cell.coordinate,
                    "formula": cell.value,
                    "value": _cached_display_value_text(display_value),
                }
                if display_value is not None:
                    formula_metadata["value_type"] = display_cell.data_type
                formulas.append(formula_metadata)
    return formulas



def _sheet_dimensions(sheet) -> dict[str, object]:
    defaults: dict[str, float] = {}
    default_row_height = _effective_default_row_height(sheet)
    if default_row_height is not None:
        defaults["default_row_height"] = float(default_row_height)
    default_column_width = sheet.sheet_format.defaultColWidth
    if default_column_width is not None:
        defaults["default_column_width"] = float(default_column_width)

    columns: list[dict[str, object]] = []
    for column, dimension in sorted(sheet.column_dimensions.items()):
        entry: dict[str, object] = {"column": column}
        if dimension.width is not None:
            entry["width"] = float(dimension.width)
        if dimension.hidden:
            entry["hidden"] = True
        if len(entry) > 1:
            columns.append(entry)

    rows: list[dict[str, object]] = []
    for row_index, dimension in sorted(sheet.row_dimensions.items()):
        entry: dict[str, object] = {"row": int(row_index)}
        if dimension.height is not None and float(dimension.height) != default_row_height:
            entry["height"] = float(dimension.height)
        if dimension.hidden:
            entry["hidden"] = True
        if len(entry) > 1:
            rows.append(entry)

    return {"defaults": defaults, "columns": columns, "rows": _compact_dimension_rows(rows)}


def _effective_default_row_height(sheet) -> float | None:
    default_row_height = sheet.sheet_format.defaultRowHeight
    heights = [
        float(dimension.height)
        for dimension in sheet.row_dimensions.values()
        if dimension.height is not None and not dimension.hidden
    ]
    if not heights:
        return float(default_row_height) if default_row_height is not None else None

    height, count = Counter(heights).most_common(1)[0]
    if count > 1 and count > len(heights) / 2:
        return height
    return float(default_row_height) if default_row_height is not None else None


def _compact_dimension_rows(rows: list[dict[str, object]]) -> list[dict[str, object]]:
    if not rows:
        return []

    compacted: list[dict[str, object]] = []
    group_start = int(rows[0]["row"])
    group_end = group_start
    group_values = _dimension_row_values(rows[0])

    for row in rows[1:]:
        row_index = int(row["row"])
        row_values = _dimension_row_values(row)
        if row_index == group_end + 1 and row_values == group_values:
            group_end = row_index
            continue
        compacted.append(_dimension_row_entry(group_start, group_end, group_values))
        group_start = row_index
        group_end = row_index
        group_values = row_values

    compacted.append(_dimension_row_entry(group_start, group_end, group_values))
    return compacted


def _dimension_row_values(row: dict[str, object]) -> dict[str, object]:
    return {key: value for key, value in row.items() if key != "row"}


def _dimension_row_entry(start: int, end: int, values: dict[str, object]) -> dict[str, object]:
    row_label: int | str = start if start == end else f"{start}-{end}"
    return {"row": row_label, **values}


def _apply_sheet_dimensions(sheet, dimensions: dict[str, object] | None) -> None:
    if not dimensions:
        return

    defaults = dimensions.get("defaults", {})
    if isinstance(defaults, dict):
        if defaults.get("default_row_height") is not None:
            sheet.sheet_format.defaultRowHeight = float(defaults["default_row_height"])
        if defaults.get("default_column_width") is not None:
            sheet.sheet_format.defaultColWidth = float(defaults["default_column_width"])

    for column in dimensions.get("columns", []):
        column_name = str(column["column"])
        column_dimension = sheet.column_dimensions[column_name]
        if column.get("width") is not None:
            column_dimension.width = float(column["width"])
        if column.get("hidden") is True:
            column_dimension.hidden = True

    for row in dimensions.get("rows", []):
        for row_index in _expand_row_label(str(row["row"])):
            row_dimension = sheet.row_dimensions[row_index]
            if row.get("height") is not None:
                row_dimension.height = float(row["height"])
            if row.get("hidden") is True:
                row_dimension.hidden = True


def _apply_markdown_comments(sheet, cell_rows: list[tuple[int, list[dict[str, object]]]]) -> None:
    for coordinate, entry in _iter_markdown_cell_entries(cell_rows):
        comments = entry.get("comments", [])
        if comments:
            comment = comments[0]
            sheet[coordinate].comment = Comment(comment.get("text", ""), comment.get("author", ""))


def _apply_markdown_text_styles(sheet, cell_rows: list[tuple[int, list[dict[str, object]]]]) -> None:
    for coordinate, entry in _iter_markdown_cell_entries(cell_rows):
        styles = entry.get("styles", {})
        if not any(styles.values()):
            continue
        font = copy(sheet[coordinate].font)
        if styles.get("bold"):
            font.bold = True
        if styles.get("italic"):
            font.italic = True
        if styles.get("strike"):
            font.strike = True
        sheet[coordinate].font = font


def _apply_markdown_images(
    sheet,
    cell_rows: list[tuple[int, list[dict[str, object]]]],
    *,
    source_dir: Path,
    sheet_markdown_path: Path,
) -> None:
    for coordinate, entry in _iter_markdown_cell_entries(cell_rows):
        for image in entry.get("images", []):
            src = image.get("src")
            if not src:
                continue
            image_path = _resolve_markdown_asset_path(
                source_dir,
                sheet_markdown_path,
                src,
                field_name="image src",
            )
            picture = Image(image_path)
            if image.get("data-cx") is not None and image.get("data-cy") is not None:
                picture.width = _emu_to_pixels(int(image["data-cx"]))
                picture.height = _emu_to_pixels(int(image["data-cy"]))
            else:
                if image.get("width") is not None:
                    picture.width = round(float(image["width"]))
                if image.get("height") is not None:
                    picture.height = round(float(image["height"]))
            sheet.add_image(picture, coordinate)


def _apply_markdown_hyperlinks(
    sheet,
    cell_rows: list[tuple[int, list[dict[str, object]]]],
    sheet_anchor_by_name: dict[str, str],
) -> None:
    sheet_name_by_anchor = {anchor: sheet_name for sheet_name, anchor in sheet_anchor_by_name.items()}
    for coordinate, entry in _iter_markdown_cell_entries(cell_rows):
        hyperlink = entry.get("hyperlink")
        if not hyperlink:
            continue
        cell = sheet[coordinate]
        display = str(hyperlink.get("display", ""))
        url = str(hyperlink.get("url", ""))
        if url.startswith("#"):
            cell._hyperlink = Hyperlink(
                ref=cell.coordinate,
                location=_markdown_fragment_to_location(url[1:], sheet.title, sheet_name_by_anchor),
                display=display,
            )
        else:
            cell.hyperlink = Hyperlink(ref=cell.coordinate, target=url, display=display)
        if display and cell.value is None:
            cell.value = display
        if cell.hyperlink is not None:
            cell.style = "Hyperlink"


def _iter_markdown_cell_entries(cell_rows: list[tuple[int, list[dict[str, object]]]]):
    for row_index, row in cell_rows:
        for column_index, entry in enumerate(row, start=1):
            yield f"{_column_letter(column_index - 1)}{row_index}", entry


def _markdown_cell_entries_by_coordinate(
    cell_rows: list[tuple[int, list[dict[str, object]]]],
) -> dict[str, dict[str, object]]:
    return {
        coordinate: entry
        for coordinate, entry in _iter_markdown_cell_entries(cell_rows)
    }


def _resolve_markdown_asset_path(
    source_dir: Path,
    markdown_path: Path,
    relative_path: str,
    *,
    field_name: str,
) -> Path:
    path = Path(relative_path)
    if path.is_absolute():
        raise ValueError(f"{field_name} path escapes bundle: {relative_path!r}")
    resolved_source = source_dir.resolve()
    resolved_path = (markdown_path.parent / path).resolve()
    if not resolved_path.is_relative_to(resolved_source):
        raise ValueError(f"{field_name} path escapes bundle: {relative_path!r}")
    return resolved_path


def _markdown_fragment_to_location(fragment: str, current_sheet: str, sheet_name_by_anchor: dict[str, str]) -> str:
    fragment = html.unescape(fragment)
    generated_anchor = re.fullmatch(r"(sheet\d+)-cell-([a-z]+)(\d+)", fragment, flags=re.IGNORECASE)
    if generated_anchor is not None:
        sheet_name = sheet_name_by_anchor.get(generated_anchor.group(1), current_sheet)
        coordinate = f"{generated_anchor.group(2).upper()}{generated_anchor.group(3)}"
        return _format_internal_location(sheet_name, coordinate)

    parsed_location = _parse_internal_location(fragment, current_sheet=current_sheet)
    if parsed_location is not None:
        sheet_name, coordinate = parsed_location
        return _format_internal_location(sheet_name, coordinate)

    return fragment


def _format_internal_location(sheet_name: str, coordinate: str) -> str:
    if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", sheet_name):
        return f"{sheet_name}!{coordinate}"
    escaped_sheet_name = sheet_name.replace("'", "''")
    return f"'{escaped_sheet_name}'!{coordinate}"


def _cached_display_value_text(display_value: object) -> str:
    if display_value is None:
        return ""
    if isinstance(display_value, bool):
        return "TRUE" if display_value else "FALSE"
    return str(display_value)


def _sheet_hyperlinks(sheet) -> list[dict[str, str | None]]:
    hyperlinks: list[dict[str, str | None]] = []
    for row in sheet.iter_rows():
        for cell in row:
            if cell.hyperlink is None:
                continue
            target = cell.hyperlink.target
            location = cell.hyperlink.location
            if location is None and isinstance(target, str) and target.startswith("#"):
                location = target[1:]
                target = None
            hyperlinks.append({
                "cell": cell.coordinate,
                "target": target,
                "location": location,
                "display": cell.hyperlink.display or ("" if cell.value is None else str(cell.value)),
                "tooltip": cell.hyperlink.tooltip,
            })
    return hyperlinks


def _sheet_comments(sheet, threaded_comments: dict[str, dict[str, object]] | None = None) -> list[dict[str, object]]:
    threaded_comments = threaded_comments or {}
    comments: list[dict[str, object]] = []
    for row in sheet.iter_rows():
        for cell in row:
            if cell.comment is not None:
                threaded_comment = threaded_comments.get(cell.coordinate, {})
                comment: dict[str, object] = {
                    "cell": cell.coordinate,
                    "text": threaded_comment.get("text", _clean_legacy_threaded_comment_text(cell.comment.text)),
                    "author": threaded_comment.get("author", cell.comment.author),
                }
                for key in ("id", "person_id", "done", "status", "created_at"):
                    if key in threaded_comment:
                        comment[key] = threaded_comment[key]
                comments.append(_clean_google_style_comment(comment))
    return comments


def _clean_google_style_comment(comment: dict[str, object]) -> dict[str, object]:
    author = str(comment.get("author", ""))
    text = str(comment.get("text", ""))
    if author not in {"", "None"}:
        return comment
    match = re.fullmatch(
        r"=+\nID#([^\n]+)\n([^\n(]+?)\s*\(([^)]+)\)\n(.+)",
        text,
        flags=re.DOTALL,
    )
    if match is None:
        return comment
    cleaned = dict(comment)
    cleaned["id"] = match.group(1).strip()
    cleaned["author"] = match.group(2).strip()
    cleaned["created_at"] = match.group(3).strip()
    cleaned["text"] = match.group(4).strip()
    cleaned["source"] = "google_sheets_comment"
    return cleaned


def _clean_legacy_threaded_comment_text(text: str) -> str:
    warning = (
        "Your version of Excel allows you to read this threaded comment; however, any edits to it will get removed "
        "if the file is opened in a newer version of Excel."
    )
    if not text.startswith("[Threaded comment]") or warning not in text:
        return text
    marker = "Comment:"
    if marker not in text:
        return text
    return text.split(marker, 1)[1].strip()


def _hyperlink_url(hyperlink: dict[str, str | None], sheet_anchor_by_name: dict[str, str] | None = None) -> str | None:
    target = hyperlink.get("target")
    location = hyperlink.get("location")
    if target:
        return str(target)
    if location:
        anchor = _cell_anchor_for_location(str(location), sheet_anchor_by_name or {})
        return f"#{anchor}" if anchor is not None else f"#{location}"
    return None


def _hyperlink_tag(
    text: str, hyperlink: dict[str, str | None], sheet_anchor_by_name: dict[str, str] | None = None
) -> str:
    url = _hyperlink_url(hyperlink, sheet_anchor_by_name)
    if url is None:
        return text
    return f"[{text}]({html.escape(url, quote=True)})"


def _image_tag(image: dict[str, str], *, image_path_prefix: str = "../") -> str:
    src = html.escape(f"{image_path_prefix}{image['file']}", quote=True)
    cell = html.escape(image["cell"], quote=True)
    filename = html.escape(PurePosixPath(image["file"]).name, quote=True)
    attributes = [f'src="{src}"', f'alt="{filename} anchored at {cell}"', 'width="480"']
    if image.get("cx") is not None and image.get("cy") is not None:
        attributes.append(f'data-cx="{int(image["cx"])}"')
        attributes.append(f'data-cy="{int(image["cy"])}"')
    if image.get("anchor_type"):
        attributes.append(f'data-anchor-type="{html.escape(str(image["anchor_type"]), quote=True)}"')
    return f"<img {' '.join(attributes)}>"


def _comment_tag(comment: dict[str, object]) -> str:
    author = html.escape(str(comment.get("author", "")), quote=True).replace("|", r"\|")
    person_id = comment.get("person_id")
    if person_id:
        escaped_person_id = html.escape(str(person_id), quote=True).replace("|", r"\|")
        author = f"{author} ({escaped_person_id})"
    status = " [resolved]" if comment.get("status") == "resolved" else ""
    text = _markdown_cell(str(comment.get("text", "")))
    return f"<sub>💬 {author}{status}: {text}</sub>"


def _emu_to_pixels(emu: int) -> int:
    return round(emu / EMU_PER_PIXEL)


def _row_number(coordinate: str) -> int:
    match = re.search(r"(\d+)$", coordinate)
    return int(match.group(1)) if match else 1


def _column_number(coordinate: str) -> int:
    letters = "".join(character for character in coordinate if character.isalpha()).upper()
    value = 0
    for letter in letters:
        value = value * 26 + (ord(letter) - 64)
    return value or 1


def _extract_threaded_comments(source: Path) -> dict[str, dict[str, dict[str, object]]]:
    comments_by_sheet_cell: dict[str, dict[str, dict[str, object]]] = {}
    with ZipFile(source) as archive:
        package_names = set(archive.namelist())
        people = _threaded_comment_people(archive, package_names)

        for sheet_name, sheet_path in _sheet_paths(archive).items():
            sheet_rels_path = _rels_path(sheet_path)
            if sheet_rels_path not in package_names:
                continue
            sheet_rels = _relationships(archive, sheet_rels_path, include_types=True)
            sheet_comments: dict[str, dict[str, object]] = {}
            for relationship in sheet_rels.values():
                if not relationship["type"].endswith("/threadedComment"):
                    continue
                comments_path = _package_path(sheet_path, relationship["target"])
                if comments_path not in package_names:
                    continue
                comments = ET.fromstring(archive.read(comments_path))
                for comment in comments:
                    ref = comment.attrib.get("ref")
                    if not ref:
                        continue
                    text = "".join(comment.itertext())
                    person_id = comment.attrib.get("personId")
                    done = comment.attrib.get("done") == "1"
                    threaded_comment: dict[str, object] = {
                        "text": text,
                        "done": done,
                        "status": "resolved" if done else "open",
                    }
                    comment_id = comment.attrib.get("id")
                    if comment_id:
                        threaded_comment["id"] = comment_id
                    if person_id:
                        threaded_comment["person_id"] = person_id
                    created_at = comment.attrib.get("dT")
                    if created_at:
                        threaded_comment["created_at"] = created_at
                    if person_id and person_id in people:
                        threaded_comment["author"] = people[person_id]
                    sheet_comments[ref] = threaded_comment
            if sheet_comments:
                comments_by_sheet_cell[sheet_name] = sheet_comments
    return comments_by_sheet_cell


def _threaded_comment_people(archive: ZipFile, package_names: set[str]) -> dict[str, str]:
    path = "xl/persons/person.xml"
    if path not in package_names:
        return {}
    root = ET.fromstring(archive.read(path))
    return {
        person.attrib["id"]: person.attrib["displayName"]
        for person in root
        if person.attrib.get("id") and person.attrib.get("displayName")
    }


def _unique_media_name(media_path: str, media_names_by_path: dict[str, str]) -> str:
    if media_path in media_names_by_path:
        return media_names_by_path[media_path]

    media_name = PurePosixPath(media_path).name
    used_names = {name.casefold() for name in media_names_by_path.values()}
    if media_name.casefold() in used_names:
        path = PurePosixPath(media_name)
        suffix = 2
        while f"{path.stem}-{suffix}{path.suffix}".casefold() in used_names:
            suffix += 1
        media_name = f"{path.stem}-{suffix}{path.suffix}"
    media_names_by_path[media_path] = media_name
    return media_name


def _extract_images(source: Path, media_dir: Path) -> dict[str, list[dict[str, str]]]:
    images_by_sheet: dict[str, list[dict[str, str]]] = {}
    with ZipFile(source) as archive:
        package_names = set(archive.namelist())
        sheet_paths = _sheet_paths(archive)
        copied: set[str] = set()
        media_names_by_path: dict[str, str] = {}

        for sheet_name, sheet_path in sheet_paths.items():
            sheet_images: list[dict[str, str]] = []
            for drawing_path in _sheet_drawing_paths(archive, sheet_path, package_names):
                drawing_rels = _drawing_image_relationships(archive, drawing_path, package_names)
                if not drawing_rels or drawing_path not in package_names:
                    continue

                drawing = ET.fromstring(archive.read(drawing_path))
                for anchor in list(drawing):
                    blip = anchor.find(".//a:blip", NS)
                    if blip is None:
                        continue
                    rel_id = blip.attrib.get(f"{{{OFFICE_RELATIONSHIPS}}}embed")
                    media_path = drawing_rels.get(rel_id or "")
                    if media_path is None or media_path not in package_names:
                        continue

                    media_name = _unique_media_name(media_path, media_names_by_path)
                    media_output = media_dir / media_name
                    if media_path not in copied:
                        with archive.open(media_path) as source_file, media_output.open("wb") as target_file:
                            shutil.copyfileobj(source_file, target_file)
                        copied.add(media_path)

                    extent = _anchor_extent(anchor)
                    sheet_images.append(
                        {
                            "cell": _anchor_cell(anchor),
                            "file": f"media/{media_name}",
                            "anchor_type": _local_name(anchor.tag),
                            "cx": extent[0],
                            "cy": extent[1],
                        }
                    )
            images_by_sheet[sheet_name] = sheet_images
    return images_by_sheet


def _sheet_paths(archive: ZipFile) -> dict[str, str]:
    workbook = ET.fromstring(archive.read("xl/workbook.xml"))
    workbook_rels = _relationships(archive, "xl/_rels/workbook.xml.rels")
    sheets_element = workbook.find("main:sheets", NS)
    if sheets_element is None:
        return {}

    sheets: dict[str, str] = {}
    for sheet in sheets_element:
        rel_id = sheet.attrib[f"{{{OFFICE_RELATIONSHIPS}}}id"]
        target = workbook_rels[rel_id]
        sheets[sheet.attrib["name"]] = _package_path("xl/workbook.xml", target)
    return sheets


def _sheet_drawing_paths(archive: ZipFile, sheet_path: str, package_names: set[str]) -> list[str]:
    rels_path = _rels_path(sheet_path)
    if rels_path not in package_names:
        return []
    relationships = _relationships(archive, rels_path, include_types=True)
    return [
        _package_path(sheet_path, relationship["target"])
        for relationship in relationships.values()
        if relationship["type"].endswith("/drawing")
    ]


def _drawing_image_relationships(archive: ZipFile, drawing_path: str, package_names: set[str]) -> dict[str, str]:
    rels_path = _rels_path(drawing_path)
    if rels_path not in package_names:
        return {}
    relationships = _relationships(archive, rels_path, include_types=True)
    return {
        rel_id: _package_path(drawing_path, relationship["target"])
        for rel_id, relationship in relationships.items()
        if relationship["type"].endswith("/image")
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


def _rels_path(package_path: str) -> str:
    package = PurePosixPath(package_path)
    return str(package.parent / "_rels" / f"{package.name}.rels")


def _package_path(base_path: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(base_path), target))


def _anchor_cell(anchor) -> str:
    marker = anchor.find("xdr:from", NS)
    if marker is None:
        return "A1"
    col = int(marker.findtext("xdr:col", default="0", namespaces=NS))
    row = int(marker.findtext("xdr:row", default="0", namespaces=NS))
    return f"{_column_letter(col)}{row + 1}"


def _anchor_extent(anchor) -> tuple[int, int]:
    extent = anchor.find("xdr:ext", NS)
    if extent is None:
        return (0, 0)
    return (int(extent.attrib.get("cx", 0)), int(extent.attrib.get("cy", 0)))


def _column_letter(zero_based_index: int) -> str:
    index = zero_based_index + 1
    letters = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]
