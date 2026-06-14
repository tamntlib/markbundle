from __future__ import annotations

import json
from pathlib import Path
from typing import Annotated

import typer

from .xlsx import (
    bundle_base_name,
    default_folder_for_xlsx,
    default_xlsx_for_folder,
    export_xlsx_to_folder,
    import_folder_to_xlsx,
)

app = typer.Typer(add_completion=False)


def _confirm_overwrite(path: Path, force: bool) -> bool:
    if force or not path.exists():
        return True
    return typer.confirm(f"Output exists: {path}. Overwrite?", default=False)


@app.command()
def run(
    source: Annotated[Path | None, typer.Argument()] = None,
    output: Annotated[Path | None, typer.Option("-o", "--output")] = None,
    split_sheets: Annotated[bool, typer.Option("--split-sheets")] = False,
    minimal: Annotated[
        bool,
        typer.Option("--minimal", help="Only write Markdown-display data; omit XLSX roundtrip-only metadata."),
    ] = False,
    force: Annotated[bool, typer.Option("--force", help="Overwrite existing output without prompting.")] = False,
) -> None:
    if source is None:
        typer.echo("Hello from markbundle!")
        return

    if source.suffix.lower() == ".xlsx":
        output_dir = output if output is not None else default_folder_for_xlsx(source)
        if output_dir.exists() and not output_dir.is_dir():
            raise typer.BadParameter(f"Output path exists and is not a directory: {output_dir}")
        if not _confirm_overwrite(output_dir, force):
            typer.echo("Aborted.")
            return
        output_dir = export_xlsx_to_folder(source, output, split_sheets=split_sheets, minimal=minimal)
        typer.echo(str(output_dir))
        return

    if source.is_dir():
        manifest_path = source / "manifest.json"
        if not manifest_path.is_file():
            raise typer.BadParameter("Expected an .xlsx file, or a markbundle folder with manifest.json.")
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        bundle_type = manifest.get("type")
        if bundle_type == "xlsx":
            output_file = _resolve_xlsx_output(source, output) or default_xlsx_for_folder(source)
            if output_file.exists() and not output_file.is_file():
                raise typer.BadParameter(f"Output path exists and is not a file: {output_file}")
            if not _confirm_overwrite(output_file, force):
                typer.echo("Aborted.")
                return
            output_file = import_folder_to_xlsx(source, output_file)
            typer.echo(str(output_file))
            return
        raise typer.BadParameter(f"Unsupported bundle type: {bundle_type}")

    raise typer.BadParameter("Expected an .xlsx file, or a markbundle folder with manifest.json.")


def _resolve_xlsx_output(source: Path, output: Path | None) -> Path | None:
    if output is None:
        return None
    if output.suffix.lower() == ".xlsx":
        return output
    return output / f"{bundle_base_name(source)}.xlsx"


def main() -> None:
    app()
