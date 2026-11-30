"""Create an Excel inventory from local construction document folders."""

import argparse
import os
import re
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

DOCUMENT_EXTENSIONS = {".pdf", ".dwg", ".dxf", ".ifc", ".docx", ".xlsx", ".xlsm"}
REVISION = re.compile(r"^(?P<reference>.+?)[ _-]+(?:REV(?:ISION)?|IND(?:ICE)?)[ _-]*(?P<index>[A-Z]+|[0-9]+)$", re.I)
DISCIPLINE = re.compile(r"(?:^|[^A-Z0-9])(CFO|CFA|CVC|PLB)(?=$|[^A-Z0-9])", re.I)


def raise_scan_error(error):
    raise error


def inventory(root, output):
    for folder, directories, files in os.walk(root, onerror=raise_scan_error):
        directories[:] = sorted(
            name for name in directories
            if not name.startswith(".")
            and not (Path(folder) / name).is_symlink()
            and not getattr(Path(folder) / name, "is_junction", lambda: False)()
        )
        for name in sorted(files, key=str.casefold):
            path = Path(folder) / name
            if (name.startswith((".", "~$")) or path.suffix.lower() not in DOCUMENT_EXTENSIONS
                    or path.is_symlink() or path == output):
                continue
            relative = path.relative_to(root)
            project = relative.parts[0] if len(relative.parts) > 1 else root.name
            revision = REVISION.fullmatch(path.stem)
            discipline = DISCIPLINE.search(str(relative))
            yield (
                project,
                discipline[1].upper() if discipline else "",
                revision["reference"] if revision else path.stem,
                revision["index"].upper() if revision else "",
                path.suffix[1:].upper(),
                relative.as_posix(),
            )


def export(root, output):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "ÉTAT DE SUIVI GLOBAL"
    sheet.append(["Projet", "Discipline", "Référence", "Indice", "Format", "Chemin relatif",
                  "Date de soumission", "Date de retour", "Visa", "Remarques"])
    for row in inventory(root, output):
        sheet.append(row)
        for cell in sheet[sheet.max_row][:len(row)]:
            cell.data_type = "s"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.freeze_panes = "C2"
    for column, width in enumerate([24, 14, 32, 10, 12, 68, 23, 18, 18, 38], 1):
        sheet.column_dimensions[get_column_letter(column)].width = width
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="17365D")

    # Create the destination only after a complete workbook has been written.
    with NamedTemporaryFile(dir=output.parent, suffix=".xlsx", delete=False) as temp:
        temporary_path = Path(temp.name)
    try:
        workbook.save(temporary_path)
        with output.open("xb") as destination:
            try:
                with temporary_path.open("rb") as source:
                    while chunk := source.read(1024 * 1024):
                        destination.write(chunk)
            except BaseException:
                destination.close()
                output.unlink()
                raise
    finally:
        temporary_path.unlink()
    return sheet.max_row - 1


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="Dossier racine des documents")
    parser.add_argument("output", type=Path, help="Nouveau classeur .xlsx")
    args = parser.parse_args()
    root, output = args.source.resolve(), args.output.resolve()
    if not root.is_dir() or output.suffix.lower() != ".xlsx":
        parser.error("Indiquez un dossier source existant et un fichier de sortie .xlsx.")
    if output.exists():
        parser.error("Le classeur existe déjà. Choisissez un nouveau nom.")
    try:
        count = export(root, output)
    except OSError as error:
        parser.exit(1, f"Export impossible : {error}\n")
    print(f"{count} document(s) recensé(s) dans {output}")


if __name__ == "__main__":
    main()
