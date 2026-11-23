"""Копирует подтверждающие PDF и добавляет относительные гиперссылки Excel."""
import json
import re
import sys
import xml.etree.ElementTree as ET
from datetime import datetime
from pathlib import Path
from zipfile import ZipFile

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
PACKAGE = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
SHEET = "xl/worksheets/sheet1.xml"
RELATIONSHIPS = "xl/worksheets/_rels/sheet1.xml.rels"


def collect_sources(payload, workspace):
    copies, links = {}, []
    for row_number, problem in enumerate(payload["problems"], start=5):
        for column, source in enumerate(problem.get("sources", []), start=8):
            filename = source["filename"]
            archive = source["archive"]
            if (Path(filename).suffix.lower() != ".pdf" or filename.startswith(".")
                    or re.search(r'[<>:"/\\|?*\x00-\x1f]', filename) or Path(archive).name != archive):
                raise ValueError(f"Недопустимый путь источника: {archive} / {filename}")
            date = datetime.strptime(source.get("date", payload["orderDate"]), "%d.%m.%Y")
            with ZipFile(workspace / "СЕДО" / date.strftime("%Y.%m.%d") / archive) as bundle:
                data = bundle.read(source["member"])
            if not data.startswith(b"%PDF-") or (filename in copies and copies[filename] != data):
                raise ValueError(f"Неверное содержимое или конфликт имени PDF: {filename}")
            copies[filename] = data
            links.append((f"{chr(64 + column)}{row_number}", filename))
    return copies, links


def insert_links(path, links):
    with ZipFile(path) as archive:
        files = {entry: archive.read(entry) for entry in archive.namelist()}
    sheet = ET.fromstring(files[SHEET])
    relationships = ET.fromstring(files[RELATIONSHIPS])
    used_ids = {relationship.get("Id") for relationship in relationships}
    hyperlinks = ET.Element(f"{{{MAIN}}}hyperlinks")
    trailing_elements = {"printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks",
                         "colBreaks", "drawing", "legacyDrawing", "tableParts", "extLst"}
    anchor = next((index for index, child in enumerate(sheet)
                   if child.tag.rsplit("}", 1)[-1] in trailing_elements), len(sheet))
    sheet.insert(anchor, hyperlinks)
    for index, (cell, filename) in enumerate(links, start=1):
        relationship_id = f"rIdSedo{index}"
        if relationship_id in used_ids:
            raise ValueError(f"Гиперссылка уже существует: {relationship_id}")
        ET.SubElement(hyperlinks, f"{{{MAIN}}}hyperlink", {"ref": cell, f"{{{OFFICE}}}id": relationship_id})
        # Excel сохраняет относительные пути Windows с обратной косой чертой и кодирует пробелы.
        target = f"СЕДО\\{filename}".replace("%", "%25").replace("#", "%23").replace(" ", "%20")
        ET.SubElement(relationships, f"{{{PACKAGE}}}Relationship", {
            "Id": relationship_id, "Type": f"{OFFICE}/hyperlink",
            "Target": target, "TargetMode": "External",
        })
    ET.register_namespace("r", OFFICE)
    ET.register_namespace("", MAIN)
    files[SHEET] = ET.tostring(sheet, encoding="utf-8", xml_declaration=True)
    ET.register_namespace("", PACKAGE)
    files[RELATIONSHIPS] = ET.tostring(relationships, encoding="utf-8", xml_declaration=True)
    temporary = path.with_suffix(".links.tmp")
    with ZipFile(temporary, "w", compression=8) as archive:
        for name, data in files.items():
            archive.writestr(name, data)
    temporary.replace(path)


def main():
    input_path, output_path = map(Path, sys.argv[1:])
    payload = json.loads(input_path.read_text(encoding="utf-8"))
    workspace = Path(__file__).resolve().parents[3]
    copies, links = collect_sources(payload, workspace)
    if not links:
        return
    destination = output_path.parent / "СЕДО"
    destination.mkdir(exist_ok=True)
    for filename, data in copies.items():
        path = destination / filename
        if path.exists():
            if path.read_bytes() != data:
                raise ValueError(f"Существующий PDF отличается от источника: {path}")
        else:
            with path.open("xb") as stream:
                stream.write(data)
    insert_links(output_path, links)


if __name__ == "__main__":
    main()