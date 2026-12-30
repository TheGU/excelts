"""Check selective XLSX imports through package XML and openpyxl."""

import warnings
import xml.etree.ElementTree as ET
from pathlib import Path
from subprocess import run
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from openpyxl import load_workbook


NS = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
SECTIONS = (
    "mergeCells",
    "dataValidations",
    "hyperlinks",
    "sheetProtection",
    "tableParts",
    "rowBreaks",
    "headerFooter",
)


def sections(path):
    with ZipFile(path) as archive:
        root = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
    return {name for name in SECTIONS if root.find(f"x:{name}", NS) is not None}


with TemporaryDirectory() as directory:
    root = Path(directory)
    original = root / "original.xlsx"
    outputs = {name: root / f"ignore-{name}.xlsx" for name in SECTIONS}
    run(
        [
            "node",
            "--input-type=module",
            "-e",
            """
            import { join } from 'node:path';
            import { writeFile } from 'node:fs/promises';
            import { Workbook } from '@thegu/excelts';
            import { selectionBytes } from './test/selection-fixture.mjs';
            const bytes = await selectionBytes();
            await writeFile(join(process.argv[1], 'original.xlsx'), bytes);
            for (const ignored of process.argv.slice(2)) {
              const book = await new Workbook().xlsx.load(bytes, { ignoreNodes: [ignored] });
              await book.xlsx.writeFile(join(process.argv[1], 'ignore-' + ignored + '.xlsx'));
            }
            """,
            str(root),
            *SECTIONS,
            "sheetData",
        ],
        check=True,
    )

    assert sections(original) == set(SECTIONS)
    with ZipFile(root / "ignore-sheetData.xlsx") as archive:
        xml = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
    assert xml.find("x:dimension", NS).attrib["ref"] == "C1:D1"
    assert xml.find("x:mergeCells/x:mergeCell", NS).attrib["ref"] == "C1:D1"
    assert xml.find("x:sheetData/x:row/x:c/x:v", NS) is None
    for ignored, output in outputs.items():
        assert sections(output) == set(SECTIONS) - {ignored}, ignored
        with warnings.catch_warnings():
            # openpyxl reads the standard rule and drops the Office extension.
            warnings.filterwarnings("ignore", message="(Conditional Formatting|Unknown) extension is not supported.*")
            workbook = load_workbook(output)
        sheet = workbook.active
        assert sheet["A1"].value == "keep", ignored
        retained = {
            "hyperlinks": sheet["A2"].hyperlink is not None,
            "dataValidations": len(sheet.data_validations.dataValidation) == 1,
            "mergeCells": "C1:D1" in {str(item) for item in sheet.merged_cells.ranges},
            "tableParts": "Items" in sheet.tables,
            "sheetProtection": bool(sheet.protection.sheet),
            "rowBreaks": any(item.id == 3 for item in sheet.row_breaks.brk),
            "headerFooter": sheet.oddHeader.center.text == "Selection",
        }
        assert retained == {name: name != ignored for name in SECTIONS}, (ignored, retained)
        workbook.close()

print("Verified seven selective re-exports with XML and openpyxl")
