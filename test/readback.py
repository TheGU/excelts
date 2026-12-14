"""Run from the repository root after npm run build, using openpyxl 3.1.5."""

from pathlib import Path
from subprocess import run
from tempfile import TemporaryDirectory

from openpyxl import load_workbook

with TemporaryDirectory() as directory:
    target = Path(directory, "report.xlsx")
    edited = Path(directory, "edited.xlsx")
    run(
        [
            "node",
            "--input-type=module",
            "-e",
            """
            import { Workbook } from 'excelts';
            import { report, editedReport } from './test/fixture.mjs';
            await report(Workbook).xlsx.writeFile(process.argv[1]);
            await editedReport(Workbook).xlsx.writeFile(process.argv[2]);
            """,
            str(target),
            str(edited),
        ],
        check=True,
    )
    book = load_workbook(target)
    assert book.sheetnames == ['R&D "Q4"', "รายงาน"]
    sheet, second = book.worksheets
    assert [sheet.column_dimensions[key].width for key in "AB"] == [12, 30]
    assert [sheet[key].value for key in ("A1", "B1", "A2", "B2")] == [
        "ID", "Name", 1, " Ada & 李 <3 "
    ]
    assert [(cell.value, cell.data_type) for cell in sheet[3][:6]] == [
        (0, "n"), (False, "b"), ("", "s"), (None, "n"), (True, "b"), ("=1+1", "s")
    ]
    assert sheet["B6"].value == -12.5
    assert sheet["AA8"].value == "line 1\r\nline 2"
    assert list(second.values) == [("Name", "😄")]
    book.close()

    book = load_workbook(edited)
    assert book.sheetnames == ["Edited", "sheet1"]
    sheet = book.active
    assert [sheet.column_dimensions[key].width for key in "AB"] == [23, 14]
    assert sheet["A1"].value == "Edited name"
    assert [sheet[key].value for key in ("A2", "B2", "C2")] == ["Ada", 0, None]
    assert sheet["A5"].value is False and sheet["C5"].value == 5
    assert book["sheet1"]["A1"].value == "Last"
    book.close()

print("openpyxl XLSX readback passed")
