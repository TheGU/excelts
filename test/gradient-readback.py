"""Check path gradient edge preservation with openpyxl 3.1.5."""

from pathlib import Path
from subprocess import run
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Color, GradientFill

with TemporaryDirectory() as directory:
    source_path = Path(directory, "gradient.xlsx")
    result_path = Path(directory, "roundtrip.xlsx")
    source = Workbook()
    sheet = source.active
    stops = [Color(rgb="FF112233"), Color(rgb="FFABCDEF")]
    sheet["A1"].fill = GradientFill(
        type="path", left=0.1, right=0.8, top=0.2, bottom=0.9,
        stop=stops,
    )
    sheet["B1"].fill = GradientFill(
        type="path", left=0.1, right=0, top=0.2, bottom=0,
        stop=stops,
    )
    sheet["C1"] = "source"
    source.save(source_path)
    source.close()

    run(
        [
            "node", "--input-type=module", "-e",
            """
            import { Workbook } from 'excelts';
            const book = new Workbook();
            await book.xlsx.readFile(process.argv[1]);
            book.getWorksheet(1).getCell('C1').value = 'edited';
            await book.xlsx.writeFile(process.argv[2]);
            """,
            str(source_path), str(result_path),
        ],
        check=True,
    )

    result = load_workbook(result_path)
    sheet = result.active
    expected = [(0.1, 0.8, 0.2, 0.9), (0.1, 0, 0.2, 0)]
    actual = []
    for cell, edges in zip((sheet["A1"], sheet["B1"]), expected):
        fill = cell.fill
        assert fill.type == "path"
        actual.append((fill.left, fill.right, fill.top, fill.bottom))
        assert actual[-1] == edges, f"{cell.coordinate}: expected {edges}, got {actual[-1]}"
        assert [stop.position for stop in fill.stop] == [0, 1]
        assert [stop.color.rgb for stop in fill.stop] == ["FF112233", "FFABCDEF"]
    assert sheet["A1"].style_id != sheet["B1"].style_id
    assert sheet["C1"].value == "edited"
    result.close()

print("openpyxl asymmetric path gradient readback passed")
