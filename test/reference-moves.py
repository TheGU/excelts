"""Repeats the edits of reference-moves.mjs in LibreOffice and compares both workbooks."""

import json
import re
import subprocess
import sys
import time
from pathlib import Path

import uno
from com.sun.star.beans import PropertyValue
from com.sun.star.connection import NoConnectException


def hidden():
    value = PropertyValue()
    value.Name, value.Value = "Hidden", True
    return value


# LibreOffice shows what is left of a lost reference, such as $Data.A$#REF!, and saves #REF!.
# It does not read a lost reference with a sheet name, and shows that in lower case.
LOST = re.compile(r"(?:(?:\$?(?:'(?:[^']|'')+'|\w+)[.!])?[$A-Z\d:]*#REF![$A-Z\d:]*)+", re.I)


def lost(formula):
    # It shows a name that is not defined in lower case as well.
    return LOST.sub("#REF!", formula).casefold()


def area(item):
    return (item.Sheet, item.StartColumn, item.StartRow, item.EndColumn, item.EndRow)


def source(sequence):
    # After an edit, LibreOffice writes one cell as a range.
    text = sequence and sequence.SourceRangeRepresentation
    return text and re.sub(r"(\$[A-Z]+\$\d+):\1$", r"\1", text)


def describe(document):
    """Everything the check compares. LibreOffice writes the formulas of both workbooks."""
    found = {}
    for sheet in document.Sheets:
        cells = sheet.queryContentCells(16)
        for cell in cells.Cells:
            at = cell.CellAddress
            found[sheet.Name, at.Column, at.Row] = lost(cell.Formula)
        found[sheet.Name, "print"] = [area(item) for item in sheet.getPrintAreas()]
        titles = sheet.getTitleRows() if sheet.getPrintTitleRows() else None
        found[sheet.Name, "titles"] = titles and (titles.StartRow, titles.EndRow)
        found[sheet.Name, "breaks"] = [
            item.Position for item in sheet.getRowPageBreaks() if item.ManualBreak
        ]
        found[sheet.Name, "formats"] = sorted(
            item.Range.RangeAddressesAsString
            for item in sheet.ConditionalFormats.getConditionalFormats()
        )
        for shape in sheet.DrawPage:
            at, size = shape.Position, shape.Size
            place = (at.X, at.Y, size.Width, size.Height)
            found[sheet.Name, "object", shape.Description] = place
        for index in range(sheet.Charts.Count):
            chart = sheet.Charts.getByIndex(index).EmbeddedObject
            found[sheet.Name, "chart", index] = [
                (source(item.Label), source(item.Values)) for item in chart.getDataSequences()
            ]
        for index in range(sheet.DataPilotTables.Count):
            pivot = sheet.DataPilotTables.getByIndex(index)
            # Blank rows in the source change the rows that the pivot table shows.
            start = pivot.OutputRange.StartColumn, pivot.OutputRange.StartRow
            found[sheet.Name, "pivot", pivot.Name] = (area(pivot.SourceRange), start)
    for name in document.NamedRanges:
        # ExcelTS removes a name whose cells are all deleted.
        if "#REF!" not in name.Content:
            found["name", name.Name] = name.Content
    return found


def same(key, before, after):
    if key[1] == "titles" and after is None:
        # LibreOffice keeps one row when all title rows are deleted.
        return before is None or before[0] == before[1]
    if key[1] == "object" and before and after:
        # LibreOffice measures columns with a font of its own. The narrowest one has 1482 units.
        limits = (300, 4, 300, 4)
        return all(abs(a - b) <= limit for a, b, limit in zip(before, after, limits))
    return before == after


def edit(document, sheet, axis, action, at, count, heights):
    target = document.Sheets.getByIndex(sheet)
    lines = target.Rows if axis == "row" else target.Columns
    if action == "delete":
        lines.removeByIndex(at - 1, count)
        return
    lines.insertByIndex(at - 1, count)
    # LibreOffice copies the size of the line above, and ExcelTS does not.
    size = "Height" if axis == "row" else "Width"
    usual = getattr(lines.getByIndex(500), size)
    for index in range(count):
        points = heights[index] if index < len(heights) else None
        value = round(points * 2540 / 72) if points else usual
        setattr(lines.getByIndex(at - 1 + index), size, value)


def connect(profile):
    context = uno.getComponentContext()
    resolver = context.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", context
    )
    for _ in range(120):
        try:
            return resolver.resolve(f"uno:pipe,name={profile};urp;StarOffice.ComponentContext")
        except NoConnectException:
            time.sleep(1)
    raise SystemExit("LibreOffice did not start")


def main():
    cases = json.loads(Path(sys.argv[1]).read_text())
    profile = Path(sys.argv[2])
    pipe = profile.parent.name
    office = subprocess.Popen(
        [
            "soffice",
            "--headless",
            "--norestore",
            f"-env:UserInstallation={profile.as_uri()}",
            f"--accept=pipe,name={pipe};urp;",
        ]
    )
    failures = 0
    desktop = None
    try:
        context = connect(pipe)
        desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )

        def load(path):
            url = Path(path).as_uri()
            return desktop.loadComponentFromURL(url, "_blank", 0, (hidden(),))

        compared = 0
        for case in cases:
            document = load(case["before"])
            for item in case["edits"]:
                edit(document, *item)
            expected = describe(document)
            # LibreOffice gives a chart its former size again whenever the data of the chart
            # moves. The shape with the same corners says where the chart belongs.
            for sheet, kind, name in [key for key in expected if key[1:] == ("object", "Chart")]:
                expected[sheet, kind, name] = expected[sheet, kind, "Chart frame"]
            document.close(True)
            document = load(case["after"])
            actual = describe(document)
            document.close(True)
            compared += len(expected)
            for key in sorted(expected.keys() | actual.keys(), key=str):
                if not same(key, expected.get(key), actual.get(key)):
                    failures += 1
                    print(case["edits"], key, expected.get(key), actual.get(key), sep="\n  ")
    finally:
        if desktop:
            desktop.terminate()
        try:
            office.wait(30)
        except subprocess.TimeoutExpired:
            office.kill()
    if failures:
        raise SystemExit(f"{failures} differences")
    print(f"{len(cases)} workbooks agree in {compared} places")


main()
