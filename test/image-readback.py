"""Optional image interoperability check with openpyxl and Pillow, after npm run build."""

from base64 import b64decode
from io import BytesIO
from pathlib import Path
from subprocess import run
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image

png = b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=")
with TemporaryDirectory() as directory:
    original = Path(directory, "source.xlsx")
    edited = Path(directory, "edited.xlsx")
    book = Workbook()
    book.active.add_image(Image(BytesIO(png)), "C2")
    book.save(original)
    book.close()
    run([
        "node", "--input-type=module", "-e", """
        import { Workbook } from 'excelts';
        import assert from 'node:assert/strict';
        const book=await new Workbook().xlsx.readFile(process.argv[1]);
        const sheet=book.getWorksheet();
        const [picture]=sheet.getImages();
        assert.equal(picture.range.tl.col,2);
        assert.equal(picture.range.tl.row,1);
        assert.equal(picture.range.ext.width,1);
        sheet.addImage(picture.imageId,'E3:G6');
        sheet.addImage(picture.imageId,{tl:{col:1.5,row:3},ext:{width:100,height:25}});
        await book.xlsx.writeFile(process.argv[2]);
        """, str(original), str(edited)
    ], check=True)
    book = load_workbook(edited)
    # openpyxl exposes drawings on the worksheet's internal image collection.
    images = book.active._images
    assert len(images) == 3
    assert all(image._data() == png for image in images)
    anchors = {image.anchor._from.col: image.anchor for image in images}
    assert anchors[2]._from.row == 1
    assert anchors[4].to.col == 7 and anchors[4].to.row == 6
    assert anchors[1].ext.cx == 100 * 9525 and anchors[1].ext.cy == 25 * 9525
    book.close()
print("openpyxl image input, bytes and placement readback passed")
