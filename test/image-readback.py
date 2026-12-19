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
    streamed = Path(directory, "streamed.xlsx")
    book = Workbook()
    book.active.add_image(Image(BytesIO(png)), "C2")
    book.save(original)
    book.close()
    run([
        "node", "--input-type=module", "-e", """
        import { Workbook, stream } from 'excelts';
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
        const writer=new stream.xlsx.WorkbookWriter({filename:process.argv[3]});
        const id=writer.addImage(book.getImage(picture.imageId));
        await writer.addMedia();
        const output=writer.addWorksheet('Images');
        output.addRow(['Image']).commit();
        output.addImage(id,'C2:D3');
        await writer.commit();
        """, str(original), str(edited), str(streamed)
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
    book = load_workbook(streamed)
    image, = book.active._images
    assert image._data() == png
    assert image.anchor._from.col == 2 and image.anchor._from.row == 1
    assert image.anchor.to.col == 4 and image.anchor.to.row == 3
    book.close()
print("openpyxl image input, document and streaming placement readback passed")
