"""Optional image interoperability check with openpyxl and Pillow, after npm run build."""

from base64 import b64decode
from io import BytesIO
from pathlib import Path
from subprocess import run
from tempfile import TemporaryDirectory
from xml.etree import ElementTree
from zipfile import ZipFile

from PIL import Image as PillowImage
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image

png = b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=")
gif_source = 'R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw=='
gif = b64decode(gif_source)


def check_background(path, number):
    # openpyxl exposes placed drawings but has no background getter.
    main = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    office = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    with ZipFile(path) as archive:
        sheet = ElementTree.fromstring(archive.read("xl/worksheets/sheet1.xml"))
        picture, = sheet.findall(main + "picture")
        rels = ElementTree.fromstring(archive.read("xl/worksheets/_rels/sheet1.xml.rels"))
        target, = [rel.get("Target") for rel in rels if rel.get("Id") == picture.get(office + "id")]
        assert target == f"../media/image{number}.gif"
        assert archive.read(f"xl/media/image{number}.gif") == gif


def check_examples(path, background, number):
    book = load_workbook(path)
    pictures = book["Pictures"]._images
    assert len(pictures) == 5 and all(image._data() == png for image in pictures)
    ranges = sorted((p.anchor for p in pictures if hasattr(p.anchor, "to")),
                    key=lambda a: (a._from.col, a._from.colOff))
    exact, whole, half = ranges
    assert exact._from.colOff == 68580 and exact._from.rowOff == 76200
    assert exact.to.colOff == 61598 and exact.to.rowOff == 76200
    assert (whole._from.col, whole._from.row, whole.to.col, whole.to.row) == (1, 1, 4, 6)
    assert half._from.colOff == half.to.colOff == 304800
    assert half._from.rowOff == half.to.rowOff == 95250
    assert all(anchor.editAs == "oneCell" for anchor in ranges)
    fixed = [p.anchor for p in pictures if hasattr(p.anchor, "ext")]
    assert len(fixed) == 2
    assert all((a.ext.cx, a.ext.cy) == (500 * 9525, 200 * 9525) for a in fixed)
    book.close()
    with ZipFile(path) as archive:
        data = archive.read(f"xl/media/image{number}.jpeg")
        assert data == background.read_bytes()
        with PillowImage.open(BytesIO(data)) as photo:
            assert photo.format == "JPEG" and photo.size == (1, 1)
            photo.load()
        drawing = ElementTree.fromstring(archive.read("xl/drawings/drawing1.xml"))
        link, = drawing.findall(".//{*}hlinkClick")
        target = "http://www.somewhere.com"
        assert link.get("tooltip") == target
        rels = ElementTree.fromstring(archive.read("xl/drawings/_rels/drawing1.xml.rels"))
        rel_id = link.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        rel, = [r for r in rels if r.get("Id") == rel_id]
        assert rel.get("TargetMode") == "External" and rel.get("Target") == target


with TemporaryDirectory() as directory:
    background = Path(directory, "background.jpg")
    examples = Path(directory, "images.xlsx")
    streaming_examples = Path(directory, "stream-images.xlsx")
    original = Path(directory, "source.xlsx")
    edited = Path(directory, "edited.xlsx")
    streamed = Path(directory, "streamed.xlsx")
    assembled = Path(directory, "parts.xlsx")
    linked = Path(directory, "linked.xlsx")
    shared_media = Path(directory, "shared-media.xlsx")
    book = Workbook()
    book.active.add_image(Image(BytesIO(png)), "C2")
    book.save(original)
    book.close()
    run([
        "node", "--input-type=module", "-e", """
        import { Anchor, Workbook, stream } from '@thegu/excelts';
        import assert from 'node:assert/strict';
        const book=await new Workbook().xlsx.readFile(process.argv[1]);
        const sheet=book.getWorksheet();
        const [picture]=sheet.getImages();
        assert.equal(book.media[picture.imageId].name, 'image1');
        assert.equal(book.getImage(picture.imageId).index, picture.imageId);
        assert.equal(picture.range.tl.col,2);
        assert.equal(picture.range.tl.row,1);
        assert.equal(picture.range.ext.width,1);
        const {default: browser}=await import('@thegu/excelts/dist/excelts.js');
        const scaleSheet = new browser.Workbook().addWorksheet('Other');
        scaleSheet.getColumn(3).width=15;
        scaleSheet.getRow(2).height=32;
        picture.range.tl.worksheet=scaleSheet;
        picture.range.tl.row=1.5;
        assert.equal(picture.range.tl.nativeRowOff,203200);
        picture.range.tl.col=2.5;
        assert.equal(picture.range.tl.nativeColOff,500062);
        assert.equal(picture.worksheet,sheet);
        sheet.addImage(picture.imageId,'$G$6:$E$3');
        const [original, added]=sheet.getImages();
        assert.equal(original.worksheet,sheet);
        const changed=added.model;
        changed.range.br.nativeRowOff=80000;
        added.model=changed;
        assert.equal(added.range.br.rowHeight,190500);
        const ext={width:50,height:10};
        const hyperlinks={hyperlink:'https://example.org',tooltip:'Before'};
        sheet.addImage(picture.imageId,{tl:new Anchor({col:1.5,row:3.25}),ext,hyperlinks});
        ext.width=100;
        sheet.getImages()[2].range.ext.height=25;
        hyperlinks.hyperlink='https://example.org/next?a=1&b=2';
        sheet.getImages()[2].range.hyperlinks.tooltip='Updated & ready';
        const background = {extension:'gif',base64:process.argv[5]};
        sheet.addBackgroundImage(picture.imageId);
        const gifId=book.addImage({extension:'png',buffer:book.getImage(picture.imageId).buffer});
        const live=book.getImage(gifId);
        assert.equal(live,book.media[gifId]);
        live.extension='gif';
        delete live.buffer;
        live.base64=background.base64;
        sheet.addBackgroundImage(gifId);
        await book.xlsx.writeFile(process.argv[2]);
        const writer=new stream.xlsx.WorkbookWriter({filename:process.argv[3]});
        const id=writer.addImage(book.getImage(picture.imageId));
        const latest=writer.addImage({extension:'gif',base64:'AQID'});
        writer.media[latest].base64=background.base64;
        await writer.addMedia();
        writer.getImage(latest).base64='AQID';
        const output=writer.addWorksheet('Images');
        output.addRow(['Image']).commit();
        output.stream.setEncoding('hex');
        output.stream.cork();
        await output.stream.write('<row r="2"><c r="A2"><v>12</v></c></row>');
        output.addImage(id,'C3:D2');
        output.getImages()[0].range.br.col=4.25;
        output.addBackgroundImage(id);
        output.addBackgroundImage(latest);
        await writer.commit();
        import { writeFile } from 'node:fs/promises';
        import { zipSync, strToU8 } from 'fflate';
        sheet.getCell('A1').note='Packed note';
        sheet.addTable({ name:'Orders',ref:'A3',columns:[{name:'Item'}],rows:[['Pen']] });
        const model=book.model;
        const entries={};
        const sink={append(data,{name}){entries[name]=typeof data==='string'?strToU8(data):data;}};
        book.xlsx.prepareModel(model,{});
        for (const method of ['addContentTypes','addOfficeRels','addWorkbookRels','addWorksheets',
          'addSharedStrings','addDrawings','addTables','addThemes','addStyles',
          'addMedia','addApp','addCore','addWorkbook']) await book.xlsx[method](sink,model);
        await writeFile(process.argv[4],zipSync(entries));
        import { jpeg, addImageExamples } from './test/image-examples.mjs';
        await writeFile(process.argv[6], jpeg);
        const pictures = new Workbook();
        addImageExamples(pictures, process.argv[6]);
        await pictures.xlsx.writeFile(process.argv[7]);
        const imageWriter = new stream.xlsx.WorkbookWriter({filename:process.argv[8]});
        addImageExamples(imageWriter, process.argv[6]);
        await imageWriter.commit();
        const source = new Workbook();
        const sharedId = source.addImage({extension:'png',buffer:book.getImage(picture.imageId).buffer});
        const size={width:20,height:30}, link={hyperlink:'https://example.test/',tooltip:'Start'};
        for (const name of ['One','Two'])
          source.addWorksheet(name).addImage(sharedId,{tl:{col:0,row:1},ext:size,hyperlinks:link});
        const copy = new Workbook();
        copy.model=structuredClone(source.model);
        const left=copy.getWorksheet('One').getImages()[0].range;
        left.ext.width=77;
        left.hyperlinks.tooltip='Edited';
        left.hyperlinks.hyperlink='https://example.test/edited';
        left.tl.col=2;
        await copy.xlsx.writeFile(process.argv[9]);
        const registrations = new Workbook();
        const bytes = Uint8Array.from(Buffer.from(process.argv[5], 'base64'));
        const ids = [bytes, bytes, bytes.slice()].map(buffer=>registrations.addImage({extension:'gif',buffer}));
        registrations.addWorksheet('One').addImage(ids[0],'A1:B2');
        const two = registrations.addWorksheet('Two');
        two.addImage(ids[1],'A1:B2');
        two.addImage(ids[2],'D1:E2');
        const restored = new Workbook();
        restored.model=structuredClone(registrations.model);
        restored.getImage(ids[0]).buffer[13]=77;
        await restored.xlsx.writeFile(process.argv[10]);
        """, str(original), str(edited), str(streamed), str(assembled), gif_source,
        str(background), str(examples), str(streaming_examples), str(linked), str(shared_media)
    ], check=True)
    book = load_workbook(shared_media)
    for name, expected in (("One", [77]), ("Two", [77, 0])):
        pictures = sorted(book[name]._images, key=lambda picture: picture.anchor._from.col)
        assert len(pictures) == len(expected)
        for picture, red in zip(pictures, expected):
            data = picture._data()
            assert data == gif[:13] + bytes([red]) + gif[14:]
            with PillowImage.open(BytesIO(data)) as image:
                assert image.format == "GIF" and image.getpalette()[0] == red
                image.load()
    book.close()
    book = load_workbook(linked)
    with ZipFile(linked) as archive:
        for number, name in enumerate(("One", "Two"), start=1):
            image, = book[name]._images
            assert image._data() == png
            assert image.anchor._from.col == (2 if number == 1 else 0)
            assert (image.anchor.ext.cx, image.anchor.ext.cy) == (77 * 9525, 30 * 9525)
            drawing = ElementTree.fromstring(archive.read(f"xl/drawings/drawing{number}.xml"))
            link, = drawing.findall(".//{*}hlinkClick")
            assert link.get("tooltip") == "Edited"
            rel_id = link.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            rels = ElementTree.fromstring(archive.read(f"xl/drawings/_rels/drawing{number}.xml.rels"))
            rel, = [r for r in rels if r.get("Id") == rel_id]
            assert rel.get("Target") == "https://example.test/edited"
    book.close()
    for path in (examples, streaming_examples):
        check_examples(path, background, 0 if path == streaming_examples else 1)
    for path in (edited, streamed, assembled):
        check_background(path, 1 if path == streamed else 2)
    with ZipFile(edited) as archive:
        drawing = ElementTree.fromstring(archive.read("xl/drawings/drawing1.xml"))
        rectangle, = drawing.findall("{*}twoCellAnchor")
        for tag, expected in (("from", (4, 2, 0, 0)), ("to", (7, 6, 0, 80000))):
            marker = rectangle.find("{*}" + tag)
            assert tuple(int(marker.findtext("{*}" + field))
                         for field in ("col", "row", "colOff", "rowOff")) == expected
        link, = drawing.findall(".//{*}hlinkClick")
        assert link.get("tooltip") == "Updated & ready"
        rels = ElementTree.fromstring(archive.read("xl/drawings/_rels/drawing1.xml.rels"))
        rel_id = link.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        rel, = [r for r in rels if r.get("Id") == rel_id]
        assert rel.get("TargetMode") == "External"
        assert rel.get("Target") == "https://example.org/next?a=1&b=2"
    book = load_workbook(edited)
    # openpyxl exposes drawings on the worksheet's internal image collection.
    images = book.active._images
    assert len(images) == 3
    assert all(image._data() == png for image in images)
    anchors = {image.anchor._from.col: image.anchor for image in images}
    assert anchors[2]._from.row == 1
    assert anchors[2]._from.colOff == 500062 and anchors[2]._from.rowOff == 203200
    assert anchors[4]._from.row == 2 and anchors[4].to.rowOff == 80000
    assert anchors[4].to.col == 7 and anchors[4].to.row == 6
    assert anchors[1]._from.colOff == 304800
    assert anchors[1]._from.row == 3 and anchors[1]._from.rowOff == 47625
    assert anchors[1].ext.cx == 100 * 9525 and anchors[1].ext.cy == 25 * 9525
    book.close()
    book = load_workbook(streamed)
    assert book.active["A2"].value == 12
    image, = book.active._images
    assert image._data() == png
    assert image.anchor._from.col == 2 and image.anchor._from.row == 1
    assert image.anchor.to.col == 4 and image.anchor.to.row == 3
    assert image.anchor.to.colOff == 152400
    book.close()
    book = load_workbook(assembled)
    assert len(book.active._images) == 3
    assert all(image._data() == png for image in book.active._images)
    assert book.active["A1"].comment.text == "Packed note"
    assert book.active.tables["Orders"].ref == "A3:A4"
    assert book.active["A4"].value == "Pen"
    book.close()
print("openpyxl document, stream and assembled package image, table and note checks passed")
