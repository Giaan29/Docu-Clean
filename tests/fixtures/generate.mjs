/**
 * Generates the checked-in fixture set used by the tests.
 *
 *   node tests/fixtures/generate.mjs
 *
 * PDFs are built with @cantoo/pdf-lib; DOCX files are minimal but valid
 * archives so the engine tests exercise real zip + XML handling.
 */

import { mkdir, writeFile } from "node:fs/promises";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import JSZip from "jszip";
import { PDFDocument, StandardFonts, rgb } from "@cantoo/pdf-lib";

const here = dirname(fileURLToPath(import.meta.url));
const outputDir = join(here, "files");

const NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
].join(" ");

const PNG_BASE64 =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=";

function contentTypes(extraDefaults = "") {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  ${extraDefaults}
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`;
}

const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

async function makeDocx(body, { extraParts = {}, extraDefaults = "" } = {}) {
  const zip = new JSZip();
  zip.file("[Content_Types].xml", contentTypes(extraDefaults));
  zip.file("_rels/.rels", ROOT_RELS);
  zip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NAMESPACES}><w:body>${body}</w:body></w:document>`,
  );
  for (const [name, value] of Object.entries(extraParts)) zip.file(name, value);
  return zip.generateAsync({ type: "uint8array" });
}

async function makePdf(build, options = {}) {
  const document = await PDFDocument.create();
  const font = await document.embedFont(StandardFonts.Helvetica);
  build(document, font);
  if (options.encrypt) {
    document.encrypt({ userPassword: "secret", ownerPassword: "owner" });
  }
  return document.save();
}

async function main() {
  await mkdir(outputDir, { recursive: true });

  const paragraph = (text) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

  await writeFile(
    join(outputDir, "double-spaces.docx"),
    await makeDocx(
      [
        paragraph("The  quick   brown    fox."),
        paragraph("  Leading and trailing spaces.  "),
        paragraph("One space stays."),
        "<w:sectPr/>",
      ].join(""),
    ),
  );

  await writeFile(
    join(outputDir, "blank-paragraphs.docx"),
    await makeDocx(
      [
        paragraph("First"),
        "<w:p/>",
        "<w:p/>",
        "<w:p/>",
        paragraph("Second"),
        "<w:p/>",
        paragraph("Third"),
        "<w:sectPr/>",
      ].join(""),
    ),
  );

  await writeFile(
    join(outputDir, "page-break.docx"),
    await makeDocx(
      [
        paragraph("Before the break"),
        '<w:p><w:r><w:br w:type="page"/></w:r></w:p>',
        '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Heading</w:t></w:r></w:p>',
        paragraph("After the heading"),
        "<w:sectPr/>",
      ].join(""),
    ),
  );

  await writeFile(
    join(outputDir, "trailing-blank.docx"),
    await makeDocx(
      [
        paragraph("Last real paragraph"),
        "<w:p/>",
        "<w:p/>",
        "<w:p/>",
        "<w:sectPr/>",
      ].join(""),
    ),
  );

  const drawing = `<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="9525" cy="9525"/><wp:docPr id="1" name="Picture 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="image1.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9525" cy="9525"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell  one</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>`;
  const sectionBreak = `<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr></w:p>`;

  await writeFile(
    join(outputDir, "images-tables.docx"),
    await makeDocx(
      [paragraph("Before media"), drawing, table, sectionBreak, paragraph("After media"), "<w:sectPr/>"].join(""),
      {
        extraDefaults: '<Default Extension="png" ContentType="image/png"/>',
        extraParts: {
          "word/media/image1.png": Uint8Array.from(Buffer.from(PNG_BASE64, "base64")),
          "word/_rels/document.xml.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>`,
        },
      },
    ),
  );

  await writeFile(
    join(outputDir, "blank-page.pdf"),
    await makePdf((document, font) => {
      const first = document.addPage([400, 600]);
      first.drawText("First page", { x: 100, y: 500, size: 14, font });
      document.addPage([400, 600]);
      const third = document.addPage([400, 600]);
      third.drawText("Third page", { x: 100, y: 500, size: 14, font });
    }),
  );

  await writeFile(
    join(outputDir, "wide-margin.pdf"),
    await makePdf((document, font) => {
      const page = document.addPage([400, 600]);
      page.drawText("Centered content", { x: 150, y: 290, size: 14, font });
      page.drawRectangle({ x: 140, y: 280, width: 120, height: 1, color: rgb(0, 0, 0) });
    }),
  );

  await writeFile(
    join(outputDir, "encrypted.pdf"),
    await makePdf(
      (document, font) => {
        const page = document.addPage([400, 600]);
        page.drawText("Secret", { x: 100, y: 500, size: 14, font });
      },
      { encrypt: true },
    ),
  );

  await writeFile(join(outputDir, "renamed-txt.pdf"), "This is plain text, not a PDF.\n");

  console.log(`Wrote fixtures to ${outputDir}`);
}

await main();
