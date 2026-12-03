import { describe, expect, it } from "vitest";
import {
  PDFDocument,
  StandardFonts,
  clip,
  closePath,
  endPath,
  lineTo,
  moveTo,
  popGraphicsState,
  pushGraphicsState,
  rgb,
} from "@cantoo/pdf-lib";
import { cleanPdf } from "@/lib/engine/pdf";
import { DEFAULT_PDF_OPTIONS, type PdfOptions } from "@/lib/engine/types";
import { fixture } from "./helpers";

const BASE: PdfOptions = DEFAULT_PDF_OPTIONS;

// 4x4 solid white PNG (generated with @napi-rs/canvas).
const WHITE_PNG =
  "iVBORw0KGgoAAAANSUhEUgAAAAQAAAAECAYAAACp8Z5+AAAABHNCSVQICAgIfAhkiAAAAAFzUkdCAK7OHOkAAAAWSURBVAiZY/z///9/BiTAxIAGCAsAAAZdBAS4SSTsAAAAAElFTkSuQmCC";

async function twoPagePdf(firstText: string, secondText: string): Promise<Uint8Array> {
  const document = await PDFDocument.create();
  const font = await document.embedFont(StandardFonts.Helvetica);

  const first = document.addPage([400, 600]);
  first.drawText(firstText, { x: 100, y: 500, size: 14, font });

  const second = document.addPage([400, 600]);
  second.drawText(secondText, { x: 50, y: 50, size: 14, font });

  return document.save();
}

describe("PDF engine: blank pages", () => {
  it("removes a blank page in the middle", async () => {
    const input = await fixture("blank-page.pdf");
    const result = await cleanPdf(input, BASE);

    expect(result.report.blankPagesRemoved).toBe(1);
    expect(result.report.pagesBefore).toBe(3);
    expect(result.report.pagesAfter).toBe(2);
    expect(result.report.changed).toBe(true);

    const output = await PDFDocument.load(result.bytes);
    expect(output.getPageCount()).toBe(2);
  });

  it("returns the original bytes when no option is selected", async () => {
    const input = await fixture("blank-page.pdf");
    const result = await cleanPdf(input, {
      ...BASE,
      removeBlankPages: false,
      cropWhitespace: false,
    });

    expect(result.report.changed).toBe(false);
    expect(result.report.blankPagesRemoved).toBe(0);
    expect(Buffer.from(result.bytes).equals(Buffer.from(input))).toBe(true);
  });

  it("keeps a page with visible vector content", async () => {
    const document = await PDFDocument.create();
    const page = document.addPage([400, 600]);
    page.drawRectangle({ x: 100, y: 100, width: 100, height: 100, color: rgb(0, 0, 0) });

    const result = await cleanPdf(await document.save(), BASE);

    expect(result.report.blankPagesRemoved).toBe(0);
    expect(result.report.changed).toBe(false);
  });

  it("treats a white full-page rectangle as a background, not content", async () => {
    const document = await PDFDocument.create();
    const font = await document.embedFont(StandardFonts.Helvetica);

    const blank = document.addPage([400, 600]);
    blank.drawRectangle({ x: 0, y: 0, width: 400, height: 600, color: rgb(1, 1, 1) });

    const textPage = document.addPage([400, 600]);
    textPage.drawText("Content", { x: 100, y: 500, size: 14, font });

    const result = await cleanPdf(await document.save(), BASE);

    expect(result.report.blankPagesRemoved).toBe(1);
    expect(result.report.pagesAfter).toBe(1);
  });

  it("ignores a path that is only used for clipping", async () => {
    const document = await PDFDocument.create();
    const font = await document.embedFont(StandardFonts.Helvetica);

    // A clipping path paints nothing; the page is still blank.
    const clipped = document.addPage([400, 600]);
    clipped.pushOperators(
      pushGraphicsState(),
      moveTo(50, 50),
      lineTo(350, 50),
      lineTo(350, 550),
      lineTo(50, 550),
      closePath(),
      clip(),
      endPath(),
      popGraphicsState(),
    );

    const content = document.addPage([400, 600]);
    content.drawText("Content", { x: 100, y: 500, size: 14, font });

    const result = await cleanPdf(await document.save(), BASE);

    expect(result.report.blankPagesRemoved).toBe(1);
    expect(result.report.pagesAfter).toBe(1);
    expect(result.report.changed).toBe(true);
  });

  it("removes a page whose only content is a full-page white image", async () => {
    const document = await PDFDocument.create();
    const font = await document.embedFont(StandardFonts.Helvetica);
    const white = await document.embedPng(WHITE_PNG);

    // Scanned blank pages are usually a white image covering the whole page.
    const scannedBlank = document.addPage([400, 600]);
    scannedBlank.drawImage(white, { x: 0, y: 0, width: 400, height: 600 });

    const content = document.addPage([400, 600]);
    content.drawText("Content", { x: 100, y: 500, size: 14, font });

    const result = await cleanPdf(await document.save(), BASE);

    expect(result.report.blankPagesRemoved).toBe(1);
    expect(result.report.pagesAfter).toBe(1);
  });

  it("removes a page that only contains a page number", async () => {
    const document = await PDFDocument.create();
    const font = await document.embedFont(StandardFonts.Helvetica);

    const numbered = document.addPage([400, 600]);
    numbered.drawText("2", { x: 195, y: 20, size: 10, font });

    const content = document.addPage([400, 600]);
    content.drawText("Content", { x: 100, y: 500, size: 14, font });

    const result = await cleanPdf(await document.save(), BASE);

    expect(result.report.blankPagesRemoved).toBe(1);
    expect(result.report.pagesAfter).toBe(1);
  });

  it("removes a blank page that only contains a header and footer", async () => {
    const document = await PDFDocument.create();
    const font = await document.embedFont(StandardFonts.Helvetica);

    const furniture = document.addPage([400, 600]);
    furniture.drawText("Chapter one - running header", { x: 50, y: 570, size: 10, font });
    furniture.drawText("Page 2 of 5", { x: 170, y: 20, size: 10, font });

    const content = document.addPage([400, 600]);
    content.drawText("Content", { x: 100, y: 500, size: 14, font });

    const result = await cleanPdf(await document.save(), BASE);

    expect(result.report.blankPagesRemoved).toBe(1);
    expect(result.report.pagesAfter).toBe(1);
  });

  it("keeps a page whose only text is a large heading in the margin band", async () => {
    const document = await PDFDocument.create();
    const font = await document.embedFont(StandardFonts.Helvetica);

    const heading = document.addPage([400, 600]);
    heading.drawText("Chapter One", { x: 100, y: 560, size: 24, font });
    heading.drawText("Page 2", { x: 180, y: 20, size: 10, font });

    const content = document.addPage([400, 600]);
    content.drawText("Content", { x: 100, y: 500, size: 14, font });

    const result = await cleanPdf(await document.save(), BASE);

    expect(result.report.blankPagesRemoved).toBe(0);
    expect(result.report.pagesAfter).toBe(2);
  });

  it("keeps a page with a short line of body text", async () => {
    const document = await PDFDocument.create();
    const font = await document.embedFont(StandardFonts.Helvetica);

    const short = document.addPage([400, 600]);
    short.drawText("Hello", { x: 180, y: 300, size: 14, font });

    const content = document.addPage([400, 600]);
    content.drawText("Content", { x: 100, y: 500, size: 14, font });

    const result = await cleanPdf(await document.save(), BASE);

    expect(result.report.blankPagesRemoved).toBe(0);
  });

  it("does not remove every page when the whole file is blank", async () => {
    const document = await PDFDocument.create();
    const page = document.addPage([400, 600]);
    page.drawRectangle({ x: 0, y: 0, width: 400, height: 600, color: rgb(1, 1, 1) });

    const result = await cleanPdf(await document.save(), BASE);

    expect(result.report.blankPagesRemoved).toBe(0);
    expect(result.report.pagesAfter).toBe(1);
    expect(result.report.changed).toBe(false);
  });
});

describe("PDF engine: cropping", () => {
  it("tightens the CropBox around the content", async () => {
    const input = await fixture("wide-margin.pdf");
    const result = await cleanPdf(input, { ...BASE, cropWhitespace: true });

    expect(result.report.croppedPages).toBe(1);
    expect(result.report.changed).toBe(true);

    const output = await PDFDocument.load(result.bytes);
    const crop = output.getPage(0).getCropBox();

    expect(crop.width).toBeLessThan(400);
    expect(crop.height).toBeLessThan(600);
    // The text is at x 150, y 290 with a 14 pt height; the crop must contain it.
    expect(crop.x).toBeLessThanOrEqual(150);
    expect(crop.y).toBeLessThanOrEqual(290);
    expect(crop.x + crop.width).toBeGreaterThanOrEqual(250);
    expect(crop.y + crop.height).toBeGreaterThanOrEqual(304);
  });

  it("uses the same box for every page in uniform mode", async () => {
    const input = await twoPagePdf("A long line of text on the first page", "B");
    const result = await cleanPdf(input, {
      ...BASE,
      removeBlankPages: false,
      cropWhitespace: true,
      uniformCrop: true,
    });

    const output = await PDFDocument.load(result.bytes);
    const first = output.getPage(0).getCropBox();
    const second = output.getPage(1).getCropBox();

    expect(first.width).toBeCloseTo(second.width, 4);
    expect(first.height).toBeCloseTo(second.height, 4);
    expect(first.x).toBeCloseTo(second.x, 4);
    expect(first.y).toBeCloseTo(second.y, 4);
  });

  it("uses per-page boxes when uniform mode is off", async () => {
    const input = await twoPagePdf(
      "A long line of text on the first page",
      "A second page with more text",
    );
    const result = await cleanPdf(input, {
      ...BASE,
      removeBlankPages: false,
      cropWhitespace: true,
      uniformCrop: false,
    });

    const output = await PDFDocument.load(result.bytes);
    const first = output.getPage(0).getCropBox();
    const second = output.getPage(1).getCropBox();

    expect(first.width).toBeGreaterThan(second.width);
  });

  it("honours the crop padding", async () => {
    const input = await fixture("wide-margin.pdf");
    const tight = await cleanPdf(input, {
      ...BASE,
      cropWhitespace: true,
      uniformCrop: false,
      cropPadding: 0,
    });
    const loose = await cleanPdf(input, {
      ...BASE,
      cropWhitespace: true,
      uniformCrop: false,
      cropPadding: 36,
    });

    const tightBox = (await PDFDocument.load(tight.bytes)).getPage(0).getCropBox();
    const looseBox = (await PDFDocument.load(loose.bytes)).getPage(0).getCropBox();

    expect(looseBox.width).toBeGreaterThan(tightBox.width);
    expect(looseBox.height).toBeGreaterThan(tightBox.height);
  });
});

describe("PDF engine: rejection", () => {
  it("rejects encrypted PDFs", async () => {
    await expect(cleanPdf(await fixture("encrypted.pdf"), BASE)).rejects.toMatchObject({
      code: "encrypted_file",
      status: 422,
    });
  });

  it("rejects a text file renamed to .pdf", async () => {
    await expect(cleanPdf(await fixture("renamed-txt.pdf"), BASE)).rejects.toMatchObject({
      code: "invalid_file",
    });
  });

  it("rejects a PDF with a damaged page tree as an invalid file", async () => {
    // pdf-lib loads this lazily; the page tree only fails when pages are read.
    const bytes = new TextEncoder().encode(
      "%PDF-1.4\n1 0 obj\n<<\n/Type /Catalog\n>>\ntrailer\n<<\n/Root 1 0 R\n>>\n",
    );

    await expect(cleanPdf(bytes, BASE)).rejects.toMatchObject({
      code: "invalid_file",
      status: 400,
    });
  });
});
