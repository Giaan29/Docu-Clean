import { describe, expect, it, vi } from "vitest";

/**
 * Simulate a pdfjs-dist that cannot load the document (missing/corrupt content
 * streams, unsupported encoding, and so on). The cleaner must still return the
 * original file instead of failing the request, and it can use the pdf-lib
 * content streams to remove pages that contain no visible paint.
 */
vi.mock("pdfjs-dist/legacy/build/pdf.mjs", () => ({
  getDocument: () => ({
    promise: Promise.reject(new Error("analysis unavailable")),
    destroy: () => Promise.resolve(),
  }),
}));

import { PDFDocument, StandardFonts } from "@cantoo/pdf-lib";
import { cleanPdf } from "@/lib/engine/pdf";
import { DEFAULT_PDF_OPTIONS, type PdfOptions } from "@/lib/engine/types";

const BASE: PdfOptions = DEFAULT_PDF_OPTIONS;

describe("PDF engine: analysis unavailable", () => {
  it("returns the original bytes and flags the skipped analysis", async () => {
    const document = await PDFDocument.create();
    document.addPage([400, 600]);
    const input = await document.save();

    const result = await cleanPdf(input, { ...BASE, cropWhitespace: true });

    expect(result.report.analysisSkipped).toBe(true);
    expect(result.report.changed).toBe(false);
    expect(result.report.blankPagesRemoved).toBe(0);
    expect(result.report.croppedPages).toBe(0);
    expect(result.report.pagesBefore).toBe(1);
    expect(Buffer.from(result.bytes).equals(Buffer.from(input))).toBe(true);
  });

  it("removes an empty page from the content streams when full analysis fails", async () => {
    const document = await PDFDocument.create();
    const font = await document.embedFont(StandardFonts.Helvetica);

    document.addPage([400, 600]);
    const content = document.addPage([400, 600]);
    content.drawText("Content", { x: 100, y: 500, size: 14, font });

    const result = await cleanPdf(await document.save(), {
      ...BASE,
      cropWhitespace: true,
    });

    expect(result.report.analysisSkipped).toBe(true);
    expect(result.report.blankPagesRemoved).toBe(1);
    expect(result.report.pagesAfter).toBe(1);
    expect(result.report.croppedPages).toBe(0);
    expect(result.report.changed).toBe(true);

    const output = await PDFDocument.load(result.bytes);
    expect(output.getPageCount()).toBe(1);
  });
});
