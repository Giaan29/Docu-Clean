import { describe, expect, it, vi } from "vitest";

/**
 * Simulate a pdfjs-dist that cannot load the document (missing/corrupt content
 * streams, unsupported encoding, and so on). Analysis is only needed for the
 * optional blank-page and crop features, so the cleaner must still return the
 * original file instead of failing the request.
 */
vi.mock("pdfjs-dist/legacy/build/pdf.mjs", () => ({
  getDocument: () => ({
    promise: Promise.reject(new Error("analysis unavailable")),
    destroy: () => Promise.resolve(),
  }),
}));

import { PDFDocument } from "@cantoo/pdf-lib";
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
});
