import { beforeEach, describe, expect, it } from "vitest";
import {
  cleanedFilename,
  contentDisposition,
  filenameFromContentDisposition,
  formatFromFilename,
  isDocm,
  sanitizeBaseName,
} from "@/lib/filename";
import { LIMITS } from "@/lib/limits";
import { checkRateLimit, resetRateLimit } from "@/lib/rate-limit";
import {
  assertAllowedMime,
  assertFileSize,
  assertMagic,
  assertSupportedFilename,
} from "@/lib/validate";

describe("filenames", () => {
  it("detects formats from extensions case-insensitively", () => {
    expect(formatFromFilename("Report.DOCX")).toBe("docx");
    expect(formatFromFilename("scan.Pdf")).toBe("pdf");
    expect(formatFromFilename("notes.txt")).toBeNull();
    expect(isDocm("macro.docm")).toBe(true);
  });

  it("strips paths and adds the cleaned suffix", () => {
    expect(cleanedFilename("../../My Report.docx", "docx")).toBe("My Report-cleaned.docx");
    expect(cleanedFilename("a/b/c.pdf", "pdf")).toBe("c-cleaned.pdf");
    expect(cleanedFilename("report.DOCX", "docx")).toBe("report-cleaned.docx");
    expect(cleanedFilename("....docx", "docx")).toBe("document-cleaned.docx");
  });

  it("limits the base name length", () => {
    const long = `${"a".repeat(200)}.pdf`;
    expect(sanitizeBaseName(long).length).toBeLessThanOrEqual(80);
  });

  it("builds and parses a safe Content-Disposition", () => {
    const value = contentDisposition("résumé.pdf");
    expect(value).toContain('filename="r_sum_.pdf"');
    expect(value).toContain("filename*=UTF-8''r%C3%A9sum%C3%A9.pdf");
    expect(filenameFromContentDisposition(value)).toBe("résumé.pdf");
    expect(filenameFromContentDisposition('attachment; filename="plain.pdf"')).toBe("plain.pdf");
    expect(filenameFromContentDisposition(null)).toBeNull();
  });
});

describe("validation", () => {
  it("accepts .docx and .pdf and rejects other extensions", () => {
    expect(assertSupportedFilename("a.docx")).toBe("docx");
    expect(assertSupportedFilename("a.pdf")).toBe("pdf");
    expect(() => assertSupportedFilename("a.docm")).toThrowError(
      expect.objectContaining({ code: "unsupported_format" }),
    );
    expect(() => assertSupportedFilename("a.txt")).toThrowError(
      expect.objectContaining({ code: "unsupported_format" }),
    );
  });

  it("rejects obvious MIME mismatches but tolerates generic types", () => {
    expect(() => assertAllowedMime("", "docx")).not.toThrow();
    expect(() => assertAllowedMime("application/octet-stream", "pdf")).not.toThrow();
    expect(() => assertAllowedMime("image/png", "docx")).toThrowError(
      expect.objectContaining({ code: "unsupported_format" }),
    );
  });

  it("enforces the size limit", () => {
    expect(() => assertFileSize(0)).toThrowError(
      expect.objectContaining({ code: "invalid_file" }),
    );
    expect(() => assertFileSize(LIMITS.maxFileBytes + 1)).toThrowError(
      expect.objectContaining({ code: "file_too_large", status: 413 }),
    );
    expect(() => assertFileSize(LIMITS.maxFileBytes)).not.toThrow();
  });

  it("checks PDF magic bytes", () => {
    const encoder = new TextEncoder();
    expect(() => assertMagic(encoder.encode("%PDF-1.7"), "pdf")).not.toThrow();
    expect(() => assertMagic(encoder.encode("plain text"), "pdf")).toThrowError(
      expect.objectContaining({ code: "invalid_file" }),
    );
  });

  it("checks DOCX zip magic bytes and detects OLE encryption", () => {
    const zip = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x00]);
    const ole = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    const text = new TextEncoder().encode("plain text");

    expect(() => assertMagic(zip, "docx")).not.toThrow();
    expect(() => assertMagic(ole, "docx")).toThrowError(
      expect.objectContaining({ code: "encrypted_file", status: 422 }),
    );
    expect(() => assertMagic(text, "docx")).toThrowError(
      expect.objectContaining({ code: "invalid_file" }),
    );
  });
});

describe("rate limiting", () => {
  beforeEach(() => resetRateLimit());

  it("allows the configured number of requests per window", () => {
    const start = 1_000_000;
    for (let index = 0; index < LIMITS.rateLimit.maxRequests; index += 1) {
      expect(checkRateLimit("ip", start).allowed).toBe(true);
    }

    const blocked = checkRateLimit("ip", start);
    expect(blocked.allowed).toBe(false);
    expect(blocked.retryAfterSeconds).toBeGreaterThan(0);

    const later = start + LIMITS.rateLimit.windowMs + 1;
    expect(checkRateLimit("ip", later).allowed).toBe(true);
  });

  it("keeps separate buckets per key", () => {
    const start = 2_000_000;
    for (let index = 0; index < LIMITS.rateLimit.maxRequests; index += 1) {
      checkRateLimit("one", start);
    }

    expect(checkRateLimit("one", start).allowed).toBe(false);
    expect(checkRateLimit("two", start).allowed).toBe(true);
  });
});
