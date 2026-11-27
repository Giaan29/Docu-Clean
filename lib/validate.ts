import { LIMITS, MIME_BY_FORMAT } from "./limits";
import { formatFromFilename, isDocm } from "./filename";
import { CleanError, type CleanFormat } from "./engine/types";

const ALLOWED_MIME: Record<CleanFormat, ReadonlySet<string>> = {
  docx: new Set([
    MIME_BY_FORMAT.docx,
    "application/msword",
    "application/octet-stream",
    "binary/octet-stream",
    "application/zip",
    "application/x-zip-compressed",
  ]),
  pdf: new Set([
    MIME_BY_FORMAT.pdf,
    "application/x-pdf",
    "application/octet-stream",
    "binary/octet-stream",
  ]),
};

const PDF_MAGIC = [0x25, 0x50, 0x44, 0x46, 0x2d]; // %PDF-
const ZIP_MAGIC = [0x50, 0x4b, 0x03, 0x04]; // PK..
const ZIP_EMPTY_MAGIC = [0x50, 0x4b, 0x05, 0x06];
const ZIP_SPANNED_MAGIC = [0x50, 0x4b, 0x07, 0x08];
const OLE_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

function startsWith(bytes: Uint8Array, prefix: readonly number[]): boolean {
  if (bytes.length < prefix.length) return false;
  return prefix.every((byte, index) => bytes[index] === byte);
}

/** Validate the extension. `.docm` gets a specific, honest message. */
export function assertSupportedFilename(filename: string): CleanFormat {
  if (isDocm(filename)) {
    throw new CleanError(
      "unsupported_format",
      "Macro-enabled Word documents (.docm) are not supported.",
    );
  }

  const format = formatFromFilename(filename);
  if (!format) {
    throw new CleanError("unsupported_format", "Only .docx and .pdf files are supported.");
  }
  return format;
}

export function assertAllowedMime(mime: string, format: CleanFormat): void {
  // Some browsers and proxies omit the MIME type. The magic-byte check still
  // protects the server in that case.
  if (!mime) return;

  if (!ALLOWED_MIME[format].has(mime.toLowerCase())) {
    throw new CleanError(
      "unsupported_format",
      format === "docx"
        ? "This file does not look like a Word document."
        : "This file does not look like a PDF.",
    );
  }
}

export function assertFileSize(size: number): void {
  if (size <= 0) {
    throw new CleanError("invalid_file", "The file is empty.");
  }
  if (size > LIMITS.maxFileBytes) {
    throw new CleanError(
      "file_too_large",
      `Files must be ${Math.floor(LIMITS.maxFileBytes / (1024 * 1024))} MB or smaller.`,
    );
  }
}

/** Verify the real content, not just the extension. */
export function assertMagic(bytes: Uint8Array, format: CleanFormat): void {
  if (format === "pdf") {
    if (!startsWith(bytes, PDF_MAGIC)) {
      throw new CleanError("invalid_file", "This file is not a valid PDF.");
    }
    return;
  }

  if (startsWith(bytes, OLE_MAGIC)) {
    throw new CleanError(
      "encrypted_file",
      "This Word document is password-protected. Remove the password and try again.",
    );
  }

  const isZip =
    startsWith(bytes, ZIP_MAGIC) ||
    startsWith(bytes, ZIP_EMPTY_MAGIC) ||
    startsWith(bytes, ZIP_SPANNED_MAGIC);

  if (!isZip) {
    throw new CleanError("invalid_file", "This file is not a valid .docx document.");
  }
}
