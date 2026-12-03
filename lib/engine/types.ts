/** Shared types for the cleaning engines and the API. No Next.js imports here. */

export type CleanFormat = "docx" | "pdf";

export interface DocxOptions {
  collapseSpaces: boolean;
  trimParagraphEdges: boolean;
  removeEmptyParagraphs: boolean;
  maxConsecutiveBlankLines: 0 | 1 | 2;
  removeManualPageBreaks: boolean;
  removeTrailingBlankContent: boolean;
}

export interface PdfOptions {
  removeBlankPages: boolean;
  cropWhitespace: boolean;
  uniformCrop: boolean;
  cropPadding: number;
}

export type CleanOptions =
  | { format: "docx"; docx: DocxOptions }
  | { format: "pdf"; pdf: PdfOptions };

export interface CleanReport {
  format: CleanFormat;
  bytesBefore: number;
  bytesAfter: number;
  /** Null for DOCX: true pagination depends on the renderer. */
  pagesBefore: number | null;
  pagesAfter: number | null;
  spacesCollapsed: number;
  spacesTrimmed: number;
  emptyParagraphsRemoved: number;
  /** Blank lines created by `w:br`/`w:cr` line breaks, not whole paragraphs. */
  blankLinesRemoved: number;
  pageBreaksRemoved: number;
  blankPagesRemoved: number;
  croppedPages: number;
  /**
   * True when the PDF content analysis could not run (for example a malformed
   * or unsupported content stream). Blank-page removal and cropping are skipped
   * instead of failing the whole request, and the file is returned unchanged.
   */
  analysisSkipped: boolean;
  /** False when the file was already clean and nothing was changed. */
  changed: boolean;
}

export type CleanErrorCode =
  | "invalid_file"
  | "invalid_options"
  | "file_too_large"
  | "unsupported_format"
  | "encrypted_file"
  | "rate_limited"
  | "processing_failed";

const STATUS_BY_CODE: Record<CleanErrorCode, number> = {
  invalid_file: 400,
  invalid_options: 400,
  file_too_large: 413,
  unsupported_format: 415,
  encrypted_file: 422,
  rate_limited: 429,
  processing_failed: 500,
};

/** Error that is safe to show to the user and safe to map to an HTTP status. */
export class CleanError extends Error {
  readonly code: CleanErrorCode;
  readonly status: number;

  constructor(code: CleanErrorCode, message: string) {
    super(message);
    this.name = "CleanError";
    this.code = code;
    this.status = STATUS_BY_CODE[code];
  }
}

export function isCleanError(error: unknown): error is CleanError {
  return error instanceof CleanError;
}

export const DEFAULT_DOCX_OPTIONS: DocxOptions = {
  collapseSpaces: true,
  trimParagraphEdges: true,
  removeEmptyParagraphs: true,
  maxConsecutiveBlankLines: 0,
  removeManualPageBreaks: false,
  removeTrailingBlankContent: true,
};

export const DEFAULT_PDF_OPTIONS: PdfOptions = {
  removeBlankPages: true,
  cropWhitespace: false,
  uniformCrop: true,
  cropPadding: 18,
};
