import { z } from "zod";
import { LIMITS } from "./limits";
import {
  CleanError,
  DEFAULT_DOCX_OPTIONS,
  DEFAULT_PDF_OPTIONS,
  type CleanFormat,
  type DocxOptions,
  type PdfOptions,
} from "./engine/types";

export const docxOptionsSchema = z.object({
  collapseSpaces: z.boolean().default(DEFAULT_DOCX_OPTIONS.collapseSpaces),
  trimParagraphEdges: z.boolean().default(DEFAULT_DOCX_OPTIONS.trimParagraphEdges),
  removeEmptyParagraphs: z.boolean().default(DEFAULT_DOCX_OPTIONS.removeEmptyParagraphs),
  maxConsecutiveBlankLines: z
    .union([z.literal(0), z.literal(1), z.literal(2)])
    .default(DEFAULT_DOCX_OPTIONS.maxConsecutiveBlankLines),
  removeManualPageBreaks: z.boolean().default(DEFAULT_DOCX_OPTIONS.removeManualPageBreaks),
  removeTrailingBlankContent: z.boolean().default(DEFAULT_DOCX_OPTIONS.removeTrailingBlankContent),
});

export const pdfOptionsSchema = z.object({
  removeBlankPages: z.boolean().default(DEFAULT_PDF_OPTIONS.removeBlankPages),
  cropWhitespace: z.boolean().default(DEFAULT_PDF_OPTIONS.cropWhitespace),
  uniformCrop: z.boolean().default(DEFAULT_PDF_OPTIONS.uniformCrop),
  cropPadding: z
    .number()
    .int()
    .min(0)
    .max(LIMITS.cropPadding.max)
    .default(DEFAULT_PDF_OPTIONS.cropPadding),
});

/** Parse the multipart `options` field. Missing options fall back to defaults. */
export function parseDocxOptions(raw: FormDataEntryValue | null): DocxOptions {
  return parseWith(docxOptionsSchema, raw);
}

export function parsePdfOptions(raw: FormDataEntryValue | null): PdfOptions {
  return parseWith(pdfOptionsSchema, raw);
}

export function parseOptionsFor(
  raw: FormDataEntryValue | null,
  format: CleanFormat,
): DocxOptions | PdfOptions {
  return format === "docx" ? parseDocxOptions(raw) : parsePdfOptions(raw);
}

function parseWith<T>(schema: z.ZodType<T>, raw: FormDataEntryValue | null): T {
  let value: unknown = {};
  if (typeof raw === "string" && raw.trim().length > 0) {
    try {
      value = JSON.parse(raw);
    } catch {
      throw new CleanError("invalid_options", "The cleanup options could not be read.");
    }
  }

  if (value === null || typeof value !== "object" || Array.isArray(value)) {
    throw new CleanError("invalid_options", "The cleanup options must be a JSON object.");
  }

  const result = schema.safeParse(value);
  if (!result.success) {
    throw new CleanError("invalid_options", "One or more cleanup options are invalid.");
  }
  return result.data;
}
