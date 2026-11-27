import type { CleanFormat } from "./engine/types";

const MAX_BASE_LENGTH = 80;

/** Return the format implied by the file extension, or null. */
export function formatFromFilename(filename: string): CleanFormat | null {
  const lower = filename.trim().toLowerCase();
  if (lower.endsWith(".docx")) return "docx";
  if (lower.endsWith(".pdf")) return "pdf";
  return null;
}

export function isDocm(filename: string): boolean {
  return filename.trim().toLowerCase().endsWith(".docm");
}

/**
 * Strip directories, control characters, and characters that are awkward in
 * download headers or on disk. The result is always safe to use as a base name.
 */
export function sanitizeBaseName(filename: string): string {
  const base = filename.replace(/^.*[\\/]/, "");
  const withoutExtension = base.replace(/\.[^.]+$/, "");

  const cleaned = withoutExtension
    .normalize("NFKC")
    .replace(/[\u0000-\u001f\u007f]/g, "")
    .replace(/[<>:"/\\|?*]/g, "-")
    .replace(/\s+/g, " ")
    .replace(/^[.\s-]+|[.\s-]+$/g, "")
    .slice(0, MAX_BASE_LENGTH)
    .trim();

  return cleaned || "document";
}

/** `original-name-cleaned.docx` / `.pdf`. */
export function cleanedFilename(originalName: string, format: CleanFormat): string {
  return `${sanitizeBaseName(originalName)}-cleaned.${format}`;
}

/** Safe `Content-Disposition` value with an ASCII fallback and RFC 5987 name. */
export function contentDisposition(filename: string): string {
  const ascii = filename.replace(/[^\x20-\x7e]/g, "_").replace(/["\\]/g, "_");
  const encoded = encodeURIComponent(filename).replace(
    /['()*]/g,
    (char) => `%${char.charCodeAt(0).toString(16).toUpperCase()}`,
  );
  return `attachment; filename="${ascii}"; filename*=UTF-8''${encoded}`;
}

/** Read the `filename*` or `filename` parameter from a Content-Disposition value. */
export function filenameFromContentDisposition(value: string | null): string | null {
  if (!value) return null;

  const extended = /filename\*=UTF-8''([^;]+)/i.exec(value);
  if (extended?.[1]) {
    try {
      return decodeURIComponent(extended[1]);
    } catch {
      return extended[1];
    }
  }

  const plain = /filename="?([^";]+)"?/i.exec(value);
  return plain?.[1] ?? null;
}
