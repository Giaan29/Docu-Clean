/**
 * Single source of truth for every hard limit in Docu Clean.
 * Imported by both the server route and the browser UI so they cannot drift.
 */

const MB = 1024 * 1024;

export const LIMITS = {
  /** Vercel caps serverless request bodies at 4.5 MB; leave room for multipart. */
  maxFileBytes: 4 * MB,
  maxPdfPages: 100,
  maxDocxUncompressedBytes: 40 * MB,
  maxDocxEntries: 2_000,
  filesPerRequest: 1,
  rateLimit: {
    windowMs: 10 * 60 * 1000,
    maxRequests: 10,
  },
  /** Explicit function duration so a request can never hang. */
  maxDurationSeconds: 60,
  cropPadding: {
    default: 18,
    max: 72,
  },
} as const;

export const ACCEPTED_EXTENSIONS = [".docx", ".pdf"] as const;

export const MIME_BY_FORMAT = {
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  pdf: "application/pdf",
} as const;
