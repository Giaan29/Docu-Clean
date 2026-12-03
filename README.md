# Docu Clean

A small web tool that removes extra spaces, stray blank lines, and empty pages from Word
(`.docx`) and PDF files, then hands the cleaned file back. Built with Next.js App Router,
React, and TypeScript, and designed to deploy on Vercel with no database and no accounts.

## What it does

Word documents (`.docx`):

- Collapse repeated spaces.
- Trim leading and trailing spaces in each paragraph.
- Remove empty paragraphs.
- Remove blank lines made with `w:br`/`w:cr` line breaks, including leading and trailing
  blanks inside a paragraph.
- Limit consecutive blank paragraphs to 0, 1, or 2.
- Remove manual page breaks and page-break-before settings.
- Strip trailing blank content that pushes text onto an extra last page.

The cleaner edits `word/document.xml` inside the zip and re-zips the archive. Styles,
images, headers, footers, footnotes, and relationships are left alone. Tables are only
space-collapsed; their structure and empty cells are preserved.

PDF files:

- Remove blank pages. Each page is rendered to a small offscreen canvas and measured, so
  blank scanned pages, full-page white images, and pages that only contain a page number,
  header, or footer are detected. A page with a real line of body text is kept.
- Crop outer whitespace by tightening the page CropBox around the rendered ink, with
  configurable padding and an optional uniform crop across all pages.

PDF pages are fixed layout. The cleaner does not reflow text or remove spaces between
words, and the interface says so next to the options. Cropping changes only the CropBox,
so the original content is never deleted.

If a PDF's contents cannot be fully analyzed, the cleaner falls back to the page content
streams: pages with no visible drawing operators are still removed, but page margins are
left untouched and the report says the analysis was partial. A single unreadable page is
treated as non-blank so the rest of the document is still processed.

Word page counts are not shown in the report because true pagination depends on the app
that opens the file. The report shows spaces, paragraphs, page breaks, and file size
instead.

## Limits

All limits live in `lib/limits.ts` and are enforced on the server, with the file-size and
type checks mirrored in the browser.

| Limit | Value |
| --- | --- |
| Max file size | 4 MB |
| Max PDF pages | 100 |
| Max DOCX uncompressed size | 40 MB |
| Max zip entries in a DOCX | 2,000 |
| Files per request | 1 |
| Rate limit | 10 requests per 10 minutes per IP |
| Function duration | 60 seconds |

## Privacy and file lifetime

Files are received in the request, processed in memory, and returned in the same response.
There is no database, blob store, disk write, or temp file. Nothing is persisted after the
response completes.

Server logs contain only the format, size in bytes, duration, and status. File names,
document text, and file bytes are never logged.

## Validation

- The extension is checked, then the real content (the browser MIME type is not
  trusted, because Linux/Windows office suites such as WPS register their own types):
  - PDF must start with `%PDF-`.
  - DOCX must be a zip containing `[Content_Types].xml` and `word/document.xml`.
- `.docm` files and DOCX archives containing `vbaProject.bin` are rejected.
- Encrypted PDFs and password-protected Word documents are rejected with a clear message.
- Zip bombs are bounded by the entry-count and uncompressed-size limits.
- Document content is parsed only. Nothing inside a document is executed.

## API

### `POST /api/clean`

`multipart/form-data` with:

- `file`: one `.docx` or `.pdf` file.
- `options`: JSON string. Missing fields fall back to the defaults.

Success returns `200` with the cleaned file as the response body and:

- `Content-Disposition: attachment; filename="..."`
- `X-Clean-Report`: URL-encoded JSON report.

Errors return JSON:

```json
{ "error": "invalid_file", "message": "This file is not a valid PDF." }
```

| Status | Code | Meaning |
| --- | --- | --- |
| 400 | `invalid_file` | Wrong content, corrupted, or failed a content check |
| 400 | `invalid_options` | The options JSON is not valid |
| 413 | `file_too_large` | Over the size limit |
| 415 | `unsupported_format` | Not `.docx` or `.pdf`, or a macro-enabled file |
| 422 | `encrypted_file` | Password-protected |
| 429 | `rate_limited` | Too many requests |
| 500 | `processing_failed` | Unexpected failure |

Report shape:

```json
{
  "format": "docx",
  "bytesBefore": 182340,
  "bytesAfter": 179102,
  "pagesBefore": null,
  "pagesAfter": null,
  "spacesCollapsed": 214,
  "spacesTrimmed": 12,
  "emptyParagraphsRemoved": 37,
  "blankLinesRemoved": 8,
  "pageBreaksRemoved": 2,
  "blankPagesRemoved": 0,
  "croppedPages": 0,
  "analysisSkipped": false,
  "changed": true
}
```

## Local development

Requires Node.js 26.x (the version pinned in `package.json` and used by Vercel). Node 22
or newer is needed by `pdfjs-dist` if you are running a newer local version.

```bash
npm install
npm run dev
```

`@napi-rs/canvas` installs a prebuilt native binary for your platform. If it cannot be
loaded, PDF cleaning still works and falls back to text/drawing analysis, but scanned
blank pages may not be detected.

Open `http://localhost:3000`.

```bash
npm test       # unit and route tests
npm run build  # production build
npm run start  # serve the production build
```

TypeScript is on 6.0.x because `eslint-config-next`'s `typescript-eslint` does not support
TypeScript 7.0 yet. The Next.js build and tests pass with TS 7, but linting fails.

## Tests

Tests use Vitest. Checked-in fixtures live in `tests/fixtures/files` and are generated by
`tests/fixtures/generate.mjs` (`node tests/fixtures/generate.mjs`). Some DOCX tests also
build minimal valid archives in memory. The PDF tests cover blank pages, clipping-only
paths, wide margins, and an encrypted file, and the route tests exercise the handler
directly for success, size rejection, wrong type, and encrypted input.

Run them with:

```bash
npm test
```

## Deploying to Vercel

1. Connect the repository and deploy with the default Next.js settings.
2. Keep `engines.node` at `26.x`. The processing route runs on the Node.js runtime with an
   explicit `maxDuration` of 60 seconds (`app/api/clean/route.ts`, mirrored in
   `vercel.json`).
3. Enable a Vercel Firewall rate-limit rule: 10 requests per 10 minutes per IP. The small
   in-memory limiter in `lib/rate-limit.ts` is only a fallback; serverless instances do
   not share memory.
4. No environment variables are required.
5. Smoke test the deployed URL with a 3.9 MB file and a 4.1 MB file to confirm the limit.

## Security headers

`proxy.ts` sets a nonce-based `Content-Security-Policy` for pages. `next.config.ts` adds
`X-Content-Type-Options: nosniff`, `Referrer-Policy`, `X-Frame-Options`, and a restrictive
`Permissions-Policy`. There are no third-party analytics or trackers.

## Not supported in v1

- Legacy `.doc`, `.docm`, `.odt`, and `.rtf` files.
- Editing content or reflowing layout beyond whitespace.
- Accounts, history, or cloud sync.
- OCR for scanned PDFs.
- Batch processing.
- Larger files with temporary blob storage (see section 4.3 of `project_overview.md` for
  the optional v2 design).
