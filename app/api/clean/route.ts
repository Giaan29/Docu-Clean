import { contentDisposition, cleanedFilename } from "@/lib/filename";
import { LIMITS, MIME_BY_FORMAT } from "@/lib/limits";
import { checkRateLimit } from "@/lib/rate-limit";
import { cleanDocx } from "@/lib/engine/docx";
import { cleanPdf } from "@/lib/engine/pdf";
import { CleanError, isCleanError, type CleanFormat } from "@/lib/engine/types";
import { parseDocxOptions, parsePdfOptions } from "@/lib/options";
import { assertFileSize, assertMagic, assertSupportedFilename } from "@/lib/validate";

export const runtime = "nodejs";
// Must be a literal so Next.js can statically read the route segment config.
export const maxDuration = 60;

const NO_STORE = { "Cache-Control": "no-store" } as const;

export async function POST(request: Request): Promise<Response> {
  const startedAt = Date.now();
  let format: CleanFormat | null = null;
  let size = 0;

  try {
    const rate = checkRateLimit(clientIp(request));
    if (!rate.allowed) {
      return errorResponse(
        new CleanError("rate_limited", "Too many requests. Try again in a few minutes."),
        { "Retry-After": String(rate.retryAfterSeconds) },
      );
    }

    const declaredLength = Number(request.headers.get("content-length") ?? "0");
    if (Number.isFinite(declaredLength) && declaredLength > LIMITS.maxFileBytes + 512 * 1024) {
      throw new CleanError(
        "file_too_large",
        `Files must be ${Math.floor(LIMITS.maxFileBytes / (1024 * 1024))} MB or smaller.`,
      );
    }

    const contentType = request.headers.get("content-type") ?? "";
    if (!contentType.toLowerCase().includes("multipart/form-data")) {
      throw new CleanError("invalid_file", "Send the file as multipart/form-data.");
    }

    let form: FormData;
    try {
      form = await request.formData();
    } catch {
      throw new CleanError("invalid_file", "The upload could not be read.");
    }

    const files = form.getAll("file");
    if (files.length !== 1 || !(files[0] instanceof File)) {
      throw new CleanError("invalid_file", "Upload exactly one file.");
    }

    const file = files[0];
    size = file.size;

    format = assertSupportedFilename(file.name);
    assertFileSize(size);

    // The MIME type is not trusted: operating systems and office suites
    // register their own types (for example `application/wps-office.docx` on
    // Fedora/Windows with WPS Office), so a whitelist rejects valid files on
    // some machines. The extension and the content checks below are the real
    // gate, and they work the same on every OS.
    const bytes = new Uint8Array(await file.arrayBuffer());
    assertMagic(bytes, format);

    const result =
      format === "docx"
        ? await cleanDocx(bytes, parseDocxOptions(form.get("options")))
        : await cleanPdf(bytes, parsePdfOptions(form.get("options")));

    const headers = new Headers({
      "Content-Type": MIME_BY_FORMAT[format],
      "Content-Disposition": contentDisposition(cleanedFilename(file.name, format)),
      "Content-Length": String(result.bytes.length),
      "X-Clean-Report": encodeURIComponent(JSON.stringify(result.report)),
      ...NO_STORE,
    });

    logResult(200, format, size, startedAt);

    return new Response(result.bytes as unknown as BodyInit, { status: 200, headers });
  } catch (error) {
    const cleanError = toCleanError(error);
    logResult(cleanError.status, format, size, startedAt, cleanError.code);
    return errorResponse(cleanError);
  }
}

function clientIp(request: Request): string {
  const forwarded = request.headers.get("x-forwarded-for");
  if (forwarded) return forwarded.split(",")[0]?.trim() || "unknown";
  return request.headers.get("x-real-ip") ?? "unknown";
}

function toCleanError(error: unknown): CleanError {
  if (isCleanError(error)) return error;
  return new CleanError("processing_failed", "The file could not be cleaned. Try again.");
}

function errorResponse(
  error: CleanError,
  extraHeaders: Record<string, string> = {},
): Response {
  return Response.json(
    { error: error.code, message: error.message },
    {
      status: error.status,
      headers: { ...NO_STORE, ...extraHeaders },
    },
  );
}

/**
 * Log only metadata: format, size, duration, status. Never the file name,
 * document text, or any bytes.
 */
function logResult(
  status: number,
  format: CleanFormat | null,
  size: number,
  startedAt: number,
  code?: string,
): void {
  console.info(
    JSON.stringify({
      event: "clean",
      format,
      bytes: size,
      durationMs: Date.now() - startedAt,
      status,
      ...(code ? { code } : {}),
    }),
  );
}
