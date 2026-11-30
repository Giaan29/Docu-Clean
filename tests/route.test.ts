import { afterEach, describe, expect, it, vi } from "vitest";
import { POST, maxDuration } from "@/app/api/clean/route";
import { DEFAULT_DOCX_OPTIONS, DEFAULT_PDF_OPTIONS } from "@/lib/engine/types";
import { MIME_BY_FORMAT, LIMITS } from "@/lib/limits";
import { resetRateLimit } from "@/lib/rate-limit";
import { fixture } from "./helpers";

const IP = "198.51.100.23";

function formRequest(form: FormData, ip = IP): Request {
  return new Request("http://localhost/api/clean", {
    method: "POST",
    body: form,
    headers: { "x-forwarded-for": ip },
  });
}

function makeForm(file: File, options: unknown = DEFAULT_DOCX_OPTIONS): FormData {
  const form = new FormData();
  form.append("file", file);
  form.append("options", JSON.stringify(options));
  return form;
}

async function jsonError(response: Response): Promise<{ error: string; message: string }> {
  return (await response.json()) as { error: string; message: string };
}

afterEach(() => {
  vi.restoreAllMocks();
  resetRateLimit();
});

describe("POST /api/clean", () => {
  it("keeps the route duration in sync with the shared limits", () => {
    expect(maxDuration).toBe(LIMITS.maxDurationSeconds);
  });

  it("cleans a DOCX and returns the report header", async () => {
    resetRateLimit();
    const bytes = await fixture("double-spaces.docx");
    const file = new File([bytes], "quarterly report.docx", {
      type: MIME_BY_FORMAT.docx,
    });

    const response = await POST(formRequest(makeForm(file)));

    expect(response.status).toBe(200);
    expect(response.headers.get("Content-Type")).toBe(MIME_BY_FORMAT.docx);
    expect(response.headers.get("Cache-Control")).toBe("no-store");

    const disposition = response.headers.get("Content-Disposition");
    expect(disposition).toContain("quarterly report-cleaned.docx");
    expect(disposition).toContain("filename*=UTF-8''");

    const header = response.headers.get("X-Clean-Report");
    expect(header).toBeTruthy();
    const report = JSON.parse(decodeURIComponent(header!)) as {
      format: string;
      changed: boolean;
      spacesCollapsed: number;
    };
    expect(report.format).toBe("docx");
    expect(report.changed).toBe(true);
    expect(report.spacesCollapsed).toBeGreaterThan(0);

    const output = new Uint8Array(await response.arrayBuffer());
    expect(output[0]).toBe(0x50); // PK zip signature
    expect(output[1]).toBe(0x4b);
  });

  it("accepts the OS-provided MIME type used by WPS Office on Linux", async () => {
    resetRateLimit();
    const bytes = await fixture("double-spaces.docx");
    // Fedora/Windows with WPS Office report this type from the system MIME
    // database, which the browser sends verbatim.
    const file = new File([bytes], "report.docx", { type: "application/wps-office.docx" });

    const response = await POST(formRequest(makeForm(file)));

    expect(response.status).toBe(200);
    expect(response.headers.get("Content-Type")).toBe(MIME_BY_FORMAT.docx);
  });

  it("cleans a PDF and returns page counts", async () => {
    resetRateLimit();
    const bytes = await fixture("blank-page.pdf");
    const file = new File([bytes], "scan.pdf", { type: MIME_BY_FORMAT.pdf });

    const response = await POST(formRequest(makeForm(file, DEFAULT_PDF_OPTIONS)));

    expect(response.status).toBe(200);
    const report = JSON.parse(decodeURIComponent(response.headers.get("X-Clean-Report")!)) as {
      format: string;
      pagesBefore: number;
      pagesAfter: number;
      blankPagesRemoved: number;
    };
    expect(report.format).toBe("pdf");
    expect(report.pagesBefore).toBe(3);
    expect(report.pagesAfter).toBe(2);
    expect(report.blankPagesRemoved).toBe(1);
  });

  it("rejects files over the size limit", async () => {
    resetRateLimit();
    const file = new File([new Uint8Array(LIMITS.maxFileBytes + 1)], "large.pdf", {
      type: MIME_BY_FORMAT.pdf,
    });

    const response = await POST(formRequest(makeForm(file)));

    expect(response.status).toBe(413);
    expect((await jsonError(response)).error).toBe("file_too_large");
  });

  it("rejects unsupported extensions", async () => {
    resetRateLimit();
    const file = new File(["hello"], "notes.txt", { type: "text/plain" });

    const response = await POST(formRequest(makeForm(file)));

    expect(response.status).toBe(415);
    expect((await jsonError(response)).error).toBe("unsupported_format");
  });

  it("rejects a text file renamed to .pdf", async () => {
    resetRateLimit();
    const file = new File([await fixture("renamed-txt.pdf")], "fake.pdf", {
      type: MIME_BY_FORMAT.pdf,
    });

    const response = await POST(formRequest(makeForm(file, DEFAULT_PDF_OPTIONS)));

    expect(response.status).toBe(400);
    expect((await jsonError(response)).error).toBe("invalid_file");
  });

  it("rejects encrypted PDFs", async () => {
    resetRateLimit();
    const file = new File([await fixture("encrypted.pdf")], "locked.pdf", {
      type: MIME_BY_FORMAT.pdf,
    });

    const response = await POST(formRequest(makeForm(file, DEFAULT_PDF_OPTIONS)));

    expect(response.status).toBe(422);
    expect((await jsonError(response)).error).toBe("encrypted_file");
  });

  it("rejects invalid options JSON", async () => {
    resetRateLimit();
    const form = new FormData();
    form.append(
      "file",
      new File([await fixture("double-spaces.docx")], "report.docx", {
        type: MIME_BY_FORMAT.docx,
      }),
    );
    form.append("options", "{");

    const response = await POST(formRequest(form));

    expect(response.status).toBe(400);
    expect((await jsonError(response)).error).toBe("invalid_options");
  });

  it("rejects an empty file", async () => {
    resetRateLimit();
    const file = new File([], "empty.docx", { type: MIME_BY_FORMAT.docx });

    const response = await POST(formRequest(makeForm(file)));

    expect(response.status).toBe(400);
    expect((await jsonError(response)).error).toBe("invalid_file");
  });

  it("rejects more than one file", async () => {
    resetRateLimit();
    const form = new FormData();
    form.append("file", new File(["a"], "one.docx", { type: MIME_BY_FORMAT.docx }));
    form.append("file", new File(["b"], "two.docx", { type: MIME_BY_FORMAT.docx }));

    const response = await POST(formRequest(form));

    expect(response.status).toBe(400);
    expect((await jsonError(response)).error).toBe("invalid_file");
  });

  it("rejects a request that is not multipart/form-data", async () => {
    resetRateLimit();
    const request = new Request("http://localhost/api/clean", {
      method: "POST",
      body: JSON.stringify({ file: "nope" }),
      headers: { "content-type": "application/json", "x-forwarded-for": IP },
    });

    const response = await POST(request);

    expect(response.status).toBe(400);
    expect((await jsonError(response)).error).toBe("invalid_file");
  });

  it("rate limits after 10 requests from the same IP", async () => {
    resetRateLimit();
    const ip = "203.0.113.44";

    for (let index = 0; index < LIMITS.rateLimit.maxRequests; index += 1) {
      const response = await POST(formRequest(new FormData(), ip));
      expect(response.status).toBe(400);
    }

    const blocked = await POST(formRequest(new FormData(), ip));
    expect(blocked.status).toBe(429);
    expect((await jsonError(blocked)).error).toBe("rate_limited");
    expect(blocked.headers.get("Retry-After")).toBeTruthy();
  });

  it("never logs the file name or content", async () => {
    resetRateLimit();
    const spy = vi.spyOn(console, "info").mockImplementation(() => undefined);
    const file = new File([await fixture("double-spaces.docx")], "confidential-report.docx", {
      type: MIME_BY_FORMAT.docx,
    });

    const response = await POST(formRequest(makeForm(file)));
    expect(response.status).toBe(200);

    const logged = spy.mock.calls.flat().join(" ");
    expect(logged).toContain('"event":"clean"');
    expect(logged).toContain('"format":"docx"');
    expect(logged).not.toContain("confidential");
    expect(logged).not.toContain("quarterly");
  });
});
