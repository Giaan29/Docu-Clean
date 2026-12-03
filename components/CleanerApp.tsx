"use client";

import { useEffect, useState } from "react";
import { AlertCircle, Check, Download, Eraser, FileText, Loader2 } from "lucide-react";
import {
  DEFAULT_DOCX_OPTIONS,
  DEFAULT_PDF_OPTIONS,
  type CleanFormat,
  type CleanReport,
  type DocxOptions,
  type PdfOptions,
} from "@/lib/engine/types";
import { cleanedFilename, filenameFromContentDisposition, formatFromFilename, isDocm } from "@/lib/filename";
import { formatBytes } from "@/lib/format";
import { LIMITS } from "@/lib/limits";
import { DropArea } from "./DropArea";
import { Icon } from "./Icon";
import { OptionsPanel } from "./OptionsPanel";
import { ReportTable } from "./ReportTable";

type Status = "idle" | "ready" | "processing" | "done";

interface ResultState {
  url: string;
  filename: string;
}

const PDF_MAGIC = [0x25, 0x50, 0x44, 0x46, 0x2d]; // %PDF-
const ZIP_MAGIC = [0x50, 0x4b]; // PK

function startsWith(bytes: Uint8Array, prefix: readonly number[]): boolean {
  if (bytes.length < prefix.length) return false;
  return prefix.every((byte, index) => bytes[index] === byte);
}

function maxFileLabel(): string {
  return `${Math.floor(LIMITS.maxFileBytes / (1024 * 1024))} MB`;
}

function errorMessageForStatus(status: number): string {
  switch (status) {
    case 413:
      return `That file is larger than ${maxFileLabel()}.`;
    case 415:
      return "Only .docx and .pdf files are supported.";
    case 422:
      return "That file is password-protected. Remove the password and try again.";
    case 429:
      return "Too many requests. Try again in a few minutes.";
    default:
      return "The file could not be cleaned. Try again.";
  }
}

function alreadyCleanMessage(
  format: CleanFormat,
  docxOptions: DocxOptions,
  pdfOptions: PdfOptions,
  report: CleanReport,
): string {
  if (report.analysisSkipped) {
    return "This PDF could not be fully analyzed. Only pages with no visible content could be checked, so page margins were left untouched.";
  }

  if (format === "docx") {
    const checks: string[] = [];
    if (docxOptions.collapseSpaces || docxOptions.trimParagraphEdges) checks.push("repeated spaces");
    if (docxOptions.removeEmptyParagraphs) checks.push("empty paragraphs");
    if (docxOptions.removeEmptyParagraphs || docxOptions.removeTrailingBlankContent) {
      checks.push("blank lines");
    }
    if (docxOptions.removeManualPageBreaks) checks.push("manual page breaks");
    if (docxOptions.removeTrailingBlankContent) checks.push("trailing blank content");
    return checks.length > 0
      ? `No ${checks.join(", ").replace(/, ([^,]*)$/, " or $1")} were found.`
      : "No changes were requested.";
  }

  if (pdfOptions.removeBlankPages && pdfOptions.cropWhitespace) {
    return "No blank pages or extra outer margins were found.";
  }
  if (pdfOptions.removeBlankPages) {
    return "No blank pages were found.";
  }
  if (pdfOptions.cropWhitespace) {
    return "The page margins are already tight.";
  }
  return "No changes were requested.";
}

export function CleanerApp() {
  const [file, setFile] = useState<File | null>(null);
  const [format, setFormat] = useState<CleanFormat | null>(null);
  const [status, setStatus] = useState<Status>("idle");
  const [docxOptions, setDocxOptions] = useState<DocxOptions>(DEFAULT_DOCX_OPTIONS);
  const [pdfOptions, setPdfOptions] = useState<PdfOptions>(DEFAULT_PDF_OPTIONS);
  const [report, setReport] = useState<CleanReport | null>(null);
  const [result, setResult] = useState<ResultState | null>(null);
  const [fileError, setFileError] = useState<string | null>(null);
  const [processError, setProcessError] = useState<string | null>(null);

  // Revoke the download URL when it is replaced, cleared, or unmounted.
  useEffect(() => {
    if (!result) return;
    return () => URL.revokeObjectURL(result.url);
  }, [result]);

  function invalidateResult() {
    setProcessError(null);
    if (status === "done" || report) {
      setReport(null);
      setResult(null);
      setStatus(file ? "ready" : "idle");
    }
  }

  function handleDocxChange(next: DocxOptions) {
    setDocxOptions(next);
    invalidateResult();
  }

  function handlePdfChange(next: PdfOptions) {
    setPdfOptions(next);
    invalidateResult();
  }

  /** Drop the current selection so a rejected file never leaves a stale one behind. */
  function rejectFile(message: string) {
    setFile(null);
    setFormat(null);
    setStatus("idle");
    setReport(null);
    setResult(null);
    setProcessError(null);
    setFileError(message);
  }

  async function handleFile(selected: File) {
    setFileError(null);
    setProcessError(null);

    if (isDocm(selected.name)) {
      rejectFile("Macro-enabled Word documents (.docm) are not supported.");
      return;
    }

    const nextFormat = formatFromFilename(selected.name);
    if (!nextFormat) {
      rejectFile("Only .docx and .pdf files are supported.");
      return;
    }

    if (selected.size === 0) {
      rejectFile("That file is empty.");
      return;
    }

    if (selected.size > LIMITS.maxFileBytes) {
      rejectFile(`Files must be ${maxFileLabel()} or smaller.`);
      return;
    }

    let head: Uint8Array;
    try {
      head = new Uint8Array(await selected.slice(0, 8).arrayBuffer());
    } catch {
      rejectFile("That file could not be read.");
      return;
    }

    if (nextFormat === "pdf" && !startsWith(head, PDF_MAGIC)) {
      rejectFile("This file is not a valid PDF.");
      return;
    }
    if (nextFormat === "docx" && !startsWith(head, ZIP_MAGIC)) {
      rejectFile("This file is not a valid .docx document.");
      return;
    }

    setReport(null);
    setResult(null);
    setStatus("ready");
    setFile(selected);
    setFormat(nextFormat);
  }

  async function handleClean() {
    if (!file || !format || status === "processing") return;

    setStatus("processing");
    setProcessError(null);
    setReport(null);
    setResult(null);

    const form = new FormData();
    form.append("file", file, file.name);
    form.append("options", JSON.stringify(format === "docx" ? docxOptions : pdfOptions));

    try {
      const response = await fetch("/api/clean", { method: "POST", body: form });

      if (!response.ok) {
        const payload = (await response.json().catch(() => null)) as { message?: string } | null;
        setProcessError(payload?.message ?? errorMessageForStatus(response.status));
        setStatus("ready");
        return;
      }

      const header = response.headers.get("X-Clean-Report");
      let nextReport: CleanReport | null = null;

      if (header) {
        try {
          nextReport = JSON.parse(decodeURIComponent(header)) as CleanReport;
        } catch {
          nextReport = null;
        }
      }

      if (!nextReport) {
        await response.body?.cancel();
        setProcessError("The server returned an unreadable report. Try again.");
        setStatus("ready");
        return;
      }

      // Read the body even when nothing changed: the server always returns the
      // document, and the user should be able to save it either way.
      const blob = await response.blob();
      const filename =
        filenameFromContentDisposition(response.headers.get("Content-Disposition")) ??
        cleanedFilename(file.name, format);
      setResult({ url: URL.createObjectURL(blob), filename });

      setReport(nextReport);
      setStatus("done");
    } catch {
      setProcessError("The connection was lost. Try again.");
      setStatus("ready");
    }
  }

  function handleClear() {
    setFile(null);
    setFormat(null);
    setStatus("idle");
    setReport(null);
    setResult(null);
    setFileError(null);
    setProcessError(null);
  }

  function renderReport() {
    if (status === "processing" && file) {
      return <ProcessingState file={file} />;
    }

    if (processError) {
      return (
        <ErrorState
          message={processError}
          onClear={handleClear}
          onRetry={file ? handleClean : undefined}
        />
      );
    }

    if (status === "done" && report && file && format) {
      if (!report.changed) {
        return (
          <AlreadyCleanState
            file={file}
            message={alreadyCleanMessage(format, docxOptions, pdfOptions, report)}
            onClear={handleClear}
            result={result}
            title={report.analysisSkipped ? "Could not fully analyze this PDF" : "Already clean"}
          />
        );
      }

      if (result) {
        return (
          <ResultView
            file={file}
            format={format}
            onClear={handleClear}
            report={report}
            result={result}
          />
        );
      }
    }

    return <EmptyReport hasFile={Boolean(file)} />;
  }

  return (
    <main className="workspace">
      <section className="input-column" aria-labelledby="file-heading">
        <div className="section-head">
          <span className="section-head__index">01</span>
          <h2 id="file-heading">File</h2>
        </div>

        <DropArea
          disabled={status === "processing"}
          error={fileError}
          file={file}
          format={format}
          onFile={handleFile}
        />

        <p className="policy">Files are processed in memory and are not saved.</p>

        <div className="section-head">
          <span className="section-head__index">02</span>
          <h2 id="options-heading">Cleanup</h2>
        </div>

        <div aria-labelledby="options-heading">
          <OptionsPanel
            disabled={status === "processing"}
            docx={docxOptions}
            format={format}
            onDocxChange={handleDocxChange}
            onPdfChange={handlePdfChange}
            pdf={pdfOptions}
          />
        </div>

        <button
          className="button button--primary button--full"
          disabled={!file || status === "processing"}
          onClick={handleClean}
          type="button"
        >
          <Icon icon={Eraser} size={20} />
          {status === "processing" ? "Cleaning" : "Clean file"}
        </button>
      </section>

      <section
        aria-busy={status === "processing"}
        aria-labelledby="report-heading"
        aria-live="polite"
        className="report-column"
      >
        <div className="section-head">
          <span className="section-head__index">03</span>
          <h2 id="report-heading">Report</h2>
        </div>
        {renderReport()}
      </section>
    </main>
  );
}

function EmptyReport({ hasFile }: { hasFile: boolean }) {
  return (
    <div className="report-empty">
      <Icon className="report-empty__icon" icon={FileText} size={20} />
      <h3>{hasFile ? "Ready to clean" : "No file yet"}</h3>
      <p>
        {hasFile
          ? "Press Clean file to see the before and after report."
          : "Choose a document to see what changes before you download it."}
      </p>
      <div aria-hidden="true" className="report-ghost">
        {[0, 1, 2].map((row) => (
          <div className="report-ghost__row" key={row}>
            <span className="report-ghost__bar" />
            <span className="report-ghost__bar report-ghost__bar--short" />
            <span className="report-ghost__bar report-ghost__bar--short" />
          </div>
        ))}
      </div>
    </div>
  );
}

function ProcessingState({ file }: { file: File }) {
  return (
    <div className="state">
      <Icon className="state__icon" icon={Loader2} size={20} />
      <h3>Cleaning {file.name}</h3>
      <p className="state__meta">{formatBytes(file.size)}</p>
      <div aria-label="Cleaning file" className="progress" role="progressbar">
        <span />
      </div>
      <p>This usually takes a few seconds.</p>
    </div>
  );
}

interface AlreadyCleanStateProps {
  file: File;
  message: string;
  onClear: () => void;
  result: ResultState | null;
  title: string;
}

function AlreadyCleanState({ file, message, onClear, result, title }: AlreadyCleanStateProps) {
  return (
    <div className="state state--clean">
      <Icon className="state__icon" icon={Check} size={20} />
      <h3>{title}</h3>
      <p>{message}</p>
      <p className="state__meta">
        {file.name} / {formatBytes(file.size)}
      </p>
      <div className="result__actions">
        {result ? (
          <a
            className="button button--primary"
            download={result.filename}
            href={result.url}
          >
            <Icon icon={Download} size={20} />
            Download file
          </a>
        ) : null}
        <button className="button button--ghost" onClick={onClear} type="button">
          Clear
        </button>
      </div>
    </div>
  );
}

interface ErrorStateProps {
  message: string;
  onClear: () => void;
  onRetry?: () => void;
}

function ErrorState({ message, onClear, onRetry }: ErrorStateProps) {
  return (
    <div className="state state--error" role="alert">
      <Icon className="state__icon" icon={AlertCircle} size={20} />
      <h3>Could not clean this file</h3>
      <p>{message}</p>
      <div className="result__actions">
        {onRetry ? (
          <button className="button button--primary" onClick={onRetry} type="button">
            Try again
          </button>
        ) : null}
        <button className="button button--ghost" onClick={onClear} type="button">
          Clear
        </button>
      </div>
    </div>
  );
}

interface ResultViewProps {
  file: File;
  format: CleanFormat;
  report: CleanReport;
  result: ResultState;
  onClear: () => void;
}

function ResultView({ file, format, report, result, onClear }: ResultViewProps) {
  return (
    <div className="result">
      <div className="result__head">
        <div>
          <p className="result__eyebrow">Cleaned file</p>
          <h3 className="result__name">{file.name}</h3>
        </div>
        <span className="result__format">{format}</span>
      </div>

      <ReportTable report={report} />

      {report.analysisSkipped ? (
        <p className="report__note">
          This PDF could not be fully analyzed. Only pages with no visible content were
          removed; page margins were left untouched.
        </p>
      ) : null}

      <div className="result__actions">
        <a
          className="button button--primary"
          download={result.filename}
          href={result.url}
        >
          <Icon icon={Download} size={20} />
          Download cleaned file
        </a>
        <button className="button button--ghost" onClick={onClear} type="button">
          Clear
        </button>
      </div>

      <p className="report__note">Saves as {result.filename}</p>
    </div>
  );
}
