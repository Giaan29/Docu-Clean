"use client";

import { useState, type DragEvent } from "react";
import { AlertCircle, FileText, FileUp } from "lucide-react";
import type { CleanFormat } from "@/lib/engine/types";
import { formatBytes } from "@/lib/format";
import { LIMITS } from "@/lib/limits";
import { Icon } from "./Icon";

interface DropAreaProps {
  file: File | null;
  format: CleanFormat | null;
  disabled: boolean;
  error: string | null;
  onFile: (file: File) => void;
}

const ACCEPT =
  ".docx,.pdf,application/pdf,application/vnd.openxmlformats-officedocument.wordprocessingml.document";

function formatLabel(format: CleanFormat | null): string {
  if (format === "docx") return "Word document";
  if (format === "pdf") return "PDF document";
  return "Document";
}

export function DropArea({ file, format, disabled, error, onFile }: DropAreaProps) {
  const [dragging, setDragging] = useState(false);

  function handleDragOver(event: DragEvent<HTMLLabelElement>) {
    event.preventDefault();
    if (!disabled) setDragging(true);
  }

  function handleDragLeave() {
    setDragging(false);
  }

  function handleDrop(event: DragEvent<HTMLLabelElement>) {
    event.preventDefault();
    setDragging(false);
    if (disabled) return;

    const dropped = event.dataTransfer.files?.[0];
    if (dropped) onFile(dropped);
  }

  return (
    <>
      <label
        className={`dropzone${dragging ? " is-dragging" : ""}${file ? " has-file" : ""}`}
        onDragEnter={handleDragOver}
        onDragLeave={handleDragLeave}
        onDragOver={handleDragOver}
        onDrop={handleDrop}
      >
        <input
          accept={ACCEPT}
          aria-describedby={error ? "file-error" : file ? undefined : "file-hint"}
          aria-invalid={error ? true : undefined}
          className="dropzone__input"
          disabled={disabled}
          onChange={(event) => {
            const selected = event.target.files?.[0];
            if (selected) onFile(selected);
            // Allow choosing the same file again after Clear or a failed check.
            event.target.value = "";
          }}
          type="file"
        />

        {file ? (
          <span className="dropzone__file">
            <Icon className="dropzone__file-icon" icon={FileText} size={20} />
            <span className="dropzone__file-body">
              <span className="dropzone__file-name">{file.name}</span>
              <span className="dropzone__file-meta">
                <span>{formatLabel(format)}</span>
                <span>{formatBytes(file.size)}</span>
              </span>
              <span className="dropzone__replace">Choose a different file</span>
            </span>
          </span>
        ) : (
          <span className="dropzone__empty">
            <Icon className="dropzone__icon" icon={FileUp} size={20} />
            <span className="dropzone__title">Drop a .docx or .pdf here</span>
            <span className="dropzone__hint">or click to choose a file</span>
            <span className="dropzone__limit" id="file-hint">
              Up to {Math.floor(LIMITS.maxFileBytes / (1024 * 1024))} MB
            </span>
          </span>
        )}
      </label>

      {error ? (
        <p className="inline-error" id="file-error" role="alert">
          <Icon icon={AlertCircle} />
          <span>{error}</span>
        </p>
      ) : null}
    </>
  );
}
