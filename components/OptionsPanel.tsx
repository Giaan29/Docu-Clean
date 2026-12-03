"use client";

import { useId } from "react";
import { Info } from "lucide-react";
import type { CleanFormat, DocxOptions, PdfOptions } from "@/lib/engine/types";
import { Icon } from "./Icon";

interface ToggleProps {
  label: string;
  hint?: string;
  checked: boolean;
  disabled: boolean;
  onChange: (checked: boolean) => void;
}

function Toggle({ label, hint, checked, disabled, onChange }: ToggleProps) {
  const id = useId();
  const hintId = `${id}-hint`;

  return (
    <label className={`option${disabled ? " is-disabled" : ""}`}>
      <span className="option__text">
        <span className="option__label">{label}</span>
        {hint ? (
          <span className="option__hint" id={hintId}>
            {hint}
          </span>
        ) : null}
      </span>
      <input
        aria-describedby={hint ? hintId : undefined}
        checked={checked}
        className="switch__input"
        disabled={disabled}
        onChange={(event) => onChange(event.target.checked)}
        type="checkbox"
      />
      <span aria-hidden="true" className="switch">
        <span className="switch__thumb" />
      </span>
    </label>
  );
}

interface SelectFieldProps {
  label: string;
  hint?: string;
  value: string;
  options: Array<{ value: string; label: string }>;
  disabled: boolean;
  onChange: (value: string) => void;
}

function SelectField({ label, hint, value, options, disabled, onChange }: SelectFieldProps) {
  const id = useId();
  const hintId = `${id}-hint`;

  return (
    <label className={`field${disabled ? " is-disabled" : ""}`}>
      <span className="option__text">
        <span className="option__label">{label}</span>
        {hint ? (
          <span className="option__hint" id={hintId}>
            {hint}
          </span>
        ) : null}
      </span>
      <span className="select-wrap">
        <select
          aria-describedby={hint ? hintId : undefined}
          disabled={disabled}
          onChange={(event) => onChange(event.target.value)}
          value={value}
        >
          {options.map((option) => (
            <option key={option.value} value={option.value}>
              {option.label}
            </option>
          ))}
        </select>
      </span>
    </label>
  );
}

interface OptionsPanelProps {
  format: CleanFormat | null;
  docx: DocxOptions;
  pdf: PdfOptions;
  disabled: boolean;
  onDocxChange: (next: DocxOptions) => void;
  onPdfChange: (next: PdfOptions) => void;
}

export function OptionsPanel({
  format,
  docx,
  pdf,
  disabled,
  onDocxChange,
  onPdfChange,
}: OptionsPanelProps) {
  if (!format) {
    return (
      <p className="options-placeholder">
        Cleanup options appear after you choose a .docx or .pdf file.
      </p>
    );
  }

  if (format === "docx") {
    return (
      <div className="options">
        <Toggle
          checked={docx.collapseSpaces}
          disabled={disabled}
          hint="Two or more spaces in a run become one."
          label="Collapse repeated spaces"
          onChange={(checked) => onDocxChange({ ...docx, collapseSpaces: checked })}
        />
        <Toggle
          checked={docx.trimParagraphEdges}
          disabled={disabled}
          hint="Remove leading and trailing spaces in each paragraph."
          label="Trim paragraph edges"
          onChange={(checked) => onDocxChange({ ...docx, trimParagraphEdges: checked })}
        />
        <Toggle
          checked={docx.removeEmptyParagraphs}
          disabled={disabled}
          hint="Also removes blank lines made with line breaks. Keeps drawings, fields, bookmarks, and section breaks."
          label="Remove empty paragraphs and blank lines"
          onChange={(checked) => onDocxChange({ ...docx, removeEmptyParagraphs: checked })}
        />
        <SelectField
          disabled={disabled || docx.removeEmptyParagraphs}
          hint={
            docx.removeEmptyParagraphs
              ? "All empty paragraphs are removed while this is on."
              : "Keep at most this many blank paragraphs in a row."
          }
          label="Limit consecutive blank lines"
          onChange={(value) =>
            onDocxChange({
              ...docx,
              maxConsecutiveBlankLines: Number(value) as 0 | 1 | 2,
            })
          }
          options={[
            { value: "0", label: "0" },
            { value: "1", label: "1" },
            { value: "2", label: "2" },
          ]}
          value={String(docx.maxConsecutiveBlankLines)}
        />
        <Toggle
          checked={docx.removeManualPageBreaks}
          disabled={disabled}
          hint="Delete manual page breaks and page-break-before settings."
          label="Remove manual page breaks"
          onChange={(checked) => onDocxChange({ ...docx, removeManualPageBreaks: checked })}
        />
        <Toggle
          checked={docx.removeTrailingBlankContent}
          disabled={disabled}
          hint="Strip empty paragraphs that push content onto an extra last page."
          label="Remove trailing blank content"
          onChange={(checked) => onDocxChange({ ...docx, removeTrailingBlankContent: checked })}
        />
      </div>
    );
  }

  return (
    <div className="options">
      <Toggle
        checked={pdf.removeBlankPages}
        disabled={disabled}
        hint="Pages that look empty, including scanned blanks and page-number-only pages."
        label="Remove blank pages"
        onChange={(checked) => onPdfChange({ ...pdf, removeBlankPages: checked })}
      />
      <Toggle
        checked={pdf.cropWhitespace}
        disabled={disabled}
        hint="Tighten the page box around the content."
        label="Crop outer whitespace"
        onChange={(checked) => onPdfChange({ ...pdf, cropWhitespace: checked })}
      />
      <Toggle
        checked={pdf.uniformCrop}
        disabled={disabled || !pdf.cropWhitespace}
        hint="Use the largest content box across all pages."
        label="Uniform crop"
        onChange={(checked) => onPdfChange({ ...pdf, uniformCrop: checked })}
      />
      <SelectField
        disabled={disabled || !pdf.cropWhitespace}
        hint="Space kept around the content."
        label="Crop padding"
        onChange={(value) => onPdfChange({ ...pdf, cropPadding: Number(value) })}
        options={[
          { value: "0", label: "0 pt" },
          { value: "9", label: "9 pt" },
          { value: "18", label: "18 pt" },
          { value: "36", label: "36 pt" },
          { value: "54", label: "54 pt" },
        ]}
        value={String(pdf.cropPadding)}
      />
      <p className="note">
        <Icon icon={Info} />
        <span>
          PDF pages are fixed layout, so only blank pages and outer margins are cleaned. Spaces
          between words are left as they are.
        </span>
      </p>
    </div>
  );
}
