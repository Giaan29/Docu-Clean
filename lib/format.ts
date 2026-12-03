import type { CleanReport } from "./engine/types";

/** Human-readable byte size using binary units, e.g. "1.8 MB". */
export function formatBytes(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes < 0) return "0 B";
  if (bytes < 1024) return `${bytes} B`;

  const units = ["KB", "MB", "GB"];
  let value = bytes / 1024;
  let unitIndex = 0;

  while (value >= 1024 && unitIndex < units.length - 1) {
    value /= 1024;
    unitIndex += 1;
  }

  const decimals = value >= 100 ? 0 : value >= 10 ? 1 : 2;
  return `${value.toFixed(decimals)} ${units[unitIndex]}`;
}

export function totalSpacesRemoved(report: CleanReport): number {
  return report.spacesCollapsed + report.spacesTrimmed;
}

export function totalChanges(report: CleanReport): number {
  return (
    totalSpacesRemoved(report) +
    report.emptyParagraphsRemoved +
    report.blankLinesRemoved +
    report.pageBreaksRemoved +
    report.blankPagesRemoved +
    report.croppedPages
  );
}
