import type { CleanReport } from "@/lib/engine/types";
import { formatBytes, totalSpacesRemoved } from "@/lib/format";

interface ReportTableProps {
  report: CleanReport;
}

export function ReportTable({ report }: ReportTableProps) {
  const isPdf = report.format === "pdf";

  const changes = isPdf
    ? [
        { label: "Blank pages removed", value: report.blankPagesRemoved },
        { label: "Pages cropped", value: report.croppedPages },
      ]
    : [
        { label: "Spaces removed", value: totalSpacesRemoved(report) },
        { label: "Empty paragraphs removed", value: report.emptyParagraphsRemoved },
        { label: "Blank lines removed", value: report.blankLinesRemoved },
        { label: "Manual page breaks removed", value: report.pageBreaksRemoved },
      ];

  return (
    <div>
      <table className="report__table">
        <caption className="visually-hidden">Before and after</caption>
        <thead>
          <tr>
            <th scope="col">Measure</th>
            <th scope="col">Before</th>
            <th scope="col">After</th>
          </tr>
        </thead>
        <tbody>
          <tr>
            <th scope="row">File size</th>
            <td>{formatBytes(report.bytesBefore)}</td>
            <td>{formatBytes(report.bytesAfter)}</td>
          </tr>
          {isPdf ? (
            <tr>
              <th scope="row">Pages</th>
              <td>{report.pagesBefore ?? "-"}</td>
              <td>{report.pagesAfter ?? "-"}</td>
            </tr>
          ) : null}
        </tbody>
      </table>

      <dl className="changes">
        {changes.map((change) => (
          <div className="changes__row" key={change.label}>
            <dt>{change.label}</dt>
            <dd>{change.value}</dd>
          </div>
        ))}
      </dl>

      {!isPdf ? (
        <p className="report__note">
          Page counts are left out for Word files because pagination depends on the app that
          opens them.
        </p>
      ) : null}
    </div>
  );
}
