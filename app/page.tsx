import { CleanerApp } from "@/components/CleanerApp";

export default function Home() {
  return (
    <div className="shell">
      <header className="masthead">
        <div className="masthead__brand">
          <span aria-hidden="true" className="masthead__mark" />
          <h1>Docu Clean</h1>
        </div>
        <p className="masthead__tagline">
          Remove extra spaces, blank lines, and empty pages from Word and PDF files.
        </p>
      </header>

      <CleanerApp />

      <footer className="footer">
        <span>No accounts. No history. No stored files.</span>
        <span>Word .docx and PDF only. Up to 4 MB.</span>
      </footer>
    </div>
  );
}
