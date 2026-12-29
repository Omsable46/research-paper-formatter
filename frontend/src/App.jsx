import { useState } from "react";
import "./App.css";

const API_BASE = "http://127.0.0.1:8000/api";

function App() {
  const [journalFile, setJournalFile] = useState(null);
  const [manuscriptFile, setManuscriptFile] = useState(null);

  const [jobId, setJobId] = useState(null);
  const [analysis, setAnalysis] = useState(null);
  const [formatResult, setFormatResult] = useState(null);

  const [loading, setLoading] = useState(false);
  const [stage, setStage] = useState("idle");
  const [message, setMessage] = useState("");
  const [error, setError] = useState("");

  const handleAnalyse = async () => {
    if (!journalFile || !manuscriptFile) {
      setError("Please upload both documents first.");
      return;
    }

    setLoading(true);
    setError("");
    setMessage("Uploading documents...");
    setAnalysis(null);
    setFormatResult(null);
    setJobId(null);
    setStage("uploading");

    try {
      const formData = new FormData();

      formData.append("journal_sample", journalFile);
      formData.append("manuscript", manuscriptFile);

      const uploadResponse = await fetch(`${API_BASE}/upload`, {
        method: "POST",
        body: formData,
      });

      const uploadData = await uploadResponse.json();

      if (!uploadResponse.ok) {
        throw new Error(
          uploadData.detail || "Document upload failed."
        );
      }

      const newJobId = uploadData.job_id;
      setJobId(newJobId);
      setMessage("Upload successful. Analysing documents...");
      setStage("analysing");

      const analysisResponse = await fetch(
        `${API_BASE}/jobs/${newJobId}/analyse`,
        { method: "POST" }
      );

      const analysisData = await analysisResponse.json();

      if (!analysisResponse.ok) {
        throw new Error(
          analysisData.detail || "Document analysis failed."
        );
      }

      setAnalysis(analysisData);
      setStage("analysed");
      setMessage("Both documents analysed successfully.");
    } catch (err) {
      setStage("failed");
      setError(err.message || "Something went wrong.");
      setMessage("");
    } finally {
      setLoading(false);
    }
  };

  const handleFormat = async () => {
    if (!jobId) return;

    setLoading(true);
    setError("");
    setMessage("Formatting your manuscript...");
    setStage("formatting");

    try {
      const response = await fetch(
        `${API_BASE}/jobs/${jobId}/format`,
        { method: "POST" }
      );

      const data = await response.json();

      if (!response.ok) {
        throw new Error(
          data.detail || "Document formatting failed."
        );
      }

      setFormatResult(data);
      setStage("formatted");
      setMessage("Formatting and validation completed.");
    } catch (err) {
      setStage("failed");
      setError(err.message || "Formatting failed.");
      setMessage("");
    } finally {
      setLoading(false);
    }
  };

  const formatBytes = (bytes) => {
    if (!bytes) return "0 KB";
    return `${(bytes / 1024 / 1024).toFixed(2)} MB`;
  };

  const manuscript = analysis?.manuscript_analysis;
  const template = analysis?.template_profile;
  const report = formatResult?.formatting_report;

  return (
    <div className="app">
      <header className="navbar">
        <div className="brand">
          <div className="brand-icon">R</div>
          <span>
            Research<span className="brand-light">Format</span>
          </span>
        </div>

        <div className="nav-right">
          <span className="status-dot"></span>
          Local Workspace
        </div>
      </header>

      <main className="container">
        <section className="hero">
          <div className="eyebrow">ACADEMIC DOCUMENT AUTOMATION</div>

          <h1>
            Format your research paper.
            <span> Match your target journal.</span>
          </h1>

          <p>
            Upload a journal sample and your manuscript.
            Analyse their structure, apply journal formatting,
            and validate the generated document.
          </p>
        </section>

        <section className="upload-section">
          <div className="section-heading">
            <div>
              <h2>Start a new formatting job</h2>
              <p>Upload both DOCX documents to get started.</p>
            </div>

            <span className="step-label">STEP 01 / 03</span>
          </div>

          <div className="upload-grid">
            <div className="upload-card">
              <div className="card-top">
                <div className="file-icon">01</div>
                <span className="file-type">DOCX ONLY</span>
              </div>

              <h3>Journal sample</h3>

              <p>
                Upload a published research paper from your
                target journal. We use it as the formatting reference.
              </p>

              <label className="upload-button">
                Choose sample
                <input
                  type="file"
                  accept=".docx"
                  disabled={loading}
                  onChange={(event) => {
                    setJournalFile(event.target.files?.[0] || null);
                    setError("");
                  }}
                />
              </label>

              <div className="file-name">
                {journalFile
                  ? `✓ ${journalFile.name} (${formatBytes(journalFile.size)})`
                  : "No file selected"}
              </div>
            </div>

            <div className="upload-card">
              <div className="card-top">
                <div className="file-icon">02</div>
                <span className="file-type">DOCX ONLY</span>
              </div>

              <h3>Your manuscript</h3>

              <p>
                Upload your original research paper.
                Its research content will be checked during formatting.
              </p>

              <label className="upload-button">
                Choose manuscript
                <input
                  type="file"
                  accept=".docx"
                  disabled={loading}
                  onChange={(event) => {
                    setManuscriptFile(event.target.files?.[0] || null);
                    setError("");
                  }}
                />
              </label>

              <div className="file-name">
                {manuscriptFile
                  ? `✓ ${manuscriptFile.name} (${formatBytes(manuscriptFile.size)})`
                  : "No file selected"}
              </div>
            </div>
          </div>

          <div className="action-area">
            <button
              className="analyse-button"
              onClick={handleAnalyse}
              disabled={loading}
            >
              {loading
                ? "Please wait..."
                : "Upload and analyse →"}
            </button>

            {message && <p className="message">{message}</p>}
            {error && <p className="error-message">{error}</p>}
          </div>
        </section>

        {analysis && (
          <section className="results-section">
            <div className="section-heading">
              <div>
                <h2>Document analysis</h2>
                <p>Analysis completed successfully.</p>
              </div>
              <span className="success-label">ANALYSED</span>
            </div>

            <div className="analysis-grid">
              <div className="analysis-card">
                <h3>Manuscript information</h3>
                <p><strong>Title:</strong> {manuscript?.title || "Not detected"}</p>
                <p><strong>Type:</strong> {manuscript?.document_type || "Not detected"}</p>
                <p><strong>Sections:</strong> {manuscript?.sections?.length ?? 0}</p>
                <p><strong>Tables:</strong> {manuscript?.tables?.length ?? 0}</p>
                <p><strong>References:</strong> {manuscript?.references?.length ?? 0}</p>
              </div>

              <div className="analysis-card">
                <h3>Journal template</h3>
                <p><strong>Page profile:</strong> {template?.page ? "Detected" : "Not available"}</p>
                <p><strong>Paragraph profiles:</strong> {template?.paragraph_profiles?.length ?? 0}</p>
                <p><strong>Role rules:</strong> {template?.role_rules ? Object.keys(template.role_rules).length : 0}</p>
              </div>
            </div>

            <div className="job-information">
              <span>Job ID</span>
              <code>{jobId}</code>
            </div>

            <div className="action-area">
              <button
                className="analyse-button"
                onClick={handleFormat}
                disabled={loading || stage === "formatted"}
              >
                {loading && stage === "formatting"
                  ? "Formatting..."
                  : "Format manuscript →"}
              </button>
            </div>
          </section>
        )}

        {formatResult && (
          <section className="results-section">
            <div className="section-heading">
              <div>
                <h2>Formatting results</h2>
                <p>Your formatted manuscript is ready.</p>
              </div>

              <span className="success-label">COMPLETED</span>
            </div>

            <div className="validation-result">
              <h3>Content preservation</h3>
              <p>
                Validation status:{" "}
                <strong>{report?.overall_validation || "Not available"}</strong>
              </p>
              <p>
                Content integrity:{" "}
                {report?.content_integrity?.status || "Not available"}
              </p>
              <p>
                Document preservation:{" "}
                {report?.document_preservation?.status || "Not available"}
              </p>
            </div>
            {/* Page Balance Analysis */}
            <div className="validation-result">
              <h3>Page Balance Analysis</h3>

              {report?.formatting?.page_balance?.status === "success" ? (
                <>
                  <p>
                    Total pages:{" "}
                    {report.formatting.page_balance.summary.total_pages}
                  </p>

                  <p>
                    Balanced pages:{" "}
                    {report.formatting.page_balance.summary.balanced_pages}
                  </p>

                  <p>
                    Underfilled pages:{" "}
                    {report.formatting.page_balance.summary.underfilled_pages}
                  </p>

                  <p>
                    Pages with large gaps:{" "}
                    {report.formatting.page_balance.summary.pages_with_large_gaps}
                  </p>

                  <p>
                    Empty pages:{" "}
                    {report.formatting.page_balance.summary.empty_pages}
                  </p>

                  <h4>Pages needing review</h4>

                  {report.formatting.page_balance.pages
                    .filter((page) => page.status !== "BALANCED")
                    .map((page) => (
                      <p key={page.page}>
                        Page {page.page}: {page.status} (
                        {Math.round(page.occupancy_ratio * 100)}% occupied)
                        {" - "}
                        {page.recommendation}
                      </p>
                    ))}

                  {report.formatting.page_balance.summary.underfilled_pages === 0 &&
                    report.formatting.page_balance.summary.pages_with_large_gaps === 0 &&
                    report.formatting.page_balance.summary.empty_pages === 0 && (
                      <p>All pages passed the balance analysis.</p>
                    )}
                </>
              ) : (
                <p>
                  Page balance analysis unavailable.
                </p>
              )}
            </div>
            <div className="download-actions">
              <a
                className="download-button"
                href={`${API_BASE}/jobs/${jobId}/download`}
              >
                Download formatted DOCX
              </a>

              <a
                className="download-button secondary"
                href={`${API_BASE}/jobs/${jobId}/preview`}
                target="_blank"
                rel="noreferrer"
              >
                Open PDF preview
              </a>

              <a
                className="download-button secondary"
                href={`${API_BASE}/jobs/${jobId}/report`}
                target="_blank"
                rel="noreferrer"
              >
                View validation report
              </a>
            </div>
          </section>
        )}

        <section className="features">
          <div>
            <span>01</span>
            <h4>Style extraction</h4>
            <p>Identify journal formatting rules.</p>
          </div>

          <div>
            <span>02</span>
            <h4>Smart formatting</h4>
            <p>Apply styles to your manuscript.</p>
          </div>

          <div>
            <span>03</span>
            <h4>Document validation</h4>
            <p>Check content preservation.</p>
          </div>
        </section>
      </main>

      <footer>
        ResearchFormat · Local-first academic formatting platform
      </footer>
    </div>
  );
}

export default App;
