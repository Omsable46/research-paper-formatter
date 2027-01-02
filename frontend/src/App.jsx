
import { useEffect, useState } from "react";
import "./App.css";
import { backendFetch, backendLink, getBackendBase } from "./backendClient.js";

function StatusBadge({ status }) {
  const value = String(status || "UNKNOWN").toUpperCase();

  const className = ["PASSED", "SUCCESS", "BALANCED"].includes(value)
    ? "status-passed"
    : ["FAILED", "ERROR"].includes(value)
      ? "status-failed"
      : ["PARTIAL", "WARNING"].includes(value)
        ? "status-warning"
        : "status-unknown";

  return <span className={`status-badge ${className}`}>{value}</span>;
}

function Workflow({ stage }) {
  const steps = [
    { id: "uploading", label: "Upload" },
    { id: "analysing", label: "Analyse" },
    { id: "formatting", label: "Format" },
    { id: "formatted", label: "Validate" },
  ];

  const order = {
    idle: 0,
    uploading: 0,
    analysing: 1,
    analysed: 2,
    formatting: 2,
    formatted: 3,
    failed: -1,
  };

  const current = order[stage] ?? 0;

  return (
    <div className="workflow">
      {steps.map((step, index) => (
        <div
          className={`workflow-step ${
            index <= current ? "workflow-active" : ""
          }`}
          key={step.id}
        >
          <span className="workflow-number">
            {index < current ? "✓" : `0${index + 1}`}
          </span>
          <span>{step.label}</span>
        </div>
      ))}
    </div>
  );
}

function App() {
  const [apiBase, setApiBase] = useState("/api");
  const [downloadLinks, setDownloadLinks] = useState(null);
  const [journalFile, setJournalFile] = useState(null);
  const [manuscriptFile, setManuscriptFile] = useState(null);

  const [jobId, setJobId] = useState(null);
  const [analysis, setAnalysis] = useState(null);
  const [formatResult, setFormatResult] = useState(null);

  const [loading, setLoading] = useState(false);
  const [stage, setStage] = useState("idle");
  const [message, setMessage] = useState("");
  const [error, setError] = useState("");

  useEffect(() => {
    getBackendBase().then(setApiBase).catch((err) => {
      setError(`Could not connect to the local backend: ${err.message}`);
    });
  }, []);

  useEffect(() => {
    if (!jobId || stage !== "formatted") return;
    Promise.all([
      backendLink(`/jobs/${jobId}/download`),
      backendLink(`/jobs/${jobId}/preview`),
      backendLink(`/jobs/${jobId}/report`),
    ]).then(([download, preview, report]) => {
      setDownloadLinks({ download, preview, report });
    });
  }, [jobId, stage]);

  const clearJobResults = () => {
    setJobId(null);
    setAnalysis(null);
    setFormatResult(null);
    setDownloadLinks(null);
    setStage("idle");
    setMessage("");
    setError("");
  };

  const formatBytes = (bytes) => {
    if (!bytes) return "0 KB";
    return `${(bytes / 1024 / 1024).toFixed(2)} MB`;
  };

  const getErrorMessage = (detail, fallback) => {
    if (typeof detail === "string") return detail;
    if (Array.isArray(detail)) {
      return detail.map((item) => item.msg || "Invalid input").join("; ");
    }
    return fallback;
  };

  const handleAnalyse = async () => {
    if (!journalFile || !manuscriptFile) {
      setError("Please select both DOCX documents first.");
      return;
    }

    if (
      !journalFile.name.toLowerCase().endsWith(".docx") ||
      !manuscriptFile.name.toLowerCase().endsWith(".docx")
    ) {
      setError("Both files must be DOCX documents.");
      return;
    }

    setLoading(true);
    setError("");
    setMessage("Uploading your documents...");
    setAnalysis(null);
    setFormatResult(null);
    setJobId(null);
    setStage("uploading");

    try {
      const formData = new FormData();
      formData.append("journal_sample", journalFile);
      formData.append("manuscript", manuscriptFile);

      const uploadResponse = await backendFetch("/upload", {
        method: "POST",
        body: formData,
      });

      const uploadData = await uploadResponse.json();

      if (!uploadResponse.ok) {
        throw new Error(
          getErrorMessage(uploadData.detail, "Document upload failed.")
        );
      }

      const newJobId = uploadData.job_id;

      if (!newJobId) {
        throw new Error("The server did not return a job ID.");
      }

      setJobId(newJobId);
      setStage("analysing");
      setMessage("Upload complete. Analysing both documents...");

      const analysisResponse = await backendFetch(
        `/jobs/${newJobId}/analyse`,
        { method: "POST" },
      );

      const analysisData = await analysisResponse.json();

      if (!analysisResponse.ok) {
        throw new Error(
          getErrorMessage(analysisData.detail, "Document analysis failed.")
        );
      }

      setAnalysis(analysisData);
      setStage("analysed");
      setMessage("Document analysis completed successfully.");
    } catch (err) {
      setStage("failed");
      setError(err.message || "Something went wrong.");
      setMessage("");
    } finally {
      setLoading(false);
    }
  };

  const handleFormat = async () => {
    if (!jobId) {
      setError("No active formatting job was found.");
      return;
    }

    setLoading(true);
    setError("");
    setMessage("Applying journal formatting and validating the result...");
    setStage("formatting");

    try {
      const response = await backendFetch(`/jobs/${jobId}/format`, {
        method: "POST",
      });

      const data = await response.json();

      if (!response.ok) {
        throw new Error(
          getErrorMessage(data.detail, "Document formatting failed.")
        );
      }

      setFormatResult(data);
      setStage("formatted");
      setMessage(data.message || "Formatting process completed.");
    } catch (err) {
      setStage("failed");
      setError(err.message || "Formatting failed.");
      setMessage("");
    } finally {
      setLoading(false);
    }
  };

  const manuscript = analysis?.manuscript_analysis;
  const template = analysis?.template_profile;
  const report = formatResult?.formatting_report;
  const validation = formatResult?.validation_report || report?.validation_report;
  const warnings = validation?.warnings || report?.warnings || [];
  const missingSections = validation?.missing_sections || [];

  const pageBalance = report?.formatting?.page_balance;
  const pageSummary = pageBalance?.summary;

  const complianceStatus =
    validation?.formatting_compliance?.status ||
    validation?.compliance?.status ||
    "UNKNOWN";
  const overallStatus =
    validation?.overall_status ||
    formatResult?.overall_validation_status ||
    "UNKNOWN";

  return (
    <div className="app">
      <header className="navbar">
        <a className="brand" href="/" aria-label="ResearchFormat home">
          <span className="brand-icon">R</span>
          <span>
            Research<span className="brand-light">Format</span>
          </span>
        </a>

        <div className="nav-right">
          <span className="status-dot" />
          Local workspace
        </div>
      </header>

      <main className="container">
        <section className="hero">
          <div className="eyebrow">ACADEMIC DOCUMENT AUTOMATION</div>

          <h1>
            Research paper formatting,
            <span> made more manageable.</span>
          </h1>

          <p>
            Analyse a journal's formatting, apply its layout to your
            manuscript, and inspect the generated document with validation
            reports.
          </p>

          <div className="hero-note">
            <span>✓</span> Local-first processing
            <span>✓</span> Editable DOCX output
            <span>✓</span> Content preservation checks
          </div>
        </section>

        <section className="workspace-section">
          <div className="section-heading">
            <div>
              <span className="section-kicker">YOUR WORKSPACE</span>
              <h2>Start a formatting job</h2>
              <p>Provide a journal reference and your manuscript.</p>
            </div>
            <span className="step-label">STEP 01 / 03</span>
          </div>

          <Workflow stage={stage} />

          <div className="upload-grid">
            <div className="upload-card">
              <div className="card-top">
                <div className="file-icon">01</div>
                <span className="file-type">DOCX</span>
              </div>

              <h3>Journal sample</h3>
              <p>
                A published paper from your target journal. This document
                provides the formatting reference.
              </p>

              <label className="upload-button">
                <span>↑</span> Choose journal sample
                <input
                  type="file"
                  accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                  disabled={loading}
                  onChange={(event) => {
                    setJournalFile(event.target.files?.[0] || null);
                    clearJobResults();
                  }}
                />
              </label>

              <div className="file-name">
                {journalFile ? (
                  <>
                    <strong>✓ {journalFile.name}</strong>
                    <span>{formatBytes(journalFile.size)}</span>
                  </>
                ) : (
                  "No document selected"
                )}
              </div>
            </div>

            <div className="upload-card">
              <div className="card-top">
                <div className="file-icon">02</div>
                <span className="file-type">DOCX</span>
              </div>

              <h3>Your manuscript</h3>
              <p>
                Your original research paper. Its content and document
                objects will be checked after formatting.
              </p>

              <label className="upload-button">
                <span>↑</span> Choose manuscript
                <input
                  type="file"
                  accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                  disabled={loading}
                  onChange={(event) => {
                    setManuscriptFile(event.target.files?.[0] || null);
                    clearJobResults();
                  }}
                />
              </label>

              <div className="file-name">
                {manuscriptFile ? (
                  <>
                    <strong>✓ {manuscriptFile.name}</strong>
                    <span>{formatBytes(manuscriptFile.size)}</span>
                  </>
                ) : (
                  "No document selected"
                )}
              </div>
            </div>
          </div>

          <div className="action-area">
            <button
              className="primary-button"
              onClick={handleAnalyse}
              disabled={loading}
            >
              {loading && stage === "uploading"
                ? "Uploading..."
                : loading && stage === "analysing"
                  ? "Analysing..."
                  : "Upload and analyse →"}
            </button>

            {message && <p className="message">{message}</p>}
            {error && (
              <div className="error-message" role="alert">
                <strong>Process error</strong>
                <p>{error}</p>
              </div>
            )}
          </div>
        </section>

        {analysis && (
          <section className="results-section">
            <div className="section-heading">
              <div>
                <span className="section-kicker">ANALYSIS RESULTS</span>
                <h2>Document analysis</h2>
                <p>Review the information detected by the analyser.</p>
              </div>
              <StatusBadge status={analysis?.job_status || "UNKNOWN"} />
            </div>

            <div className="analysis-grid">
              <div className="analysis-card">
                <span className="card-overline">YOUR DOCUMENT</span>
                <h3>Manuscript information</h3>

                <div className="detail-row">
                  <span>Title</span>
                  <strong>{manuscript?.title || "Not detected"}</strong>
                </div>
                <div className="detail-row">
                  <span>Document type</span>
                  <strong>
                    {manuscript?.document_type || "Not detected"}
                  </strong>
                </div>
                <div className="detail-row">
                  <span>Sections detected</span>
                  <strong>{manuscript?.sections?.length ?? 0}</strong>
                </div>
                <div className="detail-row">
                  <span>Tables detected</span>
                  <strong>{manuscript?.tables?.length ?? 0}</strong>
                </div>
                <div className="detail-row">
                  <span>Figures detected</span>
                  <strong>{manuscript?.statistics?.figure_count ?? 0}</strong>
                </div>
                <div className="detail-row">
                  <span>Equations detected</span>
                  <strong>{manuscript?.statistics?.equation_count ?? 0}</strong>
                </div>
                <div className="detail-row">
                  <span>Captions detected</span>
                  <strong>{manuscript?.captions?.length ?? 0}</strong>
                </div>
                <div className="detail-row">
                  <span>References detected</span>
                  <strong>{manuscript?.references?.length ?? 0}</strong>
                </div>
                <div className="detail-row">
                  <span>Author and affiliation candidates</span>
                  <strong>
                    {manuscript?.author_information_candidates?.length ?? 0}
                  </strong>
                </div>
              </div>

              <div className="analysis-card">
                <span className="card-overline">REFERENCE DOCUMENT</span>
                <h3>Journal template</h3>

                <div className="detail-row">
                  <span>Page profile</span>
                  <strong>{template?.page ? "Detected" : "Not available"}</strong>
                </div>
                <div className="detail-row">
                  <span>Paragraph profiles</span>
                  <strong>{template?.paragraph_profiles?.length ?? 0}</strong>
                </div>
                <div className="detail-row">
                  <span>Role rules</span>
                  <strong>
                    {template?.role_rules
                      ? Object.keys(template.role_rules).length
                      : 0}
                  </strong>
                </div>
                <div className="detail-row">
                  <span>Template sections</span>
                  <strong>{template?.page?.sections?.length ?? 0}</strong>
                </div>
                <div className="detail-row">
                  <span>Native equations</span>
                  <strong>
                    {template?.deep_inspection?.summary?.equation_count ?? 0}
                  </strong>
                </div>
              </div>
            </div>

            <div className="job-information">
              <span>Formatting job ID</span>
              <code>{jobId}</code>
            </div>

            <div className="action-area">
              <button
                className="primary-button"
                onClick={handleFormat}
                disabled={loading || stage === "formatted"}
              >
                {loading ? "Formatting manuscript..." : "Format manuscript →"}
              </button>
            </div>
          </section>
        )}

        {formatResult && (
          <section className="results-section">
            <div className="section-heading">
              <div>
                <span className="section-kicker">PROCESS COMPLETE</span>
                <h2>Formatting results</h2>
                <p>
                  The document was generated. Review its validation status
                  before submission.
                </p>
              </div>
              <StatusBadge status={overallStatus} />
            </div>

            <div className="validation-grid">
              <div className="validation-card">
                <span>Content integrity</span>
                <StatusBadge
                  status={report?.content_integrity?.status || "UNKNOWN"}
                />
              </div>
              <div className="validation-card">
                <span>Document preservation</span>
                <StatusBadge
                  status={report?.document_preservation?.status || "UNKNOWN"}
                />
              </div>
              <div className="validation-card">
                <span>Formatting compliance</span>
                <StatusBadge status={complianceStatus} />
              </div>
            </div>

            <div className="validation-result">
              <h3>Validation summary</h3>
              <p>
                Overall validation:{" "}
                <strong>
                  {overallStatus}
                </strong>
              </p>
              <p>
                Content preservation:{" "}
                {report?.overall_validation || "Not available"}
              </p>
              <p>
                {formatResult.message || "Formatting process completed."}
              </p>
            </div>

            {warnings.length > 0 && (
              <div className="warning-panel">
                <h3>Items requiring attention</h3>
                <p>
                  These warnings should be reviewed before using the formatted
                  manuscript.
                </p>
                <ul>
                  {warnings.map((warning, index) => (
                    <li key={index}>
                      {typeof warning === "string"
                        ? warning
                        : warning.message || JSON.stringify(warning)}
                    </li>
                  ))}
                </ul>
              </div>
            )}

            {missingSections.length > 0 && (
              <div className="warning-panel">
                <h3>Sections for author review</h3>
                <p>
                  These headings were recognizable in the publisher sample
                  but were not detected in the manuscript. The formatter did
                  not create section content.
                </p>
                <ul>
                  {missingSections.map((section) => (
                    <li key={section.section_type}>
                      {section.template_heading || section.section_type}
                    </li>
                  ))}
                </ul>
              </div>
            )}

            {pageSummary && (
              <div className="validation-result">
                <h3>Page balance analysis</h3>
                <div className="page-stats">
                  <div>
                    <strong>{pageSummary.total_pages ?? 0}</strong>
                    <span>Total pages</span>
                  </div>
                  <div>
                    <strong>{pageSummary.balanced_pages ?? 0}</strong>
                    <span>Balanced</span>
                  </div>
                  <div>
                    <strong>{pageSummary.underfilled_pages ?? 0}</strong>
                    <span>Underfilled</span>
                  </div>
                  <div>
                    <strong>{pageSummary.pages_with_large_gaps ?? 0}</strong>
                    <span>Large gaps</span>
                  </div>
                  <div>
                    <strong>{pageSummary.empty_pages ?? 0}</strong>
                    <span>Empty pages</span>
                  </div>
                </div>
              </div>
            )}

            <div className="download-panel">
              <div>
                <span className="section-kicker">YOUR OUTPUT</span>
                <h3>Formatted manuscript</h3>
                <p>
                  Download the editable document or inspect the PDF preview
                  and validation report.
                </p>
              </div>

              <div className="download-actions">
                <a
                  className="primary-button download-button"
                  href={
                    downloadLinks?.download ||
                    `${apiBase}/jobs/${jobId}/download`
                  }
                >
                  ↓ Download DOCX
                </a>

                <a
                  className="secondary-button"
                  href={
                    downloadLinks?.preview ||
                    `${apiBase}/jobs/${jobId}/preview`
                  }
                  target="_blank"
                  rel="noreferrer"
                >
                  Open PDF preview ↗
                </a>

                <a
                  className="secondary-button"
                  href={
                    downloadLinks?.report ||
                    `${apiBase}/jobs/${jobId}/report`
                  }
                  target="_blank"
                  rel="noreferrer"
                >
                  View validation report ↗
                </a>
              </div>
            </div>
          </section>
        )}

        <section className="features">
          <div>
            <span>01</span>
            <h4>Template intelligence</h4>
            <p>Extract formatting evidence from journal documents.</p>
          </div>
          <div>
            <span>02</span>
            <h4>Adaptive formatting</h4>
            <p>Apply detected layout rules to the manuscript.</p>
          </div>
          <div>
            <span>03</span>
            <h4>Independent validation</h4>
            <p>Inspect preservation and formatting results.</p>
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
