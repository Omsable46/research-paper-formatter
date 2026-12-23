
import { useState } from "react";
import "./App.css";

function App() {
  const [journalFile, setJournalFile] = useState(null);
  const [manuscriptFile, setManuscriptFile] = useState(null);
  const [message, setMessage] = useState("");

  const handleAnalyse = () => {
    if (!journalFile || !manuscriptFile) {
      setMessage("Please upload both documents first.");
      return;
    }

    setMessage("Both documents selected! Backend integration is our next task.");
  };

  return (
    <div className="app">

      <header className="navbar">
        <div className="brand">
          <div className="brand-icon">R</div>
          <span>Research<span className="brand-light">Format</span></span>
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
            Our system will analyse the formatting and help
            prepare a journal-style document.
          </p>
        </section>

        <section className="upload-section">

          <div className="section-heading">
            <div>
              <h2>Start a new formatting job</h2>
              <p>Upload both documents to get started.</p>
            </div>

            <span className="step-label">STEP 01 / 03</span>
          </div>

          <div className="upload-grid">

            <div className="upload-card">
              <div className="card-top">
                <div className="file-icon">01</div>
                <span className="file-type">PDF / DOCX</span>
              </div>

              <h3>Journal sample</h3>

              <p>
                Upload a published paper from your
                target journal to use as the formatting reference.
              </p>

              <label className="upload-button">
                Choose sample
                <input
                  type="file"
                  accept=".pdf,.docx"
                  onChange={(e) => {
                    setJournalFile(e.target.files[0] || null);
                    setMessage("");
                  }}
                />
              </label>

              <div className="file-name">
                {journalFile
                  ? `✓ ${journalFile.name}`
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
                We will preserve its research content while
                changing the document presentation.
              </p>

              <label className="upload-button">
                Choose manuscript
                <input
                  type="file"
                  accept=".docx"
                  onChange={(e) => {
                    setManuscriptFile(e.target.files[0] || null);
                    setMessage("");
                  }}
                />
              </label>

              <div className="file-name">
                {manuscriptFile
                  ? `✓ ${manuscriptFile.name}`
                  : "No file selected"}
              </div>
            </div>

          </div>

          <div className="action-area">
            <button
              className="analyse-button"
              onClick={handleAnalyse}
            >
              Analyse documents →
            </button>

            {message && <p className="message">{message}</p>}
          </div>

        </section>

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
            <p>Check the final document for issues.</p>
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
