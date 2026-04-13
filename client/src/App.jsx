import { useEffect, useRef, useState } from "react";

const MODEL_OPTIONS = [
  {
    value: "qwen3:8b",
    label: "Qwen3 8B",
    note: "Recommended balance of quality and laptop-friendly size",
  },
  {
    value: "gemma3:4b",
    label: "Gemma 3 4B",
    note: "Lighter option with strong instruction following",
  },
  {
    value: "qwen3:4b",
    label: "Qwen3 4B",
    note: "Smaller Qwen option if 8B feels slow",
  },
  {
    value: "llama3.2:3b",
    label: "Llama 3.2 3B",
    note: "Lightest fallback for lower-memory machines",
  },
];

const TONE_OPTIONS = [
  { value: "confident and direct", label: "Confident and Direct" },
  { value: "executive and polished", label: "Executive and Polished" },
  { value: "technical and results-focused", label: "Technical and Results-Focused" },
  { value: "crisp and ATS-friendly", label: "Crisp and ATS-Friendly" },
];

const FOCUS_OPTIONS = [
  {
    value: "prioritize the strongest overlaps with the job description",
    label: "Strongest Job Match",
  },
  {
    value: "emphasize quantified impact, business outcomes, and measurable results",
    label: "Business Impact and Metrics",
  },
  {
    value: "emphasize technical depth, systems thinking, and execution ownership",
    label: "Technical Depth and Delivery",
  },
  {
    value: "emphasize leadership, cross-functional influence, and stakeholder communication",
    label: "Leadership and Stakeholder Influence",
  },
  {
    value: "emphasize product thinking, customer outcomes, and experimentation",
    label: "Product and Customer Focus",
  },
];

const initialForm = {
  resumeText: "",
  jobDescription: "",
  model: "qwen3:8b",
  tone: "confident and direct",
  focusAreas: "prioritize the strongest overlaps with the job description",
  candidateNotes: "",
};

function downloadDocx(base64Content, fileName) {
  const byteCharacters = atob(base64Content);
  const byteArray = new Uint8Array(byteCharacters.length);

  for (let index = 0; index < byteCharacters.length; index += 1) {
    byteArray[index] = byteCharacters.charCodeAt(index);
  }

  const blob = new Blob([byteArray], {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = fileName || "tailored-resume.docx";
  anchor.click();
  URL.revokeObjectURL(url);
}

export default function App() {
  const [form, setForm] = useState(initialForm);
  const [resumeFile, setResumeFile] = useState(null);
  const [result, setResult] = useState(null);
  const [error, setError] = useState("");
  const [loading, setLoading] = useState(false);
  const [loadingAction, setLoadingAction] = useState("generate");
  const [theme, setTheme] = useState(() => localStorage.getItem("rolecraft-theme") || "light");
  const [health, setHealth] = useState({
    loading: true,
    ollamaReachable: false,
  });
  const fileInputRef = useRef(null);

  useEffect(() => {
    localStorage.setItem("rolecraft-theme", theme);
  }, [theme]);

  useEffect(() => {
    let active = true;

    async function fetchHealth() {
      try {
        const response = await fetch("/api/health");
        const data = await response.json();

        if (active) {
          setHealth({
            loading: false,
            ollamaReachable: Boolean(data.ollamaReachable),
          });
        }
      } catch {
        if (active) {
          setHealth({
            loading: false,
            ollamaReachable: false,
          });
        }
      }
    }

    fetchHealth();
    return () => {
      active = false;
    };
  }, []);

  const hasJobInput = Boolean(form.jobDescription.trim());
  const canSubmit = Boolean((form.resumeText.trim() || resumeFile) && hasJobInput);

  const handleChange = (event) => {
    const { name, value } = event.target;
    setForm((current) => ({ ...current, [name]: value }));
  };

  const submitForm = async (action) => {
    setLoading(true);
    setLoadingAction(action);
    setError("");
    setResult(null);

    try {
      const payload = new FormData();
      payload.append("jobDescription", form.jobDescription);
      payload.append("resumeText", form.resumeText);
      payload.append("model", form.model);
      payload.append("tone", form.tone);
      payload.append("focusAreas", form.focusAreas);
      payload.append("candidateNotes", form.candidateNotes);

      if (resumeFile) {
        payload.append("resumeFile", resumeFile);
      }

      const response = await fetch(
        action === "evaluate" ? "/api/evaluate-resume" : "/api/curate-resume",
        {
          method: "POST",
          body: payload,
        },
      );

      const data = await response.json();

      if (!response.ok) {
        throw new Error(data.error || "Could not process your resume.");
      }

      setResult({ ...data, mode: action });
      if (action === "generate" && data.docxBase64) {
        downloadDocx(data.docxBase64, data.suggestedFileName || "tailored-resume.docx");
      }
    } catch (submissionError) {
      setError(submissionError.message);
    } finally {
      setLoading(false);
    }
  };

  const handleSubmit = async (event) => {
    event.preventDefault();
    await submitForm("generate");
  };

  return (
    <div className={`page-shell theme-${theme}`}>
      <div className="background-orb background-orb-left" />
      <div className="background-orb background-orb-right" />

      <main className="app-shell">
        <section className="hero-card">
          <div className="hero-nav">
            <div className="brand-chip">
              <span className="brand-mark hero-brand-mark">RC</span>
              <div>
                <p className="eyebrow hero-nav-kicker">Resume Design Studio</p>
                <h1 className="brand-title">RoleCraft</h1>
              </div>
            </div>

            <div className="status-chip">
              <span className="summary-label">Local AI Status</span>
              <strong>
                {health.loading
                  ? "Checking Ollama"
                  : health.ollamaReachable
                    ? "Ollama Connected"
                    : "Model Offline"}
              </strong>
            </div>

            <div className="theme-toggle" role="group" aria-label="Theme toggle">
              <button
                className={theme === "light" ? "theme-option theme-option-active" : "theme-option"}
                type="button"
                onClick={() => setTheme("light")}
              >
                Light
              </button>
              <button
                className={theme === "dark" ? "theme-option theme-option-active" : "theme-option"}
                type="button"
                onClick={() => setTheme("dark")}
              >
                Dark
              </button>
            </div>
          </div>

          <div className="hero-stage">
            <p className="eyebrow hero-copy-kicker">Make your resume feel custom, not recycled</p>
            <h2 className="hero-heading">
              Build a <span>role-ready resume</span> with cleaner edits and better fit.
            </h2>
            <p className="hero-copy">
              Upload your resume, paste the job description, test the match quality, and export a
              polished Word document from one focused workspace.
            </p>

            <div className="hero-badges">
              <span>DOCX-preserving edits</span>
              <span>Resume quality scoring</span>
              <span>Local Ollama models</span>
            </div>
          </div>
        </section>

        <section className="workspace-grid">
          <form className="panel form-panel" onSubmit={handleSubmit}>
            <div className="panel-heading">
              <div>
                <p className="panel-kicker">Inputs</p>
                <h2>Source Material</h2>
              </div>
              <p className="panel-caption">Accepted uploads: PDF, DOCX, TXT, MD</p>
            </div>

            <label className="field">
              <span>Resume file</span>
              <input
                ref={fileInputRef}
                className="hidden-file-input"
                type="file"
                accept=".pdf,.docx,.txt,.md"
                onChange={(event) => setResumeFile(event.target.files?.[0] ?? null)}
              />
              <div className="file-picker">
                <button
                  className="secondary-button file-trigger"
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                >
                  {resumeFile ? "Replace File" : "Choose Resume File"}
                </button>
                <p>{resumeFile ? resumeFile.name : "No file selected yet"}</p>
              </div>
            </label>

            <label className="field">
              <span>Or paste resume text</span>
              <textarea
                name="resumeText"
                rows="9"
                placeholder="Paste your current resume content here..."
                value={form.resumeText}
                onChange={handleChange}
              />
            </label>

            <label className="field">
              <span>Job description</span>
              <textarea
                name="jobDescription"
                rows="11"
                placeholder="Paste the target job posting or recruiter brief here..."
                value={form.jobDescription}
                onChange={handleChange}
              />
            </label>

            <div className="split-fields">
              <label className="field">
                <span>Ollama model</span>
                <select name="model" value={form.model} onChange={handleChange}>
                  {MODEL_OPTIONS.map((option) => (
                    <option key={option.value} value={option.value}>
                      {option.label}
                    </option>
                  ))}
                </select>
                <small className="field-hint">
                  {MODEL_OPTIONS.find((option) => option.value === form.model)?.note}
                </small>
              </label>

              <label className="field">
                <span>Writing tone</span>
                <select name="tone" value={form.tone} onChange={handleChange}>
                  {TONE_OPTIONS.map((option) => (
                    <option key={option.value} value={option.value}>
                      {option.label}
                    </option>
                  ))}
                </select>
                <small className="field-hint">
                  Sets how polished and direct the rewritten resume should sound.
                </small>
              </label>
            </div>

            <label className="field">
              <span>Focus areas</span>
              <select name="focusAreas" value={form.focusAreas} onChange={handleChange}>
                {FOCUS_OPTIONS.map((option) => (
                  <option key={option.value} value={option.value}>
                    {option.label}
                  </option>
                ))}
              </select>
            </label>

            <label className="field">
              <span>Candidate notes</span>
              <textarea
                name="candidateNotes"
                rows="4"
                placeholder="Anything the model should emphasize or avoid?"
                value={form.candidateNotes}
                onChange={handleChange}
              />
            </label>

            <div className="action-row">
              <button className="primary-button" type="submit" disabled={!canSubmit || loading}>
                {loading && loadingAction === "generate"
                  ? "Creating Final DOCX..."
                  : "Generate Formatted DOCX Resume"}
              </button>
              <button
                className="secondary-button action-button"
                type="button"
                disabled={!canSubmit || loading}
                onClick={() => submitForm("evaluate")}
              >
                {loading && loadingAction === "evaluate"
                  ? "Running Resume Review..."
                  : "Test Resume Quality"}
              </button>
            </div>

            {error ? <p className="error-message">{error}</p> : null}
          </form>

          <section className="panel result-panel">
            <div className="panel-heading">
              <div>
                <p className="panel-kicker">Output</p>
                <h2>{result?.mode === "evaluate" ? "Resume Health Check" : "Final Resume File"}</h2>
              </div>
              {result?.mode === "generate" && result?.docxBase64 ? (
                <button
                  className="secondary-button"
                  type="button"
                  onClick={() =>
                    downloadDocx(
                      result.docxBase64,
                      result.suggestedFileName || "tailored-resume.docx",
                    )
                  }
                >
                  Download DOCX
                </button>
              ) : null}
            </div>

            {!result ? (
              <div className="empty-state">
                <p>
                  Generate a tailored DOCX or run a resume quality review. Your results will appear
                  here as soon as they are ready.
                </p>
              </div>
            ) : (
              <div className="result-stack">
                {result.mode === "evaluate" ? (
                  <>
                    <article className="insight-card">
                      <h3>Overall Resume Score</h3>
                      <div className="score-grid">
                        <div className="score-card">
                          <span>Overall</span>
                          <strong>{result.review.overallScore}/100</strong>
                        </div>
                        <div className="score-card">
                          <span>Job Match</span>
                          <strong>{result.review.jobMatchScore}/100</strong>
                        </div>
                        <div className="score-card">
                          <span>Evidence</span>
                          <strong>{result.review.evidenceScore}/100</strong>
                        </div>
                        <div className="score-card">
                          <span>Clarity</span>
                          <strong>{result.review.clarityScore}/100</strong>
                        </div>
                        <div className="score-card">
                          <span>ATS</span>
                          <strong>{result.review.atsScore}/100</strong>
                        </div>
                      </div>
                    </article>

                    <article className="insight-card">
                      <h3>Verdict</h3>
                      <p>{result.review.verdict}</p>
                    </article>

                    <article className="insight-card">
                      <h3>Review Settings</h3>
                      <p>Model: {result.modelUsed || form.model}</p>
                      <p>Tone: {result.toneUsed || form.tone}</p>
                      <p>Focus: {result.focusAreasUsed || form.focusAreas}</p>
                    </article>

                    <article className="insight-card">
                      <h3>Priority Keywords Found</h3>
                      {result.review.priorityKeywords?.length ? (
                        <ul>
                          {result.review.priorityKeywords.map((item) => (
                            <li key={item}>{item}</li>
                          ))}
                        </ul>
                      ) : (
                        <p>No strong priority keywords were found yet.</p>
                      )}
                    </article>

                    <article className="insight-card">
                      <h3>Missing Keywords</h3>
                      {result.review.missingKeywords?.length ? (
                        <ul>
                          {result.review.missingKeywords.map((item) => (
                            <li key={item}>{item}</li>
                          ))}
                        </ul>
                      ) : (
                        <p>No major keyword gaps were identified.</p>
                      )}
                    </article>

                    <article className="insight-card">
                      <h3>Strengths</h3>
                      {result.review.strengths?.length ? (
                        <ul>
                          {result.review.strengths.map((item) => (
                            <li key={item}>{item}</li>
                          ))}
                        </ul>
                      ) : (
                        <p>No standout strengths were returned.</p>
                      )}
                    </article>

                    <article className="insight-card">
                      <h3>Risks</h3>
                      {result.review.risks?.length ? (
                        <ul>
                          {result.review.risks.map((item) => (
                            <li key={item}>{item}</li>
                          ))}
                        </ul>
                      ) : (
                        <p>No major risks were returned.</p>
                      )}
                    </article>

                    <article className="insight-card">
                      <h3>Recommended Improvements</h3>
                      {result.review.recommendations?.length ? (
                        <ul>
                          {result.review.recommendations.map((item) => (
                            <li key={item}>{item}</li>
                          ))}
                        </ul>
                      ) : (
                        <p>No additional recommendations were returned.</p>
                      )}
                    </article>
                  </>
                ) : (
                  <>
                    <article className="insight-card">
                      <h3>File Ready</h3>
                      <p>{result.suggestedFileName || "tailored-resume.docx"}</p>
                    </article>

                    <article className="insight-card">
                      <h3>Formatting Mode</h3>
                      <p>
                        {result.formatRetentionMode === "source_document_edit"
                          ? "Edited the uploaded DOCX in place and kept the original resume structure."
                          : result.formatRetentionMode === "source_template"
                            ? "Used the uploaded DOCX as a style template for best-effort format retention."
                            : "Used the app's rebuilt formatter because no reusable DOCX template was available."}
                      </p>
                    </article>

                    <article className="insight-card">
                      <h3>Match Summary</h3>
                      <p>{result.summary}</p>
                    </article>

                    {result.jobFitReport ? (
                      <article className="insight-card">
                        <h3>Why It Fits Better</h3>
                        <p>{result.jobFitReport.overview}</p>
                        <div className="report-stats">
                          <span>{result.jobFitReport.changedFieldCount} fields improved</span>
                          <span>{result.jobFitReport.changedBulletCount} bullets sharpened</span>
                          <span>{result.jobFitReport.matchedKeywords.length} JD keywords reinforced</span>
                        </div>
                      </article>
                    ) : null}

                    <article className="insight-card">
                      <h3>Generation Settings</h3>
                      <p>Model: {result.modelUsed || form.model}</p>
                      <p>Tone: {result.toneUsed || form.tone}</p>
                      <p>Focus: {result.focusAreasUsed || form.focusAreas}</p>
                    </article>

                    <article className="insight-card">
                      <h3>Keyword Alignment</h3>
                      {result.jobFitReport?.matchedKeywords?.length ? (
                        <ul>
                          {result.jobFitReport.matchedKeywords.map((item) => (
                            <li key={item}>{item}</li>
                          ))}
                        </ul>
                      ) : (
                        <p>No strong keyword matches were returned.</p>
                      )}
                    </article>

                    {result.jobFitReport?.highlights?.length ? (
                      <article className="insight-card">
                        <h3>Top Resume Improvements</h3>
                        <div className="change-list">
                          {result.jobFitReport.highlights.map((item, index) => (
                            <div className="change-card" key={`${item.label}-${index}`}>
                              <p className="change-label">{item.label}</p>
                              <p className="change-reason">{item.reason}</p>
                              <div className="change-columns">
                                <div className="change-column">
                                  <span>Before</span>
                                  <p>{item.before}</p>
                                </div>
                                <div className="change-column">
                                  <span>After</span>
                                  <p>{item.after}</p>
                                </div>
                              </div>
                            </div>
                          ))}
                        </div>
                      </article>
                    ) : null}

                    <article className="insight-card">
                      <h3>Gaps To Close</h3>
                      {result.gaps.length ? (
                        <ul>
                          {result.gaps.map((item) => (
                            <li key={item}>{item}</li>
                          ))}
                        </ul>
                      ) : (
                        <p>No clear gaps were identified.</p>
                      )}
                    </article>

                    <article className="insight-card">
                      <h3>Suggested Edits</h3>
                      {result.suggestedChanges.length ? (
                        <ul>
                          {result.suggestedChanges.map((item) => (
                            <li key={item}>{item}</li>
                          ))}
                        </ul>
                      ) : (
                        <p>No additional edit suggestions were returned.</p>
                      )}
                    </article>
                  </>
                )}
              </div>
            )}
          </section>
        </section>
      </main>
    </div>
  );
}
