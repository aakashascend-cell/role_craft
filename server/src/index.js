import "dotenv/config";
import cors from "cors";
import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  Packer,
  Paragraph,
  TabStopPosition,
  TabStopType,
  TextRun,
} from "docx";
import express from "express";
import JSZip from "jszip";
import mammoth from "mammoth";
import multer from "multer";
import path from "path";
import pdfParse from "pdf-parse";
import { fileURLToPath } from "url";

const app = express();
const upload = multer({
  storage: multer.memoryStorage(),
  limits: {
    fileSize: 5 * 1024 * 1024,
  },
});

const PORT = Number(process.env.PORT || 3001);
const OLLAMA_URL = process.env.OLLAMA_URL || "http://127.0.0.1:11434";
const DEFAULT_MODEL = process.env.OLLAMA_MODEL || "qwen3:8b";
const OLLAMA_BASE_OPTIONS = {
  temperature: 0.2,
  top_p: 0.9,
  repeat_penalty: 1.1,
  num_ctx: 16384,
  num_predict: 4096,
  seed: 7,
};
const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const clientDistPath = path.resolve(__dirname, "../../client/dist");

app.use(cors());
app.use(express.json({ limit: "1mb" }));

app.get("/api/health", async (_request, response) => {
  try {
    const ollamaResponse = await fetch(`${OLLAMA_URL}/api/tags`);
    response.json({
      ok: true,
      ollamaReachable: ollamaResponse.ok,
    });
  } catch {
    response.json({
      ok: true,
      ollamaReachable: false,
    });
  }
});

app.post("/api/curate-resume", upload.single("resumeFile"), async (request, response) => {
  try {
    const model = request.body.model?.trim() || DEFAULT_MODEL;
    const jobDescriptionInput = request.body.jobDescription?.trim();
    const resumeTextInput = request.body.resumeText?.trim();

    if (!jobDescriptionInput) {
      return response.status(400).json({
        error: "Paste the target job description before generating a tailored resume.",
      });
    }

    const resumeSource = await extractResumeSource(request.file, resumeTextInput);
    const resumeText = resumeSource.text;
    const jobDescription = jobDescriptionInput;

    if (!resumeText) {
      return response.status(400).json({
        error: "Upload a resume file or paste resume text before generating a tailored file.",
      });
    }

    const generationResult =
      resumeSource.format === "docx" && resumeSource.templateParagraphs?.length
        ? await generateDocxPreservingResume({
            model,
            resumeSource,
            jobDescription,
            tone: request.body.tone,
            focusAreas: request.body.focusAreas,
            candidateNotes: request.body.candidateNotes,
          })
        : await generateStructuredResume({
            model,
            resumeText,
            jobDescription,
            tone: request.body.tone,
            focusAreas: request.body.focusAreas,
            candidateNotes: request.body.candidateNotes,
            resumeSource,
          });

    if (!generationResult) {
      return response.status(502).json({
        error: "The local model returned an unexpected format. Try again or use a stronger local model.",
      });
    }

    return response.json({
      companyName: generationResult.parsed.companyName,
      roleTitle: generationResult.parsed.roleTitle,
      summary: generationResult.parsed.summary,
      keywordMatches: generationResult.parsed.keywordMatches,
      gaps: generationResult.parsed.gaps,
      suggestedChanges: generationResult.parsed.suggestedChanges,
      jobFitReport: generationResult.report,
      suggestedFileName: buildSuggestedFileName(
        generationResult.parsed.companyName,
        generationResult.parsed.roleTitle,
      ),
      docxBase64: generationResult.output.buffer.toString("base64"),
      formatRetentionMode: generationResult.output.mode,
      modelUsed: model,
      toneUsed: request.body.tone?.trim() || "confident and direct",
      focusAreasUsed:
        request.body.focusAreas?.trim() || "prioritize the strongest overlaps with the job description",
    });
  } catch (error) {
    return response.status(500).json({
      error: error.message || "Unexpected server error.",
    });
  }
});

app.post("/api/evaluate-resume", upload.single("resumeFile"), async (request, response) => {
  try {
    const model = request.body.model?.trim() || DEFAULT_MODEL;
    const jobDescriptionInput = request.body.jobDescription?.trim();
    const resumeTextInput = request.body.resumeText?.trim();

    if (!jobDescriptionInput) {
      return response.status(400).json({
        error: "Paste the target job description before running a resume review.",
      });
    }

    const resumeSource = await extractResumeSource(request.file, resumeTextInput);

    if (!resumeSource.text) {
      return response.status(400).json({
        error: "Upload a resume file or paste resume text before running a review.",
      });
    }

    const evaluation = await evaluateResumeQuality({
      model,
      resumeText: resumeSource.text,
      jobDescription: jobDescriptionInput,
      tone: request.body.tone,
      focusAreas: request.body.focusAreas,
      candidateNotes: request.body.candidateNotes,
      sourceParagraphs: resumeSource.templateParagraphs || [],
    });

    return response.json({
      review: evaluation,
      modelUsed: model,
      toneUsed: request.body.tone?.trim() || "confident and direct",
      focusAreasUsed:
        request.body.focusAreas?.trim() || "prioritize the strongest overlaps with the job description",
    });
  } catch (error) {
    return response.status(500).json({
      error: error.message || "Unexpected server error.",
    });
  }
});

app.use(express.static(clientDistPath));

app.get("*", (request, response, next) => {
  if (request.path.startsWith("/api/")) {
    return next();
  }

  return response.sendFile(path.join(clientDistPath, "index.html"));
});

app.listen(PORT, () => {
  console.log(`Resume curator server listening on http://localhost:${PORT}`);
});

async function extractResumeSource(file, resumeTextInput) {
  if (resumeTextInput?.trim()) {
    return {
      text: resumeTextInput.trim(),
      format: "text",
      buffer: null,
    };
  }

  if (!file) {
    return {
      text: "",
      format: "",
      buffer: null,
    };
  }

  const extension = file.originalname.split(".").pop()?.toLowerCase();

  if (extension === "pdf") {
    const pdf = await pdfParse(file.buffer);
    return {
      text: pdf.text.trim(),
      format: "pdf",
      buffer: file.buffer,
    };
  }

  if (extension === "docx") {
    const doc = await mammoth.extractRawText({ buffer: file.buffer });
    return {
      text: doc.value.trim(),
      format: "docx",
      buffer: file.buffer,
      templateParagraphs: await extractDocxParagraphs(file.buffer),
    };
  }

  if (extension === "txt" || extension === "md") {
    return {
      text: file.buffer.toString("utf8").trim(),
      format: extension,
      buffer: file.buffer,
    };
  }

  throw new Error("Unsupported resume format. Please use PDF, DOCX, TXT, or MD.");
}

function buildPrompt({ resumeText, jobDescription, jobProfile, tone, focusAreas, candidateNotes }) {
  const requestedTone = tone?.trim() || "confident and direct";
  const requestedFocus =
    focusAreas?.trim() || "prioritize the strongest overlaps with the job description";
  const notes = candidateNotes?.trim() || "No extra notes.";

  return `
You are an expert resume writer and formatter. Tailor the candidate's resume to the job description without inventing employers, dates, titles, degrees, certifications, technologies, metrics, or responsibilities that are not supported by the original resume.

Return valid JSON only with this exact shape:
{
  "companyName": "target company",
  "roleTitle": "target role",
  "candidateName": "full name or empty string",
  "headline": "short role-aligned headline",
  "contactLine": "single line contact summary if available",
  "summary": "2-4 sentence professional summary",
  "keywordMatches": ["keyword or phrase"],
  "gaps": ["gap or missing evidence"],
  "suggestedChanges": ["specific change suggestion"],
  "skills": ["skill"],
  "experience": [
    {
      "company": "company name",
      "title": "job title",
      "location": "location or empty string",
      "dates": "date range or empty string",
      "bullets": ["achievement bullet"]
    }
  ],
  "projects": [
    {
      "name": "project name",
      "details": "project context or empty string",
      "bullets": ["project bullet"]
    }
  ],
  "education": [
    {
      "institution": "institution name",
      "credential": "degree/certification",
      "dates": "date range or empty string",
      "details": ["detail"]
    }
  ],
  "certifications": ["certification"],
  "additionalSections": [
    {
      "title": "section title",
      "items": ["item text"]
    }
  ]
}

Rules:
- Keep the candidate truthful and fact-based.
- Rephrase bullets so they align to the job description where the resume supports it.
- Surface the most relevant skills, projects, and outcomes first.
- If a requirement is not supported by the resume, mention it in "gaps" instead of fabricating it.
- Keep bullets concise and ATS-friendly.
- Preserve the strongest original experience, but reorder emphasis to fit the job.
- Preserve metrics, percentages, money amounts, customer counts, dates, and named technologies when they appear in the source resume.
- Do not replace specific evidence with generic business language.
- Prefer the original wording if the rewrite would only change punctuation, spelling variant, or minor style.
- Use a ${requestedTone} tone.
- Focus areas: ${requestedFocus}
- Candidate notes: ${notes}
- If data is missing, use an empty string or empty array instead of guessing.
- Do not return markdown fences or commentary.

Priority JD terms:
${formatPriorityTerms(jobProfile)}

Examples:
- Good bullet rewrite:
  source: "Built predictive analytics models for demand optimization using statistical forecasting techniques, reducing weekly product gaps by 5%."
  better: "Built predictive demand forecasting models using statistical techniques, reducing weekly product gaps by 5% and improving inventory planning decisions."
- Bad bullet rewrite:
  source: "Built predictive analytics models for demand optimization using statistical forecasting techniques, reducing weekly product gaps by 5%."
  worse: "Improved analytics to help the business grow."

Original Resume:
${resumeText}

Job Description:
${jobDescription}
`.trim();
}

function buildDocxRewritePrompt({
  sourceParagraphs,
  jobDescription,
  jobProfile,
  tone,
  focusAreas,
  candidateNotes,
}) {
  const requestedTone = tone?.trim() || "confident and direct";
  const requestedFocus =
    focusAreas?.trim() || "prioritize the strongest overlaps with the job description";
  const notes = candidateNotes?.trim() || "No extra notes.";
  const editableFields = sourceParagraphs.filter((paragraph) => paragraph.editable);
  const fieldListing = editableFields
    .map(
      (field) =>
        `- id: ${field.fieldId}\n  type: ${field.type}\n  section: ${field.section}\n  context: ${
          field.contextHint || "none"
        }\n  relevance: ${field.jobMatchLabel || "low"}\n  matched_jd_terms: ${
          field.matchedJobTerms?.join(", ") || "none"
        }\n  original: ${field.text}`,
    )
    .join("\n");
  const lockedContext = sourceParagraphs
    .filter((paragraph) => !paragraph.editable)
    .slice(0, 80)
    .map((paragraph) => `- [${paragraph.index}] ${paragraph.type}: ${paragraph.text}`)
    .join("\n");

  return `
You are editing a resume that was uploaded as a DOCX. Your job is to improve specific editable resume fields for the target role while preserving the original resume's structure, paragraph order, companies, locations, dates, and overall content density.

Return valid JSON only with this exact shape:
{
  "companyName": "target company",
  "roleTitle": "target role",
  "summary": "2-4 sentence overview of the tailoring choices",
  "keywordMatches": ["keyword or phrase"],
  "gaps": ["gap or missing evidence"],
  "suggestedChanges": ["specific change suggestion"],
  "fieldEdits": [
    {
      "id": "experience_bullet_1",
      "text": "replacement text for that exact editable field"
    }
  ]
}

Rules:
- Keep the original paragraph order and section order.
- Do not remove jobs, education entries, certifications, or headings.
- Do not compress multiple bullets into one summary paragraph.
- Preserve names, employers, locations, and dates.
- Return one fieldEdits entry for every editable field listed below.
- For fields that should remain unchanged, return the original text exactly.
- Keep roughly the same amount of information as the source. Do not make the resume sparse.
- Treat each editable field as requiring a final reviewed version.
- Rewrite header summary lines, skills lines, and every experience bullet so they are sharper for the target role.
- Prefer stronger, more role-aligned wording for experience bullets unless the original is already very tightly matched.
- Do not change locked fields such as section headings, contact details, company names, or dates.
- Keep edits grounded in the source text and job description.
- Preserve all metrics, percentages, money amounts, and concrete outcomes present in the original field whenever they appear.
- Do not turn a quantified bullet into a generic bullet.
- If the original field is already strong and role-aligned, return it unchanged.
- Reject cosmetic-only edits such as adding a period, swapping British and American spelling, or making tiny wording changes with no job-fit gain.
- Use a ${requestedTone} tone.
- Focus areas: ${requestedFocus}
- Candidate notes: ${notes}
- Do not return markdown fences or commentary.

Priority JD terms:
${formatPriorityTerms(jobProfile)}

Examples:
- Good rewrite:
  original: "Established data alignment strategy across 3 business units, improving visibility into $4.5M in cross-functional revenue opportunities and enabling data-driven financial planning."
  better: "Led data alignment across 3 business units, improving visibility into $4.5M in cross-functional revenue opportunities and strengthening data-driven financial planning."
- Bad rewrite:
  original: "Established data alignment strategy across 3 business units, improving visibility into $4.5M in cross-functional revenue opportunities and enabling data-driven financial planning."
  worse: "Led cross-functional data initiatives, streamlining alignment and delivering actionable insights to drive growth."

Target Job Description:
${jobDescription}

Locked Resume Context:
${lockedContext}

Editable Resume Fields:
${fieldListing}
`.trim();
}

function buildFieldBatchRewritePrompt({
  fields,
  jobDescription,
  jobProfile,
  tone,
  focusAreas,
  candidateNotes,
}) {
  const requestedTone = tone?.trim() || "confident and direct";
  const requestedFocus =
    focusAreas?.trim() || "prioritize the strongest overlaps with the job description";
  const notes = candidateNotes?.trim() || "No extra notes.";
  const fieldListing = fields
    .map(
      (field) =>
        `- id: ${field.fieldId}\n  type: ${field.type}\n  section: ${field.section}\n  context: ${
          field.contextHint || "none"
        }\n  relevance: ${field.jobMatchLabel || "low"}\n  matched_jd_terms: ${
          field.matchedJobTerms?.join(", ") || "none"
        }\n  original: ${field.text}`,
    )
    .join("\n");

  return `
You are rewriting a small batch of resume fields for a target job. Improve each field so it is more role-aligned while staying truthful to the source.

Return valid JSON only with this exact shape:
{
  "fieldEdits": [
    {
      "id": "experience_bullet_1",
      "text": "improved field text"
    }
  ]
}

Rules:
- Return one fieldEdits entry for every field below.
- Do not leave a field unchanged unless changing it would require inventing facts.
- For header_summary fields, make the positioning sharper and more relevant to the target role.
- For skills_line fields, prioritize the most relevant skills first and improve keyword match quality.
- For experience_bullet fields, use stronger action-oriented wording and make the business impact clearer.
- Preserve truth. Do not invent tools, employers, dates, or metrics.
- Preserve all original quantified evidence whenever it exists.
- Do not replace specific achievements with broad summary language.
- Reject cosmetic-only edits.
- Use a ${requestedTone} tone.
- Focus areas: ${requestedFocus}
- Candidate notes: ${notes}
- Do not return markdown fences or commentary.

Priority JD terms:
${formatPriorityTerms(jobProfile)}

Examples:
- Good rewrite:
  original: "Automated retail analytics dashboards using Qlik Sense, accelerating reporting cycles by 30%."
  better: "Automated retail analytics dashboards in Qlik Sense, accelerating reporting cycles by 30% and improving business visibility."
- Keep unchanged:
  original: "Built enterprise BI infrastructure with automated ETL pipelines using SQL and Python, reducing data processing time by 25%."
  better: "Built enterprise BI infrastructure with automated ETL pipelines using SQL and Python, reducing data processing time by 25%."

Target Job Description:
${jobDescription}

Fields To Rewrite:
${fieldListing}
`.trim();
}

function buildResumeEvaluationPrompt({
  resumeText,
  jobDescription,
  jobProfile,
  deterministicReview,
  tone,
  focusAreas,
  candidateNotes,
}) {
  const requestedTone = tone?.trim() || "confident and direct";
  const requestedFocus =
    focusAreas?.trim() || "prioritize the strongest overlaps with the job description";
  const notes = candidateNotes?.trim() || "No extra notes.";

  return `
You are an expert resume reviewer. Evaluate how strong this resume is for the target job and return practical, evidence-based feedback.

Return valid JSON only with this exact shape:
{
  "overallScore": 0,
  "jobMatchScore": 0,
  "evidenceScore": 0,
  "clarityScore": 0,
  "atsScore": 0,
  "verdict": "short summary verdict",
  "strengths": ["specific strength"],
  "risks": ["specific risk"],
  "recommendations": ["specific recommendation"],
  "priorityKeywords": ["keyword"],
  "missingKeywords": ["keyword"]
}

Rules:
- Keep feedback practical and specific to this resume and job description.
- Base scoring on the actual resume content, not idealized assumptions.
- Do not suggest inventing experience, tools, employers, dates, or metrics.
- Recommendations should be actionable resume edits, not vague advice.
- Use a ${requestedTone} tone.
- Focus areas: ${requestedFocus}
- Candidate notes: ${notes}
- Do not return markdown fences or commentary.

Priority JD terms:
${formatPriorityTerms(jobProfile)}

Deterministic analysis baseline:
- overallScore: ${deterministicReview.overallScore}
- jobMatchScore: ${deterministicReview.jobMatchScore}
- evidenceScore: ${deterministicReview.evidenceScore}
- clarityScore: ${deterministicReview.clarityScore}
- atsScore: ${deterministicReview.atsScore}
- strengths: ${deterministicReview.strengths.join(" | ") || "none"}
- risks: ${deterministicReview.risks.join(" | ") || "none"}
- recommendations: ${deterministicReview.recommendations.join(" | ") || "none"}
- matched keywords: ${deterministicReview.priorityKeywords.join(" | ") || "none"}
- missing keywords: ${deterministicReview.missingKeywords.join(" | ") || "none"}

Resume:
${resumeText}

Job Description:
${jobDescription}
`.trim();
}

function parseModelResponse(rawResponse) {
  if (!rawResponse) {
    return null;
  }

  try {
    return normalizeParsedResponse(JSON.parse(rawResponse));
  } catch {
    const matched = rawResponse.match(/\{[\s\S]*\}/);
    if (!matched) {
      return null;
    }

    try {
      return normalizeParsedResponse(JSON.parse(matched[0]));
    } catch {
      return null;
    }
  }
}

async function generateStructuredResume({
  model,
  resumeText,
  jobDescription,
  tone,
  focusAreas,
  candidateNotes,
  resumeSource,
}) {
  const prompt = buildPrompt({
    resumeText,
    jobDescription,
    jobProfile: buildJobProfile(jobDescription),
    tone,
    focusAreas,
    candidateNotes,
  });
  const generation = await callOllamaJson(model, prompt, {
    schema: buildStructuredResumeSchema(),
    reasoningMode: "think",
  });
  const parsed = parseModelResponse(generation.response);

  if (!parsed) {
    return null;
  }

  mergeDeterministicJobInsights(parsed, buildDeterministicJobInsights({ jobDescription, resumeText }));

  return {
    parsed,
    output: await buildResumeOutput(parsed, resumeSource),
    report: buildJobFitReport({
      parsed,
      sourceParagraphs: resumeSource.templateParagraphs || [],
    }),
  };
}

async function evaluateResumeQuality({
  model,
  resumeText,
  jobDescription,
  tone,
  focusAreas,
  candidateNotes,
  sourceParagraphs,
}) {
  const jobProfile = buildJobProfile(jobDescription);
  const scoredParagraphs = enrichParagraphsForJob(sourceParagraphs, jobProfile);
  const deterministicReview = buildDeterministicResumeReview({
    resumeText,
    sourceParagraphs: scoredParagraphs,
    jobProfile,
  });
  const prompt = buildResumeEvaluationPrompt({
    resumeText,
    jobDescription,
    jobProfile,
    deterministicReview,
    tone,
    focusAreas,
    candidateNotes,
  });
  const generation = await callOllamaJson(model, prompt, {
    schema: buildResumeEvaluationSchema(),
    reasoningMode: "think",
  });
  const parsed = parseResumeEvaluationResponse(generation.response);

  if (!parsed) {
    return deterministicReview;
  }

  return mergeResumeReviews(parsed, deterministicReview);
}

async function generateDocxPreservingResume({
  model,
  resumeSource,
  jobDescription,
  tone,
  focusAreas,
  candidateNotes,
}) {
  const jobProfile = buildJobProfile(jobDescription);
  const scoredParagraphs = enrichParagraphsForJob(resumeSource.templateParagraphs, jobProfile);
  const prompt = buildDocxRewritePrompt({
    sourceParagraphs: scoredParagraphs,
    jobDescription,
    jobProfile,
    tone,
    focusAreas,
    candidateNotes,
  });
  const generation = await callOllamaJson(model, prompt, {
    schema: buildDocxRewriteSchema(scoredParagraphs),
    reasoningMode: "think",
  });
  const parsed = parseDocxRewriteResponse(generation.response, scoredParagraphs);

  if (!parsed) {
    return null;
  }

  mergeDeterministicJobInsights(
    parsed,
    buildDeterministicJobInsights({
      jobDescription,
      resumeText: resumeSource.text,
      sourceParagraphs: scoredParagraphs,
    }),
  );

  parsed.rewrites = await refineCriticalFieldEdits({
    model,
    jobDescription,
    jobProfile,
    tone,
    focusAreas,
    candidateNotes,
    sourceParagraphs: scoredParagraphs,
    rewrites: parsed.rewrites,
  });
  parsed.rewrites = applyRewriteQualityGates({
    sourceParagraphs: scoredParagraphs,
    rewrites: parsed.rewrites,
    keywordMatches: parsed.keywordMatches,
  });

  try {
    return {
      parsed,
      output: {
        buffer: await applyParagraphRewritesToDocx(
          resumeSource.buffer,
          scoredParagraphs,
          parsed.rewrites,
        ),
        mode: "source_document_edit",
      },
      report: buildJobFitReport({
        parsed,
        sourceParagraphs: scoredParagraphs,
      }),
    };
  } catch (error) {
    console.warn("Falling back from in-place DOCX editing:", error.message);
    const structured = await generateStructuredResume({
      model,
      resumeText: resumeSource.text,
      jobDescription,
      tone,
      focusAreas,
      candidateNotes,
      resumeSource,
    });

    if (!structured) {
      return null;
    }

    structured.output.mode = "source_template";
    return structured;
  }
}

async function callOllamaJson(model, prompt, { schema = null, reasoningMode = "think" } = {}) {
  const ollamaResponse = await fetch(`${OLLAMA_URL}/api/generate`, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
    },
    body: JSON.stringify({
      model,
      stream: false,
      format: schema || "json",
      prompt: `${reasoningMode === "no_think" ? "/no_think" : "/think"}\n${prompt}`,
      options: OLLAMA_BASE_OPTIONS,
    }),
  });

  if (!ollamaResponse.ok) {
    const rawError = await ollamaResponse.text();
    throw new Error(
      `Local model request failed. Check that Ollama is running and the model "${model}" is installed. Details: ${rawError}`,
    );
  }

  return ollamaResponse.json();
}

function buildStructuredResumeSchema() {
  return {
    type: "object",
    additionalProperties: false,
    required: [
      "companyName",
      "roleTitle",
      "candidateName",
      "headline",
      "contactLine",
      "summary",
      "keywordMatches",
      "gaps",
      "suggestedChanges",
      "skills",
      "experience",
      "projects",
      "education",
      "certifications",
      "additionalSections",
    ],
    properties: {
      companyName: { type: "string" },
      roleTitle: { type: "string" },
      candidateName: { type: "string" },
      headline: { type: "string" },
      contactLine: { type: "string" },
      summary: { type: "string" },
      keywordMatches: stringArraySchema(),
      gaps: stringArraySchema(),
      suggestedChanges: stringArraySchema(),
      skills: stringArraySchema(),
      experience: {
        type: "array",
        items: {
          type: "object",
          additionalProperties: false,
          required: ["company", "title", "location", "dates", "bullets"],
          properties: {
            company: { type: "string" },
            title: { type: "string" },
            location: { type: "string" },
            dates: { type: "string" },
            bullets: stringArraySchema(),
          },
        },
      },
      projects: {
        type: "array",
        items: {
          type: "object",
          additionalProperties: false,
          required: ["name", "details", "bullets"],
          properties: {
            name: { type: "string" },
            details: { type: "string" },
            bullets: stringArraySchema(),
          },
        },
      },
      education: {
        type: "array",
        items: {
          type: "object",
          additionalProperties: false,
          required: ["institution", "credential", "dates", "details"],
          properties: {
            institution: { type: "string" },
            credential: { type: "string" },
            dates: { type: "string" },
            details: stringArraySchema(),
          },
        },
      },
      certifications: stringArraySchema(),
      additionalSections: {
        type: "array",
        items: {
          type: "object",
          additionalProperties: false,
          required: ["title", "items"],
          properties: {
            title: { type: "string" },
            items: stringArraySchema(),
          },
        },
      },
    },
  };
}

function buildDocxRewriteSchema(sourceParagraphs) {
  const fieldIds = sourceParagraphs
    .filter((paragraph) => paragraph.editable && paragraph.fieldId)
    .map((paragraph) => paragraph.fieldId);

  return {
    type: "object",
    additionalProperties: false,
    required: [
      "companyName",
      "roleTitle",
      "summary",
      "keywordMatches",
      "gaps",
      "suggestedChanges",
      "fieldEdits",
    ],
    properties: {
      companyName: { type: "string" },
      roleTitle: { type: "string" },
      summary: { type: "string" },
      keywordMatches: stringArraySchema(),
      gaps: stringArraySchema(),
      suggestedChanges: stringArraySchema(),
      fieldEdits: {
        type: "array",
        items: buildFieldEditSchema(fieldIds),
      },
    },
  };
}

function buildFieldBatchRewriteSchema(fields) {
  return {
    type: "object",
    additionalProperties: false,
    required: ["fieldEdits"],
    properties: {
      fieldEdits: {
        type: "array",
        items: buildFieldEditSchema(fields.map((field) => field.fieldId)),
      },
    },
  };
}

function buildResumeEvaluationSchema() {
  return {
    type: "object",
    additionalProperties: false,
    required: [
      "overallScore",
      "jobMatchScore",
      "evidenceScore",
      "clarityScore",
      "atsScore",
      "verdict",
      "strengths",
      "risks",
      "recommendations",
      "priorityKeywords",
      "missingKeywords",
    ],
    properties: {
      overallScore: { type: "number" },
      jobMatchScore: { type: "number" },
      evidenceScore: { type: "number" },
      clarityScore: { type: "number" },
      atsScore: { type: "number" },
      verdict: { type: "string" },
      strengths: stringArraySchema(),
      risks: stringArraySchema(),
      recommendations: stringArraySchema(),
      priorityKeywords: stringArraySchema(),
      missingKeywords: stringArraySchema(),
    },
  };
}

function buildFieldEditSchema(fieldIds) {
  return {
    type: "object",
    additionalProperties: false,
    required: ["id", "text"],
    properties: {
      id: {
        type: "string",
        enum: fieldIds,
      },
      text: { type: "string" },
    },
  };
}

function stringArraySchema() {
  return {
    type: "array",
    items: {
      type: "string",
    },
  };
}

async function refineCriticalFieldEdits({
  model,
  jobDescription,
  jobProfile,
  tone,
  focusAreas,
  candidateNotes,
  sourceParagraphs,
  rewrites,
}) {
  const editableFields = sourceParagraphs.filter((paragraph) => paragraph.editable && paragraph.fieldId);
  const currentMap = new Map(rewrites.map((rewrite) => [rewrite.fieldId, rewrite.text]));
  const staleFields = editableFields.filter((field) => {
    if (!shouldForceRefinement(field.type)) {
      return false;
    }

    const currentText = currentMap.get(field.fieldId) || field.text;
    return normalizeWhitespace(currentText) === normalizeWhitespace(field.text);
  });

  if (!staleFields.length) {
    return rewrites;
  }

  const refinedMap = new Map();
  const rankedFields = [...staleFields].sort(
    (left, right) => (right.jobMatchScore || 0) - (left.jobMatchScore || 0),
  );

  for (const batch of chunkArray(rankedFields, 4)) {
    const generation = await callOllamaJson(
      model,
      buildFieldBatchRewritePrompt({
        fields: batch,
        jobDescription,
        jobProfile,
        tone,
        focusAreas,
        candidateNotes,
      }),
      {
        schema: buildFieldBatchRewriteSchema(batch),
        reasoningMode: "think",
      },
    );
    const parsed = parseFieldBatchResponse(generation.response, batch);

    if (!parsed?.length) {
      continue;
    }

    for (const item of parsed) {
      refinedMap.set(item.id, item.text);
    }
  }

  return editableFields.map((field) => ({
    index: field.index,
    fieldId: field.fieldId,
    text: refinedMap.get(field.fieldId) || currentMap.get(field.fieldId) || field.text,
  }));
}

function normalizeParsedResponse(parsed) {
  if (!parsed || typeof parsed !== "object") {
    return null;
  }

  return {
    companyName: String(parsed.companyName || ""),
    roleTitle: String(parsed.roleTitle || ""),
    candidateName: String(parsed.candidateName || ""),
    headline: String(parsed.headline || ""),
    contactLine: String(parsed.contactLine || ""),
    summary: String(parsed.summary || "The model did not provide a summary."),
    keywordMatches: normalizeStringArray(parsed.keywordMatches),
    gaps: normalizeStringArray(parsed.gaps),
    suggestedChanges: normalizeStringArray(parsed.suggestedChanges),
    skills: normalizeStringArray(parsed.skills),
    experience: normalizeExperience(parsed.experience),
    projects: normalizeProjects(parsed.projects),
    education: normalizeEducation(parsed.education),
    certifications: normalizeStringArray(parsed.certifications),
    additionalSections: normalizeAdditionalSections(parsed.additionalSections),
  };
}

function parseDocxRewriteResponse(rawResponse, sourceParagraphs) {
  const parsed = parseLooseJson(rawResponse);
  if (!parsed || typeof parsed !== "object") {
    return null;
  }

  const editableFields = sourceParagraphs.filter((paragraph) => paragraph.editable && paragraph.fieldId);
  const fieldById = new Map(editableFields.map((field) => [field.fieldId, field]));
  const returnedEdits = Array.isArray(parsed.fieldEdits)
    ? parsed.fieldEdits
        .map((item) => ({
          id: String(item?.id || "").trim(),
          text: String(item?.text || "").trim(),
        }))
        .filter((item) => item.id && fieldById.has(item.id))
    : [];
  const returnedMap = new Map(returnedEdits.map((item) => [item.id, item.text]));
  const rewrites = editableFields.map((field) => ({
    index: field.index,
    fieldId: field.fieldId,
    text: returnedMap.get(field.fieldId) || field.text,
  }));

  return {
    companyName: String(parsed.companyName || ""),
    roleTitle: String(parsed.roleTitle || ""),
    summary: String(parsed.summary || "The model did not provide a summary."),
    keywordMatches: normalizeStringArray(parsed.keywordMatches),
    gaps: normalizeStringArray(parsed.gaps),
    suggestedChanges: normalizeStringArray(parsed.suggestedChanges),
    rewrites,
  };
}

function parseLooseJson(rawResponse) {
  if (!rawResponse) {
    return null;
  }

  try {
    return JSON.parse(rawResponse);
  } catch {
    const matched = rawResponse.match(/\{[\s\S]*\}/);
    if (!matched) {
      return null;
    }

    try {
      return JSON.parse(matched[0]);
    } catch {
      return null;
    }
  }
}

function parseFieldBatchResponse(rawResponse, fields) {
  const parsed = parseLooseJson(rawResponse);
  if (!parsed || typeof parsed !== "object" || !Array.isArray(parsed.fieldEdits)) {
    return [];
  }

  const validIds = new Set(fields.map((field) => field.fieldId));
  return parsed.fieldEdits
    .map((item) => ({
      id: String(item?.id || "").trim(),
      text: String(item?.text || "").trim(),
    }))
    .filter((item) => item.id && item.text && validIds.has(item.id));
}

function parseResumeEvaluationResponse(rawResponse) {
  const parsed = parseLooseJson(rawResponse);
  if (!parsed || typeof parsed !== "object") {
    return null;
  }

  return {
    overallScore: clampScore(parsed.overallScore),
    jobMatchScore: clampScore(parsed.jobMatchScore),
    evidenceScore: clampScore(parsed.evidenceScore),
    clarityScore: clampScore(parsed.clarityScore),
    atsScore: clampScore(parsed.atsScore),
    verdict: String(parsed.verdict || "").trim(),
    strengths: normalizeStringArray(parsed.strengths),
    risks: normalizeStringArray(parsed.risks),
    recommendations: normalizeStringArray(parsed.recommendations),
    priorityKeywords: normalizeStringArray(parsed.priorityKeywords),
    missingKeywords: normalizeStringArray(parsed.missingKeywords),
  };
}

async function buildResumeDocx(resume) {
  const children = [];

  if (resume.candidateName) {
    children.push(
      new Paragraph({
        text: resume.candidateName,
        heading: HeadingLevel.TITLE,
        alignment: AlignmentType.CENTER,
        spacing: {
          after: 60,
        },
      }),
    );
  }

  if (resume.headline) {
    children.push(
      new Paragraph({
        text: resume.headline,
        alignment: AlignmentType.CENTER,
        spacing: {
          after: 60,
        },
      }),
    );
  }

  if (resume.contactLine) {
    children.push(
      new Paragraph({
        text: resume.contactLine,
        alignment: AlignmentType.CENTER,
        spacing: {
          after: 180,
        },
      }),
    );
  }

  if (resume.summary) {
    children.push(sectionHeading("Professional Summary"));
    children.push(bodyParagraph(resume.summary));
  }

  if (resume.skills.length) {
    children.push(sectionHeading("Core Skills"));
    children.push(bodyParagraph(resume.skills.join(" | ")));
  }

  if (resume.experience.length) {
    children.push(sectionHeading("Professional Experience"));
    for (const item of resume.experience) {
      children.push(jobHeading(item.title, item.company, item.dates, item.location));
      for (const bullet of item.bullets) {
        children.push(bulletParagraph(bullet));
      }
    }
  }

  if (resume.projects.length) {
    children.push(sectionHeading("Selected Projects"));
    for (const project of resume.projects) {
      children.push(
        new Paragraph({
          spacing: { before: 120, after: 40 },
          children: [new TextRun({ text: project.name, bold: true, size: 22 })],
        }),
      );

      if (project.details) {
        children.push(bodyParagraph(project.details, { after: 40 }));
      }

      for (const bullet of project.bullets) {
        children.push(bulletParagraph(bullet));
      }
    }
  }

  if (resume.education.length) {
    children.push(sectionHeading("Education"));
    for (const item of resume.education) {
      children.push(jobHeading(item.credential, item.institution, item.dates, ""));
      for (const detail of item.details) {
        children.push(bulletParagraph(detail));
      }
    }
  }

  if (resume.certifications.length) {
    children.push(sectionHeading("Certifications"));
    for (const certification of resume.certifications) {
      children.push(bulletParagraph(certification));
    }
  }

  for (const section of resume.additionalSections) {
    if (!section.title || !section.items.length) {
      continue;
    }

    children.push(sectionHeading(section.title));
    for (const item of section.items) {
      children.push(bulletParagraph(item));
    }
  }

  const document = new Document({
    styles: {
      default: {
        document: {
          run: {
            font: "Aptos",
            size: 22,
            color: "1F2937",
          },
          paragraph: {
            spacing: {
              line: 276,
              after: 80,
            },
          },
        },
      },
    },
    sections: [
      {
        properties: {
          page: {
            margin: {
              top: 720,
              right: 720,
              bottom: 720,
              left: 720,
            },
          },
        },
        children,
      },
    ],
  });

  return Packer.toBuffer(document);
}

async function buildResumeOutput(resume, resumeSource) {
  if (resumeSource.format === "docx" && resumeSource.buffer) {
    try {
      return {
        buffer: await buildResumeDocxFromTemplate(resume, resumeSource.buffer),
        mode: "source_template",
      };
    } catch (error) {
      console.warn("Falling back to rebuilt DOCX output:", error.message);
    }
  }

  return {
    buffer: await buildResumeDocx(resume),
    mode: "rebuilt",
  };
}

async function extractDocxParagraphs(templateBuffer) {
  const zip = await JSZip.loadAsync(templateBuffer);
  const documentFile = zip.file("word/document.xml");

  if (!documentFile) {
    return [];
  }

  const documentXml = await documentFile.async("string");
  const bodyMatch = documentXml.match(
    /^([\s\S]*?<w:body[^>]*>)([\s\S]*?)(<w:sectPr[\s\S]*?<\/w:sectPr>)(\s*<\/w:body>[\s\S]*)$/,
  );

  if (!bodyMatch) {
    return [];
  }

  const paragraphXmlList = bodyMatch[2].match(/<w:p\b[\s\S]*?<\/w:p>/g) || [];
  const described = paragraphXmlList
    .map((xml, index) => ({
      ...describeParagraphTemplate(xml),
      index,
    }))
    .filter((paragraph) => paragraph.text);

  return classifyDocxParagraphs(described);
}

async function applyParagraphRewritesToDocx(templateBuffer, sourceParagraphs, rewrites) {
  const zip = await JSZip.loadAsync(templateBuffer);
  const documentFile = zip.file("word/document.xml");

  if (!documentFile) {
    throw new Error("The uploaded DOCX did not contain a Word document body.");
  }

  const documentXml = await documentFile.async("string");
  const bodyMatch = documentXml.match(
    /^([\s\S]*?<w:body[^>]*>)([\s\S]*?)(<w:sectPr[\s\S]*?<\/w:sectPr>)(\s*<\/w:body>[\s\S]*)$/,
  );

  if (!bodyMatch) {
    throw new Error("Could not read the body structure from the uploaded DOCX.");
  }

  const [, bodyPrefix, bodyContent, sectionProperties, bodySuffix] = bodyMatch;
  const paragraphXmlList = bodyContent.match(/<w:p\b[\s\S]*?<\/w:p>/g) || [];
  const rewritesByIndex = new Map(
    rewrites.map((rewrite) => [rewrite.index, rewrite.text]).filter((item) => item[1]),
  );

  const updatedParagraphs = paragraphXmlList.map((xml, index) => {
    if (!rewritesByIndex.has(index)) {
      return xml;
    }

    return replaceParagraphTextInXml(xml, rewritesByIndex.get(index));
  });

  zip.file(
    "word/document.xml",
    `${bodyPrefix}${updatedParagraphs.join("")}${sectionProperties}${bodySuffix}`,
  );
  return zip.generateAsync({ type: "nodebuffer" });
}

async function buildResumeDocxFromTemplate(resume, templateBuffer) {
  const zip = await JSZip.loadAsync(templateBuffer);
  const documentFile = zip.file("word/document.xml");

  if (!documentFile) {
    throw new Error("The uploaded DOCX did not contain a Word document body.");
  }

  const documentXml = await documentFile.async("string");
  const bodyMatch = documentXml.match(
    /^([\s\S]*?<w:body[^>]*>)([\s\S]*?)(<w:sectPr[\s\S]*?<\/w:sectPr>)(\s*<\/w:body>[\s\S]*)$/,
  );

  if (!bodyMatch) {
    throw new Error("Could not read the body structure from the uploaded DOCX.");
  }

  const [, bodyPrefix, bodyContent, sectionProperties, bodySuffix] = bodyMatch;
  const paragraphXmlList = bodyContent.match(/<w:p\b[\s\S]*?<\/w:p>/g) || [];
  const templates = inferDocxTemplates(paragraphXmlList);
  const rebuiltParagraphs = buildTemplateDrivenParagraphsXml(resume, templates).join("");

  if (!rebuiltParagraphs) {
    throw new Error("Could not build any template-driven paragraphs.");
  }

  zip.file("word/document.xml", `${bodyPrefix}${rebuiltParagraphs}${sectionProperties}${bodySuffix}`);
  return zip.generateAsync({ type: "nodebuffer" });
}

function replaceParagraphTextInXml(paragraphXml, newText) {
  const pPr = paragraphXml.match(/<w:pPr\b[\s\S]*?<\/w:pPr>/)?.[0] || "";
  const firstRunWithText = [...paragraphXml.matchAll(/<w:r\b[\s\S]*?<\/w:r>/g)].find((match) =>
    /<w:t\b/.test(match[0]),
  )?.[0];
  const rPr = firstRunWithText?.match(/<w:rPr\b[\s\S]*?<\/w:rPr>/)?.[0] || "";
  const runsXml = buildRunsXmlFromText(newText, rPr);

  return `<w:p>${pPr}${runsXml}</w:p>`;
}

function buildRunsXmlFromText(text, rPr = "") {
  const lineParts = String(text || "").split("\n");
  const runs = [];

  lineParts.forEach((line, lineIndex) => {
    const tabParts = line.split("\t");

    tabParts.forEach((part, tabIndex) => {
      if (part) {
        runs.push(`<w:r>${rPr}${buildTextNodeXml(part)}</w:r>`);
      }

      if (tabIndex < tabParts.length - 1) {
        runs.push("<w:r><w:tab/></w:r>");
      }
    });

    if (lineIndex < lineParts.length - 1) {
      runs.push(`<w:r>${rPr}<w:br/></w:r>`);
    }
  });

  return runs.join("") || `<w:r>${rPr}${buildTextNodeXml("")}</w:r>`;
}

function sectionHeading(text) {
  return new Paragraph({
    text,
    heading: HeadingLevel.HEADING_2,
    thematicBreak: true,
    spacing: {
      before: 220,
      after: 100,
    },
    border: {
      bottom: {
        color: "9CA3AF",
        style: BorderStyle.SINGLE,
        size: 1,
      },
    },
  });
}

function bodyParagraph(text, spacing = {}) {
  return new Paragraph({
    children: [new TextRun({ text, size: 22 })],
    spacing: {
      after: spacing.after ?? 100,
    },
  });
}

function bulletParagraph(text) {
  return new Paragraph({
    text,
    bullet: {
      level: 0,
    },
    spacing: {
      after: 70,
    },
  });
}

function jobHeading(title, company, dates, location) {
  const leftParts = [title, company].filter(Boolean).join(" | ");
  const rightParts = [location, dates].filter(Boolean).join(" | ");

  return new Paragraph({
    spacing: {
      before: 140,
      after: 30,
    },
    tabStops: [
      {
        type: TabStopType.RIGHT,
        position: TabStopPosition.MAX,
      },
    ],
    children: [
      new TextRun({
        text: leftParts || company || title || "",
        bold: true,
        size: 22,
      }),
      new TextRun({
        text: rightParts ? `\t${rightParts}` : "",
        italics: true,
        size: 20,
      }),
    ],
  });
}

function inferDocxTemplates(paragraphXmlList) {
  const described = paragraphXmlList
    .map(describeParagraphTemplate)
    .filter((item) => item && item.text.length);

  if (!described.length) {
    throw new Error("The uploaded DOCX did not have enough text paragraphs to infer styles.");
  }

  const centered = described.filter((item) => item.isCentered && !item.isBullet);
  const bullets = described.filter((item) => item.isBullet);
  const headings = described.filter((item) => item.isHeadingStyle || isLikelySectionLabel(item.text));
  const body = described.filter((item) => !item.isBullet && !item.isCentered);
  const tabbed = body.filter((item) => item.hasTabStop || item.hasTabCharacter);

  return {
    name: centered[0] || described[0],
    contact: centered[1] || body[0] || described[1] || described[0],
    sectionHeading: headings[0] || body[1] || body[0] || described[0],
    body: body.find((item) => item.wordCount >= 6) || body[0] || described[0],
    bullet: bullets[0] || body.find((item) => item.wordCount >= 4) || described[0],
    jobHeading: tabbed[0] || body.find((item) => item.wordCount >= 2 && item.wordCount <= 12) || body[0],
    compact: body.find((item) => item.wordCount <= 10) || body[0] || described[0],
  };
}

function describeParagraphTemplate(xml) {
  const text = decodeXmlEntities(
    [...xml.matchAll(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g)].map((match) => match[1]).join(""),
  )
    .replace(/\s+/g, " ")
    .trim();

  const pPr = xml.match(/<w:pPr\b[\s\S]*?<\/w:pPr>/)?.[0] || "";
  const rPr = xml.match(/<w:rPr\b[\s\S]*?<\/w:rPr>/)?.[0] || "";
  const styleId = pPr.match(/<w:pStyle\b[^>]*w:val="([^"]+)"/)?.[1] || "";

  return {
    xml,
    text,
    pPr,
    rPr,
    styleId,
    wordCount: text ? text.split(/\s+/).length : 0,
    isBullet: /<w:numPr\b[\s\S]*?<\/w:numPr>/.test(pPr),
    isCentered: /<w:jc\b[^>]*w:val="center"/.test(pPr),
    hasTabStop: /<w:tabs\b[\s\S]*?<\/w:tabs>/.test(pPr),
    hasTabCharacter: /<w:tab\/>/.test(xml),
    isHeadingStyle: /heading|title|subtitle/i.test(styleId),
  };
}

function classifyDocxParagraphs(paragraphs) {
  const counters = new Map();
  let currentSection = "header";
  let currentExperienceHeading = "";
  let headerLineCount = 0;

  return paragraphs.map((paragraph, position) => {
    const sectionLabel = normalizeSectionLabel(paragraph.text);
    const shouldTreatAsHeaderLine =
      currentSection === "header" &&
      !paragraph.isBullet &&
      (position <= 2 || paragraph.isCentered || looksLikeContactLine(paragraph.text));
    const isSectionHeading =
      !shouldTreatAsHeaderLine && (paragraph.isHeadingStyle || isLikelySectionLabel(paragraph.text));
    const classified = {
      ...paragraph,
      section: currentSection,
      type: "locked",
      editable: false,
      fieldId: "",
      contextHint: "",
    };

    if (isSectionHeading) {
      currentSection = sectionLabel || currentSection;
      currentExperienceHeading = "";
      classified.section = currentSection;
      classified.type = "section_heading";
      return classified;
    }

    classified.section = currentSection;

    if (currentSection === "header") {
      if (looksLikeContactLine(paragraph.text)) {
        classified.type = "header_contact";
        return classified;
      }

      if (position === 0 || (paragraph.isCentered && paragraph.wordCount <= 5 && !/\|/.test(paragraph.text))) {
        classified.type = "header_name";
        return classified;
      }

      headerLineCount += 1;
      classified.type = "header_summary";
      classified.editable = true;
      classified.fieldId = `header_summary_${headerLineCount}`;
      return classified;
    }

    if (currentSection === "professional_experience" || currentSection === "experience") {
      if (paragraph.isBullet) {
        classified.type = "experience_bullet";
        classified.editable = true;
        classified.fieldId = nextFieldId(counters, "experience_bullet");
        classified.contextHint = currentExperienceHeading;
        return classified;
      }

      if (isLikelyExperienceHeading(paragraph.text, paragraph)) {
        currentExperienceHeading = paragraph.text;
        classified.type = "experience_heading";
        return classified;
      }

      classified.type = "experience_line";
      classified.editable = true;
      classified.fieldId = nextFieldId(counters, "experience_line");
      classified.contextHint = currentExperienceHeading;
      return classified;
    }

    if (currentSection === "core_skills" || currentSection === "skills") {
      classified.type = "skills_line";
      classified.editable = true;
      classified.fieldId = nextFieldId(counters, "skills_line");
      return classified;
    }

    if (currentSection === "professional_summary" || currentSection === "summary") {
      classified.type = "summary_line";
      classified.editable = true;
      classified.fieldId = nextFieldId(counters, "summary_line");
      return classified;
    }

    if (currentSection.includes("project")) {
      if (paragraph.isBullet) {
        classified.type = "project_bullet";
        classified.editable = true;
        classified.fieldId = nextFieldId(counters, "project_bullet");
      } else {
        classified.type = "project_line";
        classified.editable = true;
        classified.fieldId = nextFieldId(counters, "project_line");
      }
      return classified;
    }

    if (currentSection === "education" || currentSection === "certifications") {
      classified.type = `${currentSection}_line`;
      return classified;
    }

    if (paragraph.isBullet) {
      classified.type = "general_bullet";
      classified.editable = true;
      classified.fieldId = nextFieldId(counters, "general_bullet");
      return classified;
    }

    classified.type = "general_line";
    classified.editable = true;
    classified.fieldId = nextFieldId(counters, "general_line");
    return classified;
  });
}

function buildTemplateDrivenParagraphsXml(resume, templates) {
  const paragraphs = [];

  if (resume.candidateName) {
    paragraphs.push(buildParagraphXml(templates.name, [{ text: resume.candidateName }]));
  }

  if (resume.headline) {
    paragraphs.push(buildParagraphXml(templates.contact, [{ text: resume.headline }]));
  }

  if (resume.contactLine) {
    paragraphs.push(buildParagraphXml(templates.contact, [{ text: resume.contactLine }]));
  }

  if (resume.summary) {
    paragraphs.push(buildParagraphXml(templates.sectionHeading, [{ text: "Professional Summary" }]));
    paragraphs.push(buildParagraphXml(templates.body, [{ text: resume.summary }]));
  }

  if (resume.skills.length) {
    paragraphs.push(buildParagraphXml(templates.sectionHeading, [{ text: "Core Skills" }]));
    paragraphs.push(buildParagraphXml(templates.body, [{ text: resume.skills.join(" | ") }]));
  }

  if (resume.experience.length) {
    paragraphs.push(
      buildParagraphXml(templates.sectionHeading, [{ text: "Professional Experience" }]),
    );

    for (const item of resume.experience) {
      const leftText = [item.title, item.company].filter(Boolean).join(" | ");
      const rightText = [item.location, item.dates].filter(Boolean).join(" | ");
      paragraphs.push(
        buildParagraphXml(templates.jobHeading, [
          { text: leftText || item.company || item.title || "" },
          ...(rightText ? [{ tab: true }, { text: rightText }] : []),
        ]),
      );

      for (const bullet of item.bullets) {
        paragraphs.push(buildParagraphXml(templates.bullet, [{ text: bullet }]));
      }
    }
  }

  if (resume.projects.length) {
    paragraphs.push(buildParagraphXml(templates.sectionHeading, [{ text: "Selected Projects" }]));

    for (const project of resume.projects) {
      if (project.name) {
        paragraphs.push(buildParagraphXml(templates.compact, [{ text: project.name }]));
      }

      if (project.details) {
        paragraphs.push(buildParagraphXml(templates.body, [{ text: project.details }]));
      }

      for (const bullet of project.bullets) {
        paragraphs.push(buildParagraphXml(templates.bullet, [{ text: bullet }]));
      }
    }
  }

  if (resume.education.length) {
    paragraphs.push(buildParagraphXml(templates.sectionHeading, [{ text: "Education" }]));

    for (const item of resume.education) {
      const leftText = [item.credential, item.institution].filter(Boolean).join(" | ");
      const rightText = item.dates || "";
      paragraphs.push(
        buildParagraphXml(templates.jobHeading, [
          { text: leftText || item.institution || item.credential || "" },
          ...(rightText ? [{ tab: true }, { text: rightText }] : []),
        ]),
      );

      for (const detail of item.details) {
        paragraphs.push(buildParagraphXml(templates.bullet, [{ text: detail }]));
      }
    }
  }

  if (resume.certifications.length) {
    paragraphs.push(buildParagraphXml(templates.sectionHeading, [{ text: "Certifications" }]));
    for (const certification of resume.certifications) {
      paragraphs.push(buildParagraphXml(templates.bullet, [{ text: certification }]));
    }
  }

  for (const section of resume.additionalSections) {
    if (!section.title || !section.items.length) {
      continue;
    }

    paragraphs.push(buildParagraphXml(templates.sectionHeading, [{ text: section.title }]));
    for (const item of section.items) {
      paragraphs.push(buildParagraphXml(templates.bullet, [{ text: item }]));
    }
  }

  return paragraphs.filter(Boolean);
}

function buildParagraphXml(template, parts) {
  const normalizedParts = Array.isArray(parts) ? parts : [{ text: String(parts || "") }];
  const pPr = template?.pPr || "";
  const rPr = template?.rPr || "";
  const runsXml = normalizedParts
    .map((part) => {
      if (part.tab) {
        return "<w:r><w:tab/></w:r>";
      }

      const text = String(part.text || "");
      if (!text) {
        return "";
      }

      return `<w:r>${rPr}${buildTextNodeXml(text)}</w:r>`;
    })
    .join("");

  if (!runsXml) {
    return "";
  }

  return `<w:p>${pPr}${runsXml}</w:p>`;
}

function buildTextNodeXml(text) {
  const escaped = escapeXml(text);
  const preserveSpace = /^\s|\s$|\s{2,}/.test(text);
  return `<w:t${preserveSpace ? ' xml:space="preserve"' : ""}>${escaped}</w:t>`;
}

function normalizeExperience(value) {
  if (!Array.isArray(value)) {
    return [];
  }

  return value
    .map((item) => ({
      company: String(item?.company || "").trim(),
      title: String(item?.title || "").trim(),
      location: String(item?.location || "").trim(),
      dates: String(item?.dates || "").trim(),
      bullets: normalizeStringArray(item?.bullets),
    }))
    .filter((item) => item.company || item.title || item.bullets.length);
}

function normalizeProjects(value) {
  if (!Array.isArray(value)) {
    return [];
  }

  return value
    .map((item) => ({
      name: String(item?.name || "").trim(),
      details: String(item?.details || "").trim(),
      bullets: normalizeStringArray(item?.bullets),
    }))
    .filter((item) => item.name || item.details || item.bullets.length);
}

function normalizeEducation(value) {
  if (!Array.isArray(value)) {
    return [];
  }

  return value
    .map((item) => ({
      institution: String(item?.institution || "").trim(),
      credential: String(item?.credential || "").trim(),
      dates: String(item?.dates || "").trim(),
      details: normalizeStringArray(item?.details),
    }))
    .filter((item) => item.institution || item.credential || item.details.length);
}

function normalizeAdditionalSections(value) {
  if (!Array.isArray(value)) {
    return [];
  }

  return value
    .map((item) => ({
      title: String(item?.title || "").trim(),
      items: normalizeStringArray(item?.items),
    }))
    .filter((item) => item.title || item.items.length);
}

function normalizeStringArray(value) {
  if (!Array.isArray(value)) {
    return [];
  }

  return value
    .map((item) => String(item).trim())
    .filter(Boolean);
}

function buildSuggestedFileName(companyName, roleTitle) {
  const companySlug = slugify(companyName) || "company";
  const roleSlug = slugify(roleTitle) || "role";
  return `resume-${companySlug}-${roleSlug}.docx`;
}

function slugify(value) {
  return String(value || "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "");
}

function isLikelySectionLabel(text) {
  const normalized = String(text || "").trim();
  return (
    normalized.length > 0 &&
    normalized.length <= 40 &&
    /^[A-Z][A-Za-z/& ]+$/.test(normalized) &&
    normalized.split(/\s+/).length <= 4
  );
}

function normalizeSectionLabel(text) {
  const normalized = String(text || "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "_")
    .replace(/^_+|_+$/g, "");

  if (!normalized) {
    return "";
  }

  if (normalized.includes("professional_experience")) {
    return "professional_experience";
  }

  if (normalized.includes("core_skills")) {
    return "core_skills";
  }

  if (normalized.includes("summary")) {
    return "professional_summary";
  }

  return normalized;
}

function nextFieldId(counters, prefix) {
  const nextValue = (counters.get(prefix) || 0) + 1;
  counters.set(prefix, nextValue);
  return `${prefix}_${nextValue}`;
}

function looksLikeContactLine(text) {
  const value = String(text || "").toLowerCase();
  return (
    value.includes("@") ||
    value.includes("linkedin") ||
    value.includes("github") ||
    /(?:\+?\d[\d\s().-]{6,}\d)/.test(value)
  );
}

function isLikelyExperienceHeading(text, paragraph) {
  const value = String(text || "").trim();
  return (
    Boolean(value) &&
    !paragraph.isBullet &&
    (paragraph.hasTabStop ||
      paragraph.hasTabCharacter ||
      /\|/.test(value) ||
      /\b(?:present|current|20\d{2}|19\d{2})\b/i.test(value))
  );
}

function shouldForceRefinement(type) {
  return ["header_summary", "skills_line", "experience_bullet", "experience_line"].includes(type);
}

function chunkArray(items, size) {
  const result = [];
  for (let index = 0; index < items.length; index += size) {
    result.push(items.slice(index, index + size));
  }
  return result;
}

function buildJobFitReport({ parsed, sourceParagraphs = [] }) {
  const originalByIndex = new Map(sourceParagraphs.map((paragraph) => [paragraph.index, paragraph]));
  const changedFields = Array.isArray(parsed.rewrites)
    ? parsed.rewrites
        .map((rewrite) => {
          const original = originalByIndex.get(rewrite.index);
          if (!original) {
            return null;
          }

          const before = normalizeWhitespace(original.text);
          const after = normalizeWhitespace(rewrite.text);
          if (!before || !after || before === after) {
            return null;
          }

          return {
            fieldId: rewrite.fieldId || original.fieldId || "",
            type: original.type || "field",
            section: original.section || "",
            contextHint: original.contextHint || "",
            matchedJobTerms: original.matchedJobTerms || [],
            jobMatchScore: original.jobMatchScore || 0,
            before,
            after,
          };
        })
        .filter(Boolean)
        .sort((left, right) => (right.jobMatchScore || 0) - (left.jobMatchScore || 0))
    : [];

  return {
    overview: parsed.summary,
    matchedKeywords: parsed.keywordMatches.slice(0, 8),
    changedFieldCount: changedFields.length,
    changedBulletCount: changedFields.filter((field) => field.type.includes("bullet")).length,
    highlights: changedFields.slice(0, 6).map((field) => ({
      label: formatFieldLabel(field),
      reason: explainFieldImprovement(field, parsed.keywordMatches),
      before: field.before,
      after: field.after,
    })),
  };
}

function formatFieldLabel(field) {
  if (field.type === "header_summary") {
    return "Headline";
  }

  if (field.type === "summary_line") {
    return "Professional Summary";
  }

  if (field.type === "skills_line") {
    return "Core Skills";
  }

  if (field.type === "experience_bullet") {
    return field.contextHint ? `Experience Bullet: ${field.contextHint}` : "Experience Bullet";
  }

  if (field.type === "experience_line") {
    return field.contextHint ? `Experience Line: ${field.contextHint}` : "Experience Line";
  }

  return field.section ? toTitleCase(field.section.replace(/_/g, " ")) : "Resume Field";
}

function explainFieldImprovement(field, keywordMatches) {
  const gainedKeywords = [...new Set([...(field.matchedJobTerms || []), ...keywordMatches])].filter(
    (keyword) =>
      containsIgnoreCase(field.after, keyword) && !containsIgnoreCase(field.before, keyword),
  );

  if (gainedKeywords.length) {
    return `Reinforces JD language around ${gainedKeywords.slice(0, 3).join(", ")}.`;
  }

  if (field.type === "header_summary") {
    return "Sharpens the top-line positioning so the role fit is clearer immediately.";
  }

  if (field.type === "skills_line") {
    return "Prioritizes the skills that matter most for the target role.";
  }

  if (field.type === "experience_bullet") {
    return "Makes the bullet more role-aligned and outcome-oriented for the target job.";
  }

  if (field.type === "experience_line") {
    return "Improves how the experience is framed against the target role.";
  }

  return "Improves alignment with the job description.";
}

function containsIgnoreCase(text, fragment) {
  return normalizeWhitespace(text).toLowerCase().includes(normalizeWhitespace(fragment).toLowerCase());
}

function applyRewriteQualityGates({ sourceParagraphs, rewrites, keywordMatches }) {
  const originalByIndex = new Map(sourceParagraphs.map((paragraph) => [paragraph.index, paragraph]));

  return rewrites.map((rewrite) => {
    const original = originalByIndex.get(rewrite.index);
    if (!original) {
      return rewrite;
    }

    const acceptedText = selectAcceptedRewrite({
      originalText: original.text,
      rewrittenText: rewrite.text,
      type: original.type,
      keywordMatches: [...(original.matchedJobTerms || []), ...keywordMatches],
      jobMatchScore: original.jobMatchScore || 0,
    });

    return {
      ...rewrite,
      text: acceptedText,
    };
  });
}

function selectAcceptedRewrite({ originalText, rewrittenText, type, keywordMatches, jobMatchScore }) {
  const before = normalizeWhitespace(originalText);
  const after = normalizeWhitespace(rewrittenText);

  if (!after || before === after) {
    return originalText;
  }

  if (isCosmeticOnlyChange(before, after)) {
    return originalText;
  }

  if (removesQuantifiedEvidence(before, after)) {
    return originalText;
  }

  const keywordGain = countKeywordGain(before, after, keywordMatches);
  const alignmentGain = jobAlignmentDelta(before, after, keywordMatches);
  const beforeSpecificity = specificityScore(before);
  const afterSpecificity = specificityScore(after);

  if (afterSpecificity < beforeSpecificity * 0.78 && keywordGain === 0 && alignmentGain <= 0) {
    return originalText;
  }

  if ((type === "experience_bullet" || type === "experience_line") && isGenericRewrite(after)) {
    if (keywordGain === 0 || afterSpecificity <= beforeSpecificity) {
      return originalText;
    }
  }

  if ((type === "experience_bullet" || type === "skills_line" || type === "header_summary") && jobMatchScore >= 8) {
    if (alignmentGain < 0 || (alignmentGain === 0 && afterSpecificity < beforeSpecificity)) {
      return originalText;
    }
  }

  return rewrittenText;
}

function isCosmeticOnlyChange(before, after) {
  return normalizeForMeaningComparison(before) === normalizeForMeaningComparison(after);
}

function normalizeForMeaningComparison(text) {
  const standardized = standardizeSpellingVariants(String(text || "").toLowerCase());
  return standardized.replace(/[^a-z0-9]+/g, "");
}

function standardizeSpellingVariants(text) {
  return String(text || "")
    .replace(/\butilising\b/g, "utilizing")
    .replace(/\boptimisation\b/g, "optimization")
    .replace(/\boptimise\b/g, "optimize")
    .replace(/\bmodernised\b/g, "modernized")
    .replace(/\bbehaviour\b/g, "behavior")
    .replace(/\borganisation\b/g, "organization");
}

function removesQuantifiedEvidence(before, after) {
  const beforeNumbers = extractNumberTokens(before);
  const afterNumbers = extractNumberTokens(after);

  return beforeNumbers.some((token) => !afterNumbers.includes(token));
}

function extractNumberTokens(text) {
  return [...String(text || "").matchAll(/\$?\d+(?:\.\d+)?(?:m|bn|k|x|%)?/gi)].map((match) =>
    match[0].toLowerCase(),
  );
}

function countKeywordGain(before, after, keywordMatches = []) {
  return keywordMatches.filter(
    (keyword) => containsIgnoreCase(after, keyword) && !containsIgnoreCase(before, keyword),
  ).length;
}

function jobAlignmentDelta(before, after, keywordMatches = []) {
  return countKeywordGain(before, after, keywordMatches) - countKeywordGain(after, before, keywordMatches);
}

function specificityScore(text) {
  const lower = String(text || "").toLowerCase();
  const words = lower.match(/[a-z0-9.+#/-]+/g) || [];
  const contentWords = words.filter((word) => word.length > 4 && !COMMON_STOPWORDS.has(word));
  const metrics = extractNumberTokens(text);
  const importantTerms = extractImportantTerms(text);
  return new Set([...contentWords, ...metrics, ...importantTerms]).size;
}

function extractImportantTerms(text) {
  return [...String(text || "").matchAll(/\b(?:[A-Z]{2,}|[A-Z][a-zA-Z0-9.+#/-]+(?:\s+[A-Z][a-zA-Z0-9.+#/-]+)*)\b/g)]
    .map((match) => match[0].trim().toLowerCase())
    .filter((term) => term.length > 2);
}

function isGenericRewrite(text) {
  const normalized = String(text || "").toLowerCase();
  return GENERIC_REWRITE_PHRASES.some((phrase) => normalized.includes(phrase));
}

function toTitleCase(text) {
  return String(text || "")
    .split(/\s+/)
    .map((word) => (word ? `${word[0].toUpperCase()}${word.slice(1)}` : word))
    .join(" ");
}

const COMMON_STOPWORDS = new Set([
  "about",
  "across",
  "after",
  "also",
  "and",
  "into",
  "through",
  "their",
  "there",
  "using",
  "with",
  "from",
  "that",
  "this",
  "were",
  "have",
  "has",
  "been",
  "into",
  "while",
  "where",
  "which",
  "drive",
  "driven",
  "delivered",
  "improved",
  "improving",
  "leading",
]);

const GENERIC_REWRITE_PHRASES = [
  "actionable insights to drive growth",
  "process improvements",
  "data-driven decision-making",
  "significant cost savings",
  "streamlining business unit alignment",
  "drive growth",
  "enhancing productivity",
];

function escapeXml(value) {
  return String(value || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function decodeXmlEntities(value) {
  return String(value || "")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

function buildJobProfile(jobDescription) {
  const normalizedJobText = normalizeWhitespace(jobDescription);
  const segments = splitIntoScoredJobSegments(normalizedJobText);
  const phraseWeights = new Map();

  for (const segment of segments) {
    const phrases = extractJobPhrases(segment.text);
    for (const phrase of phrases) {
      phraseWeights.set(phrase, (phraseWeights.get(phrase) || 0) + segment.weight + phraseScoreBonus(phrase));
    }
  }

  const priorityTerms = [...phraseWeights.entries()]
    .sort((left, right) => right[1] - left[1] || right[0].length - left[0].length)
    .slice(0, 18)
    .map(([term]) => term);

  return {
    normalizedJobText,
    priorityTerms,
  };
}

function splitIntoScoredJobSegments(jobDescription) {
  const rawSegments = String(jobDescription || "")
    .split(/\n+|(?<=[.!?])\s+/)
    .map((segment) => normalizeWhitespace(segment))
    .filter(Boolean);

  return rawSegments.map((segment) => ({
    text: segment,
    weight: detectJobSegmentWeight(segment),
  }));
}

function detectJobSegmentWeight(segment) {
  const lower = String(segment || "").toLowerCase();
  let weight = 1;

  if (
    lower.includes("requirement") ||
    lower.includes("qualification") ||
    lower.includes("what you will do") ||
    lower.includes("responsibilit") ||
    lower.includes("must have") ||
    lower.includes("preferred")
  ) {
    weight += 2;
  }

  if (/\b(?:python|sql|react|node|aws|azure|gcp|machine learning|data science|analytics|product|leadership)\b/i.test(lower)) {
    weight += 1;
  }

  return weight;
}

function extractJobPhrases(text) {
  const normalized = normalizeWhitespace(text).toLowerCase();
  const phrases = new Set();
  const importantTerms = extractImportantTerms(text).map((term) => term.toLowerCase());
  const words = normalized.match(/[a-z0-9.+#/-]+/g) || [];
  const filteredWords = words.filter((word) => word.length > 2 && !COMMON_STOPWORDS.has(word));

  for (const term of importantTerms) {
    if (term.length > 2 && !COMMON_STOPWORDS.has(term)) {
      phrases.add(term);
    }
  }

  for (let index = 0; index < filteredWords.length; index += 1) {
    const unigram = filteredWords[index];
    if (isUsefulJobPhrase(unigram)) {
      phrases.add(unigram);
    }

    const bigram = filteredWords.slice(index, index + 2).join(" ");
    if (isUsefulJobPhrase(bigram)) {
      phrases.add(bigram);
    }

    const trigram = filteredWords.slice(index, index + 3).join(" ");
    if (isUsefulJobPhrase(trigram)) {
      phrases.add(trigram);
    }
  }

  return [...phrases];
}

function isUsefulJobPhrase(phrase) {
  const value = normalizeWhitespace(phrase);
  if (!value) {
    return false;
  }

  const words = value.split(" ");
  if (words.length === 1) {
    return value.length > 3;
  }

  if (words.length > 3) {
    return false;
  }

  return words.every((word) => word.length > 2 && !COMMON_STOPWORDS.has(word));
}

function phraseScoreBonus(phrase) {
  let score = 0;

  if (phrase.includes(" ")) {
    score += 2;
  }

  if (/[+#/.0-9]/.test(phrase) || phrase === phrase.toUpperCase()) {
    score += 1;
  }

  return score;
}

function enrichParagraphsForJob(sourceParagraphs, jobProfile) {
  return sourceParagraphs.map((paragraph) => {
    const matchedJobTerms = matchTermsAgainstText(paragraph.text, jobProfile.priorityTerms).slice(0, 6);
    const jobMatchScore = scoreTextAgainstJob(paragraph.text, jobProfile.priorityTerms);

    return {
      ...paragraph,
      matchedJobTerms,
      jobMatchScore,
      jobMatchLabel: describeJobMatch(jobMatchScore),
    };
  });
}

function scoreTextAgainstJob(text, priorityTerms) {
  const matches = matchTermsAgainstText(text, priorityTerms);
  return matches.reduce((score, term) => score + (term.includes(" ") ? 3 : 1), 0);
}

function matchTermsAgainstText(text, priorityTerms = []) {
  return priorityTerms.filter((term) => containsIgnoreCase(text, term));
}

function describeJobMatch(score) {
  if (score >= 10) {
    return "high";
  }

  if (score >= 4) {
    return "medium";
  }

  return "low";
}

function formatPriorityTerms(jobProfile) {
  if (!jobProfile?.priorityTerms?.length) {
    return "- none identified";
  }

  return jobProfile.priorityTerms.slice(0, 12).map((term) => `- ${term}`).join("\n");
}

function buildDeterministicJobInsights({ jobDescription, resumeText, sourceParagraphs = [] }) {
  const jobProfile = buildJobProfile(jobDescription);
  const resumeCorpus = [resumeText, ...sourceParagraphs.map((paragraph) => paragraph.text)].join(" ");
  const matchedKeywords = matchTermsAgainstText(resumeCorpus, jobProfile.priorityTerms).slice(0, 10);
  const missingTerms = jobProfile.priorityTerms
    .filter((term) => !containsIgnoreCase(resumeCorpus, term))
    .slice(0, 6);

  return {
    keywordMatches: matchedKeywords,
    gaps: missingTerms.map((term) => `No direct resume evidence for ${term}.`),
    suggestedChanges: missingTerms.map((term) => `Add stronger evidence for ${term} if your background supports it.`),
  };
}

function mergeDeterministicJobInsights(parsed, deterministicInsights) {
  parsed.keywordMatches = mergeUniqueStrings(parsed.keywordMatches, deterministicInsights.keywordMatches, 12);
  parsed.gaps = mergeUniqueStrings(parsed.gaps, deterministicInsights.gaps, 8);
  parsed.suggestedChanges = mergeUniqueStrings(
    parsed.suggestedChanges,
    deterministicInsights.suggestedChanges,
    8,
  );
}

function buildDeterministicResumeReview({ resumeText, sourceParagraphs = [], jobProfile }) {
  const resumeLines = String(resumeText || "")
    .split(/\n+/)
    .map((line) => normalizeWhitespace(line))
    .filter(Boolean);
  const bullets = sourceParagraphs.filter((paragraph) => paragraph.type?.includes("bullet"));
  const bulletText = bullets.length ? bullets.map((bullet) => bullet.text) : resumeLines;
  const matchedKeywords = matchTermsAgainstText(resumeText, jobProfile.priorityTerms);
  const missingKeywords = jobProfile.priorityTerms.filter((term) => !containsIgnoreCase(resumeText, term));
  const metricsCount = countMetricBullets(bulletText);
  const strongBullets = bulletText.filter((line) => specificityScore(line) >= 6).length;
  const genericBullets = bulletText.filter((line) => isGenericRewrite(line)).length;
  const sectionCoverage = countSectionCoverage(resumeText);

  const coverageRatio = safeRatio(matchedKeywords.length, Math.max(jobProfile.priorityTerms.length, 1));
  const metricsRatio = safeRatio(metricsCount, Math.max(bulletText.length, 1));
  const strongBulletRatio = safeRatio(strongBullets, Math.max(bulletText.length, 1));
  const genericRatio = safeRatio(genericBullets, Math.max(bulletText.length, 1));

  const jobMatchScore = clampScore(45 + coverageRatio * 45 - missingKeywords.length * 0.8);
  const evidenceScore = clampScore(42 + metricsRatio * 28 + strongBulletRatio * 24);
  const clarityScore = clampScore(70 + computeSentenceClarityDelta(resumeLines) - genericRatio * 18);
  const atsScore = clampScore(55 + sectionCoverage * 7 + coverageRatio * 15);
  const overallScore = clampScore(
    jobMatchScore * 0.35 + evidenceScore * 0.25 + clarityScore * 0.2 + atsScore * 0.2,
  );

  const strengths = [];
  const risks = [];
  const recommendations = [];

  if (matchedKeywords.length >= 5) {
    strengths.push(`Strong keyword overlap with the job description around ${matchedKeywords.slice(0, 4).join(", ")}.`);
  } else {
    risks.push("Resume is not surfacing enough of the target job language in the strongest sections.");
    recommendations.push("Strengthen the headline, summary, and top bullets with the most relevant job-specific terms you can support.");
  }

  if (metricsCount >= 4) {
    strengths.push("Resume includes quantified evidence, which makes claims more credible.");
  } else {
    risks.push("Too few bullets show quantified business impact or measurable outcomes.");
    recommendations.push("Add more metrics, percentages, money impact, scale, or time saved where your experience supports it.");
  }

  if (sectionCoverage >= 3) {
    strengths.push("Resume has recognizable sections that should read reasonably well in ATS systems.");
  } else {
    risks.push("Section structure looks thin, which can make ATS parsing and recruiter scanning weaker.");
    recommendations.push("Use clear sections like Professional Summary, Core Skills, Professional Experience, and Education.");
  }

  if (genericBullets > 0) {
    risks.push("Some lines are still too generic and do not show enough specific proof.");
    recommendations.push("Replace broad claims with concrete achievements, tools used, and outcomes delivered.");
  }

  return {
    overallScore,
    jobMatchScore,
    evidenceScore,
    clarityScore,
    atsScore,
    verdict: buildResumeVerdict(overallScore, jobMatchScore),
    strengths: strengths.slice(0, 5),
    risks: risks.slice(0, 5),
    recommendations: recommendations.slice(0, 6),
    priorityKeywords: matchedKeywords.slice(0, 8),
    missingKeywords: missingKeywords.slice(0, 8),
  };
}

function mergeResumeReviews(modelReview, deterministicReview) {
  return {
    overallScore: blendScores(modelReview.overallScore, deterministicReview.overallScore),
    jobMatchScore: blendScores(modelReview.jobMatchScore, deterministicReview.jobMatchScore),
    evidenceScore: blendScores(modelReview.evidenceScore, deterministicReview.evidenceScore),
    clarityScore: blendScores(modelReview.clarityScore, deterministicReview.clarityScore),
    atsScore: blendScores(modelReview.atsScore, deterministicReview.atsScore),
    verdict: modelReview.verdict || deterministicReview.verdict,
    strengths: mergeUniqueStrings(modelReview.strengths, deterministicReview.strengths, 6),
    risks: mergeUniqueStrings(modelReview.risks, deterministicReview.risks, 6),
    recommendations: mergeUniqueStrings(
      modelReview.recommendations,
      deterministicReview.recommendations,
      6,
    ),
    priorityKeywords: mergeUniqueStrings(
      modelReview.priorityKeywords,
      deterministicReview.priorityKeywords,
      10,
    ),
    missingKeywords: mergeUniqueStrings(
      modelReview.missingKeywords,
      deterministicReview.missingKeywords,
      10,
    ),
  };
}

function blendScores(modelScore, deterministicScore) {
  return clampScore(modelScore * 0.55 + deterministicScore * 0.45);
}

function clampScore(value) {
  const numeric = Number(value);
  if (!Number.isFinite(numeric)) {
    return 0;
  }
  return Math.max(0, Math.min(100, Math.round(numeric)));
}

function countMetricBullets(lines = []) {
  return lines.filter((line) => extractNumberTokens(line).length > 0).length;
}

function countSectionCoverage(text) {
  const lower = String(text || "").toLowerCase();
  return [
    "summary",
    "skills",
    "experience",
    "education",
    "project",
    "certification",
  ].filter((term) => lower.includes(term)).length;
}

function computeSentenceClarityDelta(lines = []) {
  const averageLength =
    lines.reduce((total, line) => total + (line.split(/\s+/).filter(Boolean).length || 0), 0) /
    Math.max(lines.length, 1);

  if (averageLength <= 18) {
    return 12;
  }

  if (averageLength <= 28) {
    return 6;
  }

  if (averageLength <= 38) {
    return 0;
  }

  return -10;
}

function safeRatio(value, total) {
  if (!total) {
    return 0;
  }
  return value / total;
}

function buildResumeVerdict(overallScore, jobMatchScore) {
  if (overallScore >= 82 && jobMatchScore >= 78) {
    return "Strong resume for this job. It already shows solid alignment and should benefit from targeted polishing rather than a full rewrite.";
  }

  if (overallScore >= 68) {
    return "Promising resume, but it still needs sharper job-specific positioning and stronger evidence in the most visible sections.";
  }

  return "Resume has useful raw material, but it currently undersells fit for this job and needs more targeted rewriting before it is competitive.";
}

function mergeUniqueStrings(primary = [], secondary = [], limit = 12) {
  const merged = [];
  for (const item of [...(primary || []), ...(secondary || [])]) {
    const normalized = normalizeWhitespace(item).toLowerCase();
    if (!normalized || merged.some((existing) => normalizeWhitespace(existing).toLowerCase() === normalized)) {
      continue;
    }
    merged.push(String(item).trim());
    if (merged.length >= limit) {
      break;
    }
  }
  return merged;
}

function normalizeWhitespace(value) {
  return String(value || "")
    .replace(/\u00a0/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}
