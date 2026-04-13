# Resume Curator

A React + Express web application that helps tailor a resume to a job description using a local AI model served through Ollama and returns a formatted `.docx` file.

## What it does

- Upload a resume in `PDF`, `DOCX`, `TXT`, or `MD`
- Or paste resume text directly into the app
- Paste a target job description
- Generate:
  - a final formatted resume in `.docx`
  - matched keywords
  - likely gaps
  - suggested changes
  - a company and role specific download filename

## Tech stack

- React + Vite frontend
- Express backend
- Ollama for local LLM inference
- `docx` for Word document generation
- `pdf-parse` and `mammoth` for resume text extraction

## Prerequisites

1. Install [Ollama](https://ollama.com/)
2. Pull a local model, for example:

```bash
ollama pull qwen3:8b
```

## Setup

```bash
npm install
cp .env.example .env
npm run dev
```

The frontend runs at `http://localhost:5173` and the API runs at `http://localhost:3001`.

## Notes

- The app is designed to keep resume changes grounded in the original content and avoid inventing experience.
- The default local model is `qwen3:8b`, with stricter JSON-schema outputs and conservative generation settings to improve field-by-field resume edits.
- If you upload a `.docx`, the app now first tries to edit the original document in place so the source structure stays intact.
- If in-place editing is not possible, the app makes a best-effort attempt to reuse the source document's layout and paragraph styles as a template.
- If template reuse fails or the source is not a `.docx`, the app falls back to a rebuilt `.docx` layout.
- The frontend now provides dropdowns for model choice, writing tone, and focus area so the common settings are easier to use consistently.
