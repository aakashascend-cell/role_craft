# RoleCraft

RoleCraft is a React + Express app that tailors resumes to a target job description using a local Ollama model. It preserves as much of the original resume structure as possible, generates a polished Word document, and includes a resume quality review flow.

## Features

- Upload a resume in `PDF`, `DOCX`, `TXT`, or `MD`
- Or paste resume text directly into the app
- Paste a target job description
- Generate a tailored `.docx` resume
- Review resume quality against the target role
- Adjust model, writing tone, and focus area from the UI
- Run everything against a local Ollama model

## Tech Stack

- React + Vite frontend
- Express backend
- Ollama for local LLM inference
- `docx` for Word document generation
- `pdf-parse` and `mammoth` for text extraction

## Prerequisites

1. Install [Ollama](https://ollama.com/)
2. Pull a model, for example:

```bash
ollama pull qwen3:8b
```

## Local Setup

```bash
npm install
cp .env.example .env
npm run dev
```

Default local URLs:

- Frontend: `http://localhost:5173`
- API: `http://localhost:3001`

## Environment

Update `.env` with the model and Ollama server you want to use:

```env
OLLAMA_URL=http://127.0.0.1:11434
OLLAMA_MODEL=qwen3:8b
```

## Scripts

```bash
npm run dev
npm run build
npm run start
```

## Privacy Notes

- Do not commit your real `.env`
- Do not commit real resumes, job descriptions, or generated outputs with personal information
- Use `.env.example` as the public template for required configuration

## Publishing This Repo

Before making the repo public:

- review `git status`
- confirm no personal resumes or generated `.docx` files are tracked
- confirm `.env` is not tracked
- check git history if secrets or private files were ever committed in the past

## License

This project is licensed under the MIT License. See [LICENSE](./LICENSE).
