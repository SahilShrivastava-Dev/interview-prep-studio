# Interview Prep - Webapp

Interactive AI-graded interview trainer built on Next.js 16, Tailwind v4 and
Groq. Pulls all 198 questions out of the three Python cheatsheets in this repo
and serves them with a clean, fast, dark-mode-aware UI.

## Features

- **Dashboard** with stats tiles, streak, recent attempts, track overview.
- **Browse** with full-text search, source / section / difficulty / tag filters.
- **Practice** page that:
  - Shows the question with difficulty / pattern / importance metadata.
  - Lets you type an answer (Cmd/Ctrl+Enter to submit).
  - Sends it to `/api/grade` which calls Groq Llama 3.3 70B in strict JSON
    mode and returns:
    - `accuracy` (0-100)
    - `covered_points` / `missed_points` (drawn from reference key points)
    - `mistakes` (factual errors)
    - `feedback` (2-4 sentences)
    - `follow_up_question` (drill-deeper interviewer prompt)
  - Lets you reveal the reference solution (with code, copy button, syntax
    highlighting) and answer the follow-up.
- **Today** page that renders the 7-day bulletproof plan with per-day
  completion progress.
- **Local-first persistence** - all attempts, scores and streak data live in
  `localStorage` (Zod-validated). No login required.

## Tech stack

- Next.js 16 (App Router, Turbopack)
- Tailwind v4
- Groq SDK (OpenAI-compatible) - default model `llama-3.3-70b-versatile`
- Zod for runtime validation on both API input and LLM output
- next-themes for light / dark / system theme
- sonner for toasts
- react-syntax-highlighter for solution code blocks
- lucide-react for icons

## Getting started

```bash
cd webapp
npm install

# 1. Build the questions JSON from the parent Python files
python scripts/extract_questions.py

# 2. Add your Groq key
cp .env.example .env.local
# edit .env.local, set GROQ_API_KEY=gsk_...

# 3. Run
npm run dev
# open http://localhost:3000
```

## Environment variables

| Variable        | Required | Default                       |
| --------------- | -------- | ----------------------------- |
| `GROQ_API_KEY`  | yes      | -                             |
| `GROQ_MODEL`    | no       | `llama-3.3-70b-versatile`     |

The key is server-side only (never bundled into the client); the grading API
route at `app/api/grade/route.ts` reads `process.env.GROQ_API_KEY`.

## Regenerating questions

Whenever you edit any of the three `*_cheatsheet.py` files in the project root,
re-run:

```bash
python scripts/extract_questions.py
```

This rewrites `public/data/questions.json`. The JSON is imported statically by
the app so a `npm run dev`/`build` after that picks up the new content.

## Deploy on Vercel

```bash
npm i -g vercel
vercel link
vercel env add GROQ_API_KEY        # paste your key
vercel --prod
```

`questions.json` lives under `public/` so it ships with the static bundle and
no runtime DB is needed.

## Folder map

```
webapp/
  app/
    api/grade/route.ts              # Groq-powered grader, Zod-validated
    browse/page.tsx
    practice/[id]/page.tsx
    today/page.tsx
    page.tsx                        # Dashboard
    layout.tsx, globals.css
  components/
    Navbar.tsx, ThemeProvider.tsx, ThemeToggle.tsx
    QuestionCard.tsx, Filters.tsx
    AnswerInput.tsx, GradeReport.tsx, SolutionPanel.tsx
    StatTile.tsx
  lib/
    questions.ts                    # filters, parsers, study-plan helpers
    storage.ts                      # Zod-validated localStorage hooks
    types.ts, utils.ts
  scripts/
    extract_questions.py            # builds public/data/questions.json
  public/
    data/questions.json             # generated artefact
```

## What the grader prompt looks like

System message tells the LLM it is a senior interviewer at Google / Microsoft.
The user message contains:

- the original question text,
- the reference key points (numbered),
- the reference code (if any),
- the candidate answer,
- and an optional prior follow-up question.

The model is forced into JSON mode (`response_format: { type: "json_object" }`)
at temperature `0.2`, output is parsed and validated with a Zod schema. If the
model output fails validation, the API returns 502 with details so the UI can
surface a meaningful error.
