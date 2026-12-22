# Office Artifact Grader

A React + TypeScript tool that checks AI-generated Word, Excel and PowerPoint files for the
mistakes that make them unusable, before a person sends them on. Files are parsed in the
browser (OOXML is a ZIP of XML parts, read here with JSZip and `DOMParser`); nothing is
uploaded. An optional Claude review covers what rules can't catch.

## What it checks

| File | Checks |
|---|---|
| All | Placeholder text (`[insert …]`, `{{var}}`, TODO/TBD, lorem ipsum), pasted chatbot text ("Certainly! Here is…", "As an AI…", "I hope this helps"), broken cross-references (`Error! Reference source not found`) |
| Word | Heading levels that skip (H1 → H3), long documents with no heading styles, duplicated paragraphs, very long paragraphs, runs of blank paragraphs, empty documents |
| Excel | Error values (`#DIV/0!`, `#REF!` …), **formulas that break their column's pattern** (compared in relative R1C1 form, so `=B2*C2` and `=B3*C3` match and `=B6*C5` does not), hard-coded numbers sitting between formulas, numbers stored as text, formulas with no saved result, empty sheets |
| PowerPoint | Missing slide titles, empty slides, text-heavy slides, too many bullets, fonts below 12 pt, duplicate titles |

Each finding is an error, a warning or a note, and the score is 100 minus weighted
penalties (10 / 4 / 1), with a letter grade.

**Claude review (optional):** sends the extracted text, the stated purpose and the automated
findings to `claude-opus-5-5` with a JSON schema, and returns 1-5 scores for accuracy,
completeness, structure and tone plus located issues with suggested fixes. The response is
validated with Zod. The API key stays in memory for the tab.

**Export:** a Markdown or JSON report with every finding and the review.

## Run it

```bash
npm install
npm run dev      # http://localhost:5173
npm test         # Vitest: parser, every check, real-file fixtures, report, mocked Claude review
npm run build
```

The three sample buttons build small files with planted problems in memory, so the app can
be tried without your own files. The parser is also tested against files written by
python-docx and openpyxl.

## Layout

| Path | What it does |
|---|---|
| `src/lib/parse.ts` | OOXML → plain model (paragraphs and styles, cells and formulas, slides and fonts) |
| `src/lib/checks.ts` | The rules and the scoring |
| `src/lib/report.ts` | Plain-text rendering and the Markdown report |
| `src/lib/claude.ts` | Claude review with structured outputs |
| `src/lib/samples.ts` | In-memory OOXML builders used by the samples and tests |

Limits: old binary formats (.doc, .xls, .ppt) are not read, and charts, images and comments
are not inspected.
