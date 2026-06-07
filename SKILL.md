---
name: tailor-resume
description: Tailor a master resume (.docx) to a specific job description, producing a formatting-preserving, one-page DOCX + PDF customized to the role — WITHOUT fabricating any experience (only reword/reframe existing points and update skills). Includes an ATS keyword gap-check, an optional matching cover letter, and anti-AI-fingerprint / verb-discipline guardrails. Use whenever the user wants to adapt, customize, or tailor their resume for a job application, JD, or company.
---

# Tailor Resume to a Job Description

Adapt the user's master resume to a target job description (JD). The output is a tailored copy
(DOCX + PDF) that keeps the master's exact formatting, fits on one page, and reframes existing
content toward the JD. **Nothing is invented.**

> **Prerequisites:** PowerShell 7+ and **Microsoft Word on Windows** (the build/PDF steps use Word
> COM automation). The analysis scripts (`ats_check`, `ai_fingerprint_scan`) work cross-platform.

## Core rules (non-negotiable)
1. **No fabrication.** Every bullet must be a reworded/reframed version of something already in the
   master resume. Do not add achievements, metrics, tools, or claims the user hasn't confirmed.
2. **Only reword + reprioritize.** You may: rephrase bullets with JD language, reorder bullets to
   lead with the most relevant, condense for space, and update the Skills section with genuinely-held
   skills. When in doubt about whether something is real, **ask** — don't assume.
3. **Preserve formatting.** Build by editing a *copy* of the master via Word COM (scripts below), so
   fonts, tables, section dividers, and layout are retained.
4. **One page** unless the user says otherwise. The auto-fit step handles this.
5. **Sound human, stay accurate.** Follow `reference/style-and-ats-guide.md`: concrete action verbs,
   no scope-inflation, and avoid AI clichés / em-dash overuse. Every output passes the post-gen scan.

## Inputs you need
- **Master resume** (.docx) — the user's own resume. If they don't have one, start from the included
  `templates/resume-template.docx` and have them fill in real details first.
- **Job description** — a file the user points to, pasted text, or a URL (fetch it). If pasted, save
  it to a temp `.txt` so the ATS script can read it.
- **Output folder** — usually a per-company subfolder (e.g. `applications/<company>/`).

## Process

### 1. Read & analyze
- Read the JD and dump the master's paragraphs so you can see exact wording:
  `pwsh <skill>/scripts/dump_resume.ps1 -Path "<master.docx>"`
  (It prints each non-empty paragraph; lines flagged `BOLD`/`~bold` have all/partial bold to preserve.)
- Map the JD's top themes/keywords to the user's existing material. Note genuine matches and any gaps.

### 1.5 ATS gap-check (before drafting)
- Run `pwsh <skill>/scripts/ats_check.ps1 -Resume "<master.docx>" -JD "<jd.txt>"`.
- It prints a coverage % plus PRESENT / MISSING salient JD keywords. For each MISSING term, decide if the
  user *genuinely* has it; if so, plan to work the JD's exact phrasing into a bullet or the Skills line.
  Never add a keyword the user can't back up.

### 2. Ask before building (use AskUserQuestion)
Resolve only things you can't safely default, typically:
- Add a tailored **summary** line at the top? (most JDs benefit)
- Any **gap skills/tools** the JD wants — does the user *genuinely* use them? (only list confirmed ones)
- How to handle **sensitive/over-claimable themes** (e.g. "responsible AI", domains) without overstating.
- **Output**: DOCX only or DOCX + PDF; filename.

### 3. Draft the spec
Read `reference/style-and-ats-guide.md` first, then apply it while writing every bullet/summary
(concrete verbs, no scope-inflation, no clichés, ≤3 em dashes/page, work in the genuine MISSING keywords).
Write a JSON spec (see `reference/example-spec.json`) to a temp file in the output folder, e.g.
`<output folder>/_resume_spec.json`. Key fields:
- `master`, `output` — **use forward slashes** in paths (avoids JSON `\` escaping); the PDF is written
  next to `output` automatically.
- `summary` — optional 2-line summary string (omit/empty to skip). `summaryInsertBefore` (default
  `"EDUCATION"`) is a unique substring of the paragraph the SUMMARY section is inserted before.
- `replacements[]` — each `{ "find": "<unique substring of the ORIGINAL paragraph>", "text":
  "<reworded paragraph>", "bold": ["Word1","Word2"] }`. `find` must uniquely identify one paragraph;
  `bold` (optional) re-bolds those words (e.g. product names). The whole matched paragraph's text is
  replaced and set non-bold, then listed words are re-bolded.
- `skills[]` — each `{ "label": "Product Management:", "text": " <new content after the colon>" }`.
  Only the text after the colon is replaced; the bold label is kept. Start `text` with a space.
- `autofit` — default true (shrinks empty spacer paragraphs + repaginates until one page).

**Why a JSON spec, not inline PowerShell:** PowerShell's parser treats curly quotes (’ “ ”) and `$`
specially and will corrupt resume text. JSON data read via `ConvertFrom-Json` is immune. Always put
the reworded text in the spec, never hand-build a .ps1 with the prose inline.

### 4. Build
`pwsh <skill>/scripts/tailor_resume.ps1 -SpecPath "<output folder>/_resume_spec.json"`
It prints `PAGES=`, any `UNMATCHED` find-strings (fix those — usually a non-unique/mistyped substring),
and the DOCX/PDF paths.

### 5. Verify visually
Read the produced PDF pages and check:
- SUMMARY header/body are **black, not blue/underlined** (the script clears inherited hyperlink style).
- The SUMMARY divider rule matches other section rules.
- One page; no cramped or overflowing sections; bold labels/product names intact.
If it's 2 pages or looks off, tighten wording in `replacements` (turn 3-line bullets into 2 lines) and
re-run. The script's auto-fit shrinks spacers but concise wording is the better lever.

### 5.5 Quality gate (run on the finished resume)
1. `pwsh <skill>/scripts/ai_fingerprint_scan.ps1 -File "<output.docx>"` → aim for TELL SCORE 0 (or MINOR).
   If it flags clichés, weak verbs, or em-dash overuse, reword the offending bullets in the spec and rebuild.
2. `pwsh <skill>/scripts/ats_check.ps1 -Resume "<output.docx>" -JD "<jd.txt>"` → report final coverage %;
   close any honest gaps you can.

### 6. (Optional) Cover letter
If the user wants one, write a `cover_spec.json` (schema in `make_cover_letter.ps1`; see
`reference/style-and-ats-guide.md` §5 for structure) reusing the same JD analysis — every claim traceable
to the resume. Build: `pwsh <skill>/scripts/make_cover_letter.ps1 -SpecPath "<cover_spec.json>"`, then run
the fingerprint scan on the letter too, and eyeball the PDF.

### 7. Clean up
Delete temp specs (`_resume_spec.json`, `cover_spec.json`) and scratch files. Leave only the tailored
DOCX + PDF (and cover letter, if made). Summarize the reframes, the ATS coverage, the fingerprint result,
and flag anything you deliberately did NOT claim.

## Companion scripts
- `scripts/dump_resume.ps1` — dump master paragraphs (with bold flags) for planning.
- `scripts/tailor_resume.ps1` — build the tailored DOCX + PDF from a spec.
- `scripts/ats_check.ps1` — JD keyword coverage + MISSING list (gap-check).
- `scripts/ai_fingerprint_scan.ps1` — flag AI clichés, weak verbs, em-dash overuse (TELL SCORE).
- `scripts/make_cover_letter.ps1` — build a matching cover letter DOCX + PDF.
- `scripts/lib_text.ps1` — shared .docx/.txt text extractor (dot-sourced by the scanners).

## Length budget tip
A dense master often already fills the page (check: it may have a 0 bottom margin). Adding a summary
(~4 lines) then requires reclaiming ~4 lines by making several 3-line bullets into 2-line bullets.
Plan the trims up front rather than discovering the overflow at the end.
