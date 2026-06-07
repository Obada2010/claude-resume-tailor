# claude-resume-tailor

A [Claude Code](https://claude.com/claude-code) **Skill** that tailors your existing résumé to a
specific job description — **without fabricating anything**. It edits a *copy of your real `.docx`*,
so your exact formatting (fonts, tables, section rules, layout) is preserved, and it fits the result
to one page. Comes with a **template résumé** to start from if you don't have one.

> **What makes it different:** most AI résumé tools rebuild your résumé from scratch into *their*
> template. This one keeps **your** design and only rewords/reframes the content you already have.

## Features
- 🎯 **Tailor to a JD** — reword/reframe your real bullets and skills toward the role; auto-fit to one page.
- 🧩 **Preserves your formatting** — edits a copy of your `.docx` via Word automation (no re-theming).
- 🔎 **ATS gap-check** — keyword coverage score + a list of JD keywords you're missing (work in the real ones).
- ✍️ **Matching cover letter** — one-page letter that reuses the same JD analysis.
- 🤖 **Anti-AI-fingerprint + verb-discipline** — flags clichés, weak verbs, and em-dash overuse so it reads human.
- 📄 **Template résumé included** — `templates/resume-template.docx` (+ PDF) to start from.

## Prerequisites
- **PowerShell 7+** (`pwsh`)
- **Microsoft Word on Windows** — the build/PDF steps use Word COM automation.
  (The analysis scripts `ats_check` and `ai_fingerprint_scan` are pure PowerShell and run anywhere.)

## Install (as a Claude Code skill)
Clone into your personal skills directory so Claude can use it automatically:
```bash
git clone https://github.com/Obada2010/claude-resume-tailor.git ~/.claude/skills/tailor-resume
```
Then in Claude Code just say, e.g.:
> *"Tailor my resume (path/to/my-resume.docx) for this job description (path/to/jd.txt)."*

Claude will run the gap-check, ask a couple of questions, draft with the style guardrails, build the
DOCX + PDF, run the quality scan, and offer a cover letter.

## Use the scripts directly (no Claude needed)
Run from the repo root.
```powershell
# 0) (optional) generate the template resume
pwsh ./templates/build_template_resume.ps1

# 1) see your resume's paragraphs (to craft "find" strings) and the ATS gaps
pwsh ./scripts/dump_resume.ps1 -Path "templates/resume-template.docx"
pwsh ./scripts/ats_check.ps1   -Resume "templates/resume-template.docx" -JD "templates/sample-job-description.txt"

# 2) build a tailored resume from a JSON spec (see reference/example-spec.json)
pwsh ./scripts/tailor_resume.ps1 -SpecPath "reference/example-spec.json"

# 3) quality gate
pwsh ./scripts/ai_fingerprint_scan.ps1 -File "examples/output/Alex Morgan - Senior PM Growth.docx"

# 4) (optional) cover letter (see examples/cover_spec.example.json)
pwsh ./scripts/make_cover_letter.ps1 -SpecPath "examples/cover_spec.example.json"
```

## How it works
You (or Claude) describe the changes as a small **JSON spec** — never inline PowerShell, because
PowerShell mangles curly quotes and `$`. `tailor_resume.ps1` matches each `find` string to a
paragraph in a copy of your master and replaces it, keeps bold skill-labels, inserts an optional
SUMMARY section styled to match your other headers, and shrinks blank spacing until it's one page.

### Resume spec (`reference/example-spec.json`)
| Field | Meaning |
|---|---|
| `master`, `output` | input `.docx` and output `.docx` (forward slashes; PDF written alongside) |
| `summary` / `summaryInsertBefore` | optional summary text; section it's inserted before (default `EDUCATION`) |
| `replacements[]` | `{ "find": "<unique substring of original paragraph>", "text": "<reworded>", "bold": ["X"] }` |
| `skills[]` | `{ "label": "Product Management:", "text": " <new content after the colon>" }` |
| `autofit` | shrink spacers + repaginate to one page (default `true`) |

## Scripts
| Script | Purpose |
|---|---|
| `scripts/tailor_resume.ps1` | Build the tailored DOCX + PDF from a spec |
| `scripts/dump_resume.ps1` | Dump master paragraphs (with bold flags) for planning |
| `scripts/ats_check.ps1` | JD keyword coverage + MISSING list |
| `scripts/ai_fingerprint_scan.ps1` | Flag AI clichés / weak verbs / em-dash overuse (TELL SCORE) |
| `scripts/make_cover_letter.ps1` | Build a matching cover letter DOCX + PDF |
| `scripts/lib_text.ps1` | Shared `.docx`/`.txt` text extractor |
| `templates/build_template_resume.ps1` | Regenerate the template résumé |

See `reference/style-and-ats-guide.md` for the verb-discipline and anti-AI-fingerprint rules, and
`SKILL.md` for the full workflow Claude follows.

## Principles
- **No fabrication.** A missing keyword is better than a lie. Verbs are never inflated beyond the truth.
- **Your résumé, your design.** Tailoring should not mean re-theming.
- **One page, human-sounding, ATS-aware.**

## License
[MIT](LICENSE) — contributions welcome.
