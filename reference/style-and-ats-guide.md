# Style, Verb-Discipline & ATS Guide

Read this before drafting resume bullets, the summary, or a cover letter. Goal: maximum JD fit,
strictly truthful, and reads as human-written (not AI-generated).

## 1. ATS gap-check (do this BEFORE drafting)
Run `scripts/ats_check.ps1 -Resume "<master.docx>" -JD "<jd.txt>"` to see which salient JD keywords
the master already covers and which are MISSING.
- For each MISSING keyword, ask: *does the user genuinely have this?* If yes, work the exact term into
  an existing bullet or the Skills line (use the JD's phrasing — e.g. "acceptance criteria", not a synonym).
- If no, leave it out. **Never** add a keyword the user can't back up. A missing keyword is better than a lie.
- Re-run on the finished resume as a quality gate; report the coverage % to the user.

## 2. Verb-discipline (accuracy)
- Lead every bullet with a concrete past-tense action verb: *Led, Built, Drove, Shipped, Owned, Designed,
  Launched, Cut, Grew, Automated, Negotiated, Reduced, Defined, Coordinated, Migrated.*
- **Do not upgrade scope.** Keep the truthful verb: "contributed to" / "supported" stays that — don't
  promote it to "led" or "owned". If the user only ran the analysis, don't claim they ran the experiment.
- Replace vague verbs flagged by the scanner: *responsible for, worked on, helped, assisted, involved in,
  participated in, tasked with, utilized, contributed to* → rephrase to the specific concrete action (or
  keep "contributed to" if that is the honest scope).
- Quantify with the user's real numbers; don't invent or round up metrics.

## 3. Anti-AI-fingerprint (sound human)
Avoid the hype/cliché filler the scanner flags: *leverage, delve, robust, seamless, cutting-edge, synergy,
unlock, harness, foster, elevate, showcase, ever-evolving, fast-paced, meticulous, pivotal, testament,
landscape, realm, myriad, plethora, results-driven, detail-oriented, passionate, proven track record,
deep dive, holistic, furthermore, moreover.* Also avoid: empty intensifiers (very, highly), and
generic openers ("In today's fast-paced world...").
- **Punctuation variety:** em dashes (—) are the #1 AI tell. Keep to **≤3 per page**; prefer commas,
  semicolons, or splitting the sentence. The scanner flags >4.
- **Vary sentence openings and length.** Don't make every bullet the same "Verb … — … —" shape, and don't
  use the "X, Y, and Z" rule-of-three in bullet after bullet.
- Plain, specific nouns beat adjectives. Concrete > impressive.

## 4. Post-generation quality gate (run on every output)
1. `scripts/ai_fingerprint_scan.ps1 -File "<output.docx>"` → aim for TELL SCORE 0 (or only MINOR).
   If flagged, reword and rebuild.
2. `scripts/ats_check.ps1 -Resume "<output.docx>" -JD "<jd.txt>"` → report coverage; close honest gaps.
3. Eyeball the rendered PDF (one page, formatting intact, no blue/underlined summary).

## 5. Cover letter companion (optional)
Reuse the SAME JD analysis. Structure (3–4 short paragraphs, ~250–350 words, one page):
1. **Hook** — the role + one sentence on why you're a strong, specific fit (most relevant proof point).
2. **Evidence** — 1–2 paragraphs mapping 2–3 real achievements to the JD's top needs (use its language).
3. **Why them / why you** — genuine, specific interest in the team/company + what you'd contribute.
4. **Close** — brief thanks + call to action.
Rules: every claim traceable to the resume; no clichés (run the fingerprint scan on the letter too);
address a real team/role; don't restate the resume verbatim — connect dots.
Build with `scripts/make_cover_letter.ps1 -SpecPath "<cover_spec.json>"`.
