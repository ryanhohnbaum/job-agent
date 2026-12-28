---
name: jobagent-tailor
description: Tailor the user's master resume to a specific job posting without inventing anything. Clones the master, edits emphasis, headline, and skills to match the role, keeps formatting and page count, renders it to verify, and audits every claim against the master. Use for "tailor my resume for this job", or when jobagent-search needs a resume for a selected role.
---

# JobAgent resume tailoring

The master resume is the factual source. A tailored resume is a truthful derivative: it changes emphasis and wording, never facts.

Launcher (`python3` on macOS/Linux), run from the workspace folder:

```
python "${CLAUDE_PLUGIN_ROOT}/scripts/jobagent.py" resume <dump|apply|check> ...
```

## Inputs

- The job posting (text or URL), plus company, exact title, and requisition ID.
- `Config/profile.yaml` (master path, page count, `truth_boundary`), the master docx in `Templates/`, and `Config/extra_facts.md` if present.

## Tailoring from the experience bank

If `Config/experience_bank/entries/` exists, run `bank validate`, then select bullets from the `confirmed` entries first. Confirmed entries are a factual source equal to the master for accomplishments, skills, and scope. The master still controls employers, titles, dates, education, and layout. If two sources disagree, ask the user.

- Rank each employer's confirmed entries against the posting's main requirements and cover the top ones first. Never use two entries that say the same thing.
- Rewrite each bullet in the posting's language wherever it fairly describes the work. Copying entries unchanged is not tailoring.
- Keep the core of each claim: what was done, the level of ownership (led, supported, or advised), dates, numbers, and scope.
- Follow each entry's `restrictions` field.
- Do not copy phrases of five or more words from the posting.
- Check the top third of page one: the target role, the strongest fit, and one result should be obvious at a glance.

In the rules below, "the master" includes confirmed bank entries.

## What you may change

- The headline
- Executive profile or summary wording and emphasis
- Skills line: selection and order
- Bullet order and which bullets get space
- Terminology, mapped honestly to the posting's vocabulary when the meaning is the same
- Which supported accomplishments are most prominent

## What you must never do

- Change employer names, titles, dates, education, certifications, or any number, team size, budget, or outcome
- Add experience, tools, or credentials that are not in the master or `extra_facts.md`
- Imply anything listed in `truth_boundary.unsupported_claims_to_avoid`
- Claim direct experience because the posting asks for it. If the posting requires something the resume does not support, leave it as a gap and report it.
- Adopt a job title the user has never held. A headline may describe positioning ("Operations Leader"), not claim a title.
- Write in a keyword-dump style. It must read like a person wrote it.

If a draft conflicts with the master, the master wins.

## Procedure

1. **Baseline.** `resume check "<master>"` and note the page count as a fact about that file only. The tailored resume's length target comes from `preferences.resume_target_pages` (default 2) and `resume_max_pages` (default 3) in `Config/profile.yaml`, not from the master.
2. **Read the master structure.** `resume dump "<master>"` lists every paragraph with an index. Indices refer to this master.
3. **Analyze the posting.** Identify the 5 to 8 things it cares about most and map each to real evidence in the master. Identify unsupported requirements (gaps).
4. **Write an edits file** (JSON) in a temp folder:

```json
{
  "replace": {
    "1": "New headline text",
    "6": "New executive profile text",
    "12": [["Bold label: ", true], ["normal text after it.", false]]
  },
  "move": [{"idx": 14, "before": 10}],
  "delete": [11]
}
```

   - A plain string keeps the paragraph's existing formatting. A list of `[text, bold]` segments is for paragraphs that mix bold and normal text (`dump` flags these).
   - Bullet paragraphs begin with `•` then a tab. Include that prefix in your replacement text so the bullet and hanging indent survive.
   - Employer lines use a tab before the right-aligned dates. Do not touch those paragraphs.
   - Do not edit section headings.
5. **Apply.** `resume apply "<master>" edits.json "<workspace>/Templates/YYYYMMDD_Company_Role.docx"`. Filename rules: date, company, and role only; underscores instead of spaces; no punctuation; never the word "Resume". It never overwrites the master.
6. **Verify.** `resume check "<tailored docx>" --text --outdir "<temp>"` (add `--target-pages N --max-pages M` to override `preferences` in `Config/profile.yaml`).
   - The check prints a verdict: `ok`, `over-target` (exit code 2), or `over-max` (a hard failure, exit code 1). If it is over target, shorten or drop the least relevant bullet or tighten wording until it fits the target. Do not pad a short resume.
   - Read the rendered PDF pages yourself and inspect for clipping, broken bullets, orphan headings, awkward wraps, and crowding.
   - The extracted text must read cleanly in order (this is what applicant tracking systems see).
7. **Truth audit.** Compare the tailored docx to the master, line by line, and confirm: employers, titles, dates, education, certifications, and all numbers are identical; every claim traces to the master or `extra_facts.md`; nothing on the avoid list is implied. Fix anything that fails and re-run `check`.
8. **Report.** Give the path, page count, what emphasis changed and why (three bullets), and the gaps between the posting and the resume. Be direct about gaps.

## Cover letter

Every application gets a one-page `Cover_Letter.docx` unless `preferences.always_create_cover_letter` is `false`. The formatting is enforced by code, so do not hand-format or pad it.

1. Write a spec JSON in a temp folder. Fields: `sender` (name, location, phone, email, linkedin, from `Config/profile.yaml`), `addressee` (lines, for example "Hiring Team" and the company), `title` (exact), `req_id` (if known), `evidence` (1 or 2 paragraphs), `gaps`, `closing`. Optional: `date`, `salutation`, `signoff`.
2. `evidence` paragraphs tie specific, real accomplishments from the master (or `extra_facts.md`) to what this posting asks for. Every claim must trace to the master, exactly as in the truth audit.
3. `gaps` is one short, honest paragraph naming the real gaps between the posting and the resume (reported in the tailor report) and what the user brings instead. Only set `"no_material_gaps": true` if there truly are none.
4. `cover-letter build spec.json --out-dir "<application folder>"` (or `--out` before the folder exists). It writes `Cover_Letter.docx` and **fails** unless it renders to exactly one page with no blank paragraphs. If it fails for length, shorten the text; never add spacer paragraphs.

## When there is no master yet

Invoke `jobagent-setup`.

## Formatting notes

- The build tool produces a plain single-column layout: no tables, text boxes, columns, icons, or images, and Calibri throughout. That is what ATS software parses best. Preserve it.
- LibreOffice renders with Carlito if Calibri is not installed. The metrics are identical, so page counts are reliable.
