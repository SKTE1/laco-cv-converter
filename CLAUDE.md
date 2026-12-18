# Notes for Claude

## What this is
CV Converter (formerly "LACO CV builder"): a single-file browser tool that turns an external CV (PDF) or an
older LACO PowerPoint into a LACO-template CV named `ACHTERNAAM Voornaam.pptx`. No LLM and no server: CVs
hold personal data, so everything runs in the browser. See `README.md` for the user-facing picture.

## Hard rules
- **No personal data, ever.** Never add real CVs, photos, names or CV text to the repo,
  commit messages or screenshots. Use made-up people when you try something. If a user shares a
  real CV to debug, read it locally, fix the rule, then delete it.
- **No AI and no network for CV data.** Don't add calls to LLMs, APIs or upload endpoints. The only network
  use is loading JSZip and pdf.js from cdn.jsdelivr.net (`LIBS` in the source).
- Edit `src/cv_builder.src.html`, then run `python3 build.py`. Never edit `dist/cv_builder.html` by hand.
  The build is deterministic: the same source gives a byte-identical file.
- There is no test suite (removed on request). Check a change by opening `dist/cv_builder.html` in a browser.
- Commit each finished change with a short message saying what changed for the user.
- Add each change that reaches users to `CHANGELOG.md` under a new version heading (`## 1.4.0 (yyyy-mm-dd)`). `build.py`
  puts the newest version and the whole list in Settings (Version, What changed).
- Keep the stored internal name `LACO CV builder` in exported files (docProps); older exports are recognised by it.
  The visible name is "CV Converter".

## Source map (`src/cv_builder.src.html`, one file, ~2,800 long lines)
Search by name; line numbers drift.

| Area | Functions |
|---|---|
| Start screen, modes | `startScreen`, `ikOpen` (intake overlay), `toFinetune` (intake to fine-tune without download), `setMode` |
| Templates | `getTemplate` (custom upload, else freelance, else LACO), `lacoTemplate`, `freelanceTemplate` (LACO template plus the `__FLDELTA__` zip of freelance layouts), `isFL` (`profile.noPhoto && !TPL.custom`), `setKind`/`paintKind` |
| Export | `buildPptx`: fills template placeholders by index; writes the CV JSON (no photo) and per-slide text fingerprints (`slidesSig`) to `docProps/custom.xml` as `LacoCvData` and `LacoCvCheck` |
| Fine-tune reading | `readPptx` returns `cvData {data, changed}`; `takeChangedSlides` merges re-read data for slides whose text changed; `parseBox` reads a position card into one or more projects |
| PDF reading | `suggest` (whole CV, section headings in EN/NL/FR), `applyMarks` and `markedOf` (intake marking) |
| Text rules | `splitName`, `nameCase`, `roleCase`, `orgCase`, `langCase`, `levelCase`, `splitItems`/`splitResp` (every divider becomes a bullet), `parsePeriod`, `stripDates` |
| Editor | `pickField` and `addToField` (Add from the CV), `moveToEmployer`, the panel renderers, the `GS` box selection in fine-tune |
| Preview of an uploaded PowerPoint | `paraInfo` and the `.ot` renderer, `fitText` |
| Photo | `restylePhotos`, `photoShown` (a 900px preview), one focus point and zoom in `profile.photoFit` |

Storage: localStorage `lacoCvDraft` (the CV) and `lacoCvSettings`; IndexedDB `lacoCv` for uploaded designs and final slides.

## Behaviour to keep working
**Intake marking**
- Once anything is marked, only marked parts are filled; skipped parts stay empty. The role is not a marking step,
  so it stays empty (the freelance headline then shows its placeholder).
- Marks are read in CV order, whatever order they were clicked in.
- The marked name is used as marked. Only a label ("Name:"), text after `| • , ;` and contact details are cut off.
  One line: capitals mark the surname, else the surname starts at the first particle (van, de, den…), else after the
  first word. Lower-case particles stay lower case. A heading word marked as the first line is dropped (`HEAD_WORDS`).
- Multiple educations from one marked block; positions split on date lines. A header on one line in two parts keeps its order:
  "Role at/bij/chez/@ Company" always, "Role, Company" / "Role - Company" / "Role | Company" unless only the second part has a
  job word (`ROLE_RE`). Headers on separate lines: the job-word list decides. Text in brackets is never split.
- A full stop after an abbreviation (`ABBR_END`: N.V., Ltd., BV.) does not make a line a sentence (`endsStop`).
- Optional position count (`MK.count`, the field on the Positions step): when the date lines give another number, `fitCount`
  scores every possible start (own dates +2, two header lines +2, job word +1, bold +1, a "Project:"/"Client:" label -3,
  indented -2) and keeps the strongest. Too many: the weakest become projects of the position above. Too few: short
  non-bullet lines in the text with dates, a job word or bold start new positions; a bullet does too when it has dates
  (on it, with a job word or bold, or on the line under it). Still off: a toast says so.

**Summary**
- Written in the third person. `thirdPerson(text, 'he'|'she')` rewrites "I am … my" (EN) and "Ik ben … mijn" (NL) with rules:
  pronouns, "I am/have/do", the verb right after "I" (+s), Dutch verb order ("heb ik" -> "heeft hij"). Only the He/She switch
  under the summary field applies it (intake keeps the summary as written); `swapPronoun` switches he and she. The choice is
  `profile.pronoun` (unset until clicked, so neither is shown as on).

**Skills**
- `skillItems` (reading a CV, and Add into a skills field): a label before a list goes (`stripSkillLabels`: "BI tools: Power BI,
  Tableau" gives two skills, several labels on one line too, a label alone on its line gives nothing); a label before one item stays.
- Knowledge levels go (`stripLevel`): in brackets (`LEVEL_IN`) and after a dash or colon at the end (`LEVEL_END`). A level is a
  phrase (`LEVEL_W`): optional words before it (very, zeer, good), a level word (`LEVEL_CORE`), optional words after it
  (knowledge, kennis, level): "very good", "good knowledge", "goede kennis", "basiskennis", "B2"; also 4/5, 80%, "3+ years of
  experience", stars. Brackets with other content stay ("Azure (Data Factory, Synapse)"). Tabs split items; one capital (R, C) is kept.

**Certificates**
- `splitCert` splits one line, in this order: the code (a labelled ID like "Credential ID: …", else an exam code such as
  PL-300, CLF-C02, 1Z0-071), then the first date (when it was obtained), then the rest is the name without brackets,
  colons, labels ("Issued", "Behaald", "Expires") and loose dividers. Used when reading a CV and when text is added to a
  certificate field (Add fills name, code and year at once; text without a code or date added to Code or Year goes in as it is).

**Fine-tune reading of LACO PowerPoints**
- The timeline is the backbone. Grey rows are employers (colour is used only when rows vary); white rows are positions.
  An empty Organisation with a name under Project means that name is the client. "Internal" is never a client.
- Position cards: line 1 `Employer | Client`, line 2 `period | role`, then sections ("Project", "Project & Responsibilities",
  "Responsibilities", "Environment & tools", EN/NL/FR). Each new "Project" label starts a new project.
- Cards are matched to timeline rows by employer and client (`fits`), then period and role. A typo of up to two letters in
  a name of five or more letters still matches. Employer dates come from their positions; a year-only start counts as January.
- With `LacoCvData` present, unchanged slides come back exactly (bold included). Changed slides are re-read and merged.
  The role is one value: edit it on the card or the timeline and both follow.

**Editing**
- Positions on the timeline: white rows leave Organisation empty; a client position gets one row with the client under
  Project; an internal position gets a row per project. Up to 4 positions per slide, rows aligned.
  An employer with one shown position on one row (a client, or one project) gets only its grey row, with that client or
  project and the role (employer function first) in it.
- Internal or Nothing positions take their role from the employer's function (one field for both).
- Moving a position to another existing employer makes the old employer its client (unless it already had one) and removes
  the old employer if nothing is left under it. "New employer" never does this.
- Hidden positions: `cards === false` (not on position slides) or `timeline === false`; a clickable crossed-out eye unhides them.
- Combined layout: heading "Project & Responsibilities", longer text (`LIM.combined`), responsibilities always bullets.
  The editor shows one field (`data-t="comb"`): text lines go to `description`, lines starting with - or • to `responsibilities`.
- Capitals are fixed on the fly for roles, organisations, clients, languages and levels.

## Known gaps
- `generate_cv.py` (Python mirror) is behind the browser tool and expects a template deck with an example timeline table;
  with the current `templates/LACO CV template.pptx` it stops with "Template needs one example timeline table".
  Its timeline rows were updated to the current rule. Either bring it up to date or retire it; the browser tool is the reference.
- The fine-tune preview of an uploaded PowerPoint is redrawn by the tool, so it is close but not exact. An exact preview
  would need a PDF of the deck (exported by PowerPoint, or LibreOffice compiled to WebAssembly, ~75 MB).
- Fine-tune reading rests on word lists (section labels, job words). A CV that uses other words gets misread there.

## Elsewhere
- The published tool and the presentation decks (Dutch and English) live as artifacts on claude.ai, not in this repo.
- Roadmap: a SharePoint web part (SPFx), with groups deciding intake or fine-tune, and opening and saving in the CV library
  (one folder per consultant, a subfolder per client).
