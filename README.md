# CV Converter

An internal LACO tool that turns a CV into a LACO-branded PowerPoint CV, named `ACHTERNAAM Voornaam.pptx`.
It runs entirely in the browser as one HTML file: no AI, no server, no upload. CVs hold personal data,
so nothing leaves the user's computer.

## Two ways to work

| Mode | Starts from | What happens |
|---|---|---|
| **Intake** | An external CV (PDF), usually from a candidate | The user marks the parts of the CV (name, summary, skills, languages, education, certificates, positions). Each marked part is read with its own rules and filled into the slides. Parts that are not marked stay empty. On the Positions step the user can also say how many positions the CV lists, and the tool then splits the marked text into exactly that many. Skipping marking lets the tool read the whole CV itself. |
| **Fine-tune** | An existing LACO PowerPoint CV (old or made with this tool) | The tool reads the slides back into its editor. A CV exported by this tool carries its own data, so unchanged slides come back exactly. |

In both modes the user edits by clicking a part of a slide; the editor opens beside it. The uploaded CV
stays in a side panel: point at text (or drag a box over several pieces in fine-tune) and use **Add** or copy.
An intake CV can move straight to fine-tune without downloading (start screen: "Continue … in fine-tune").

## Templates

| Template | Used for |
|---|---|
| LACO standard | Employees: title slide with photo |
| LACO freelance | Freelancers: no photo, "Ready to drive impact…" headline, the illustration. Default for new intake CVs |
| Halden | A fictional sample design, to show that other templates work |
| Uploaded designs | Any PowerPoint with the same layouts and placeholders; kept in the browser (IndexedDB) |

The template is chosen per CV in **Settings › Design**.

## Use it

Open `dist/cv_builder.html` in Chrome or Edge. It needs internet once per load for two libraries
(JSZip and pdf.js from cdn.jsdelivr.net); everything else, including the templates and fonts, is inside the file.

### Hosted version

`.github/workflows/pages.yml` rebuilds the tool and publishes it on GitHub Pages after every push to `main`
(usually live within a few minutes). It publishes only the built tool, as `index.html`. To switch it on, set
**Settings › Pages › Source** to **GitHub Actions**. A GitHub Pages site is public, even from a private repository,
and Pages on a private repository needs a paid GitHub plan. CVs are still never uploaded: the page runs in the browser.

## Project layout

| Path | What |
|---|---|
| `src/cv_builder.src.html` | The tool's source: HTML, CSS and JavaScript in one file. Edit this |
| `build.py` | Builds `dist/cv_builder.html` from the source, inlining backgrounds, fonts and templates. The build is deterministic |
| `dist/cv_builder.html` | The built tool (about 12 MB). Never edit by hand |
| `templates/` | `LACO CV template.pptx`, `LACO CV template (freelance).pptx`, `Halden CV template (sample).pptx`, and the original Halden deck in `halden-original/` |
| `assets/backgrounds/` | Slide backgrounds for the on-screen preview (`bg2x_fl_*` are the freelance ones) |
| `assets/fonts/` | Montserrat web fonts |
| `tools/make_freelance_template.py` | Rebuilds the freelance template from the LACO template plus the layouts of a freelance CV (layouts only; pass the CV's path, never commit it) |
| `tools/restyle_halden.py` | Rebuilds the Halden sample template |
| `generate_cv.py` | A Python version of the generator, from an earlier stage. See "Known gaps" in `CLAUDE.md` |
| `tests/` | Browser tests (Playwright) with fictional CVs only |

## Build

```
python3 build.py
```

Python 3.10 or later, standard library only.

## Test

```
pip install playwright
python3 -m playwright install chromium
python3 build.py
python3 tests/run_all.py
```

The tests open the built file in a headless browser and check:

- `test_intake_marking.py`: intake with marking reads the right name, positions and languages, and leaves unmarked parts empty.
- `test_names.py`: a marked name is used exactly, for six name layouts.
- `test_roundtrip.py`: exporting a full CV and opening it again in fine-tune gives back exactly the same CV.
- `test_select_box.py`: dragging a box in fine-tune adds several pieces of text at once, in reading order.
- `test_timeline_solo.py`: an employer with one position shows only its grey row, and such a PowerPoint reads back.
- `test_summary.py`: a summary in the first person is rewritten in the third person (English and Dutch).
- `test_skills.py`: category labels before a list of skills and knowledge levels in brackets are left out.
- `test_combined.py`: a project in the combined layout has one field for its text and its bullets.
- `test_certificates.py`: a certificate line is split into code, date and name, both when a CV is read and when text is added to a certificate field.
- `test_position_count.py`: with a number of positions given while marking, a marked block is split into exactly that many positions.

Without internet (or where cdn.jsdelivr.net is blocked), point `LIBS_DIR` at a `node_modules` folder that holds
the same versions the tool loads:

```
mkdir -p /tmp/libs && cd /tmp/libs && npm init -y && npm i jszip@3.10.1 pdfjs-dist@6.2.108
LIBS_DIR=/tmp/libs/node_modules python3 tests/run_all.py
```

The build is byte-identical on the same machine. A different zlib version can compress the inlined freelance
template differently, so `dist/cv_builder.html` may change after a rebuild elsewhere even when the source did not.

## Working on it with Claude Code

`CLAUDE.md` holds the rules and the map of the source for Claude: where each feature lives in
`src/cv_builder.src.html`, the behaviour that must keep working, and the known gaps. Read it before a change.

## Privacy

Never put real CVs, photos or personal data in this repository, in tests or in commit messages.
The fixtures are fictional: Lotte Verbeke, Sam Peeters, Noor De Smet and the people in `tests/fixtures/names/`.
`examples/` is ignored by git for local, private test files.

## Roadmap

Package the tool as a SharePoint web part (SPFx): groups decide who uses intake or fine-tune, and CVs open
from and save to the CV library (one folder per consultant, a subfolder per client).
