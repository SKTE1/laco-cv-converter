"""
LACO CV generator (draft).

Turns a structured CV (JSON, filled in through the form) into a LACO-branded
.pptx built from the CV layouts in the template deck.

    python generate_cv.py cv.json template.pptx out.pptx
    python generate_cv.py cv.json template.pptx some_folder/   (-> "LASTNAME Firstname.pptx")

What it does
- Every slide is created from a template layout ("CV title + picture",
  "CV bio + small picture 2", "CV 1 column", "CV 2 columns"), so styling
  cannot drift.
- The timeline is derived from employers + positions. An employer with dates
  gets a grey row. Under it, a position at a client gets one white row with the
  client under Project; an internal position gets a white row per project.
  White rows leave Organisation empty.
- Dates are digits only: 2026 or 03/2026 (end dates may also be "Present").
- Position cards read "Employer | Client (or INTERNAL)", "Date | Role", then
  each project ("Project" + "Responsibilities", or one combined
  "Project & Responsibilities" block) and the tools.
- Nothing is shrunk and nothing complains about space: when a box is full the
  content continues on another slide with the same layout (summary and skills
  on a second profile slide, a long position card on extra full-width slides,
  the timeline on extra timeline slides).
- Text is measured with the real Montserrat font metrics; anything that would
  still overflow is reported, never silently shrunk.
- No network, no LLM: everything runs locally.

Emphasis: wrap a phrase in **double asterisks** to render it in Montserrat
Medium (the highlight style used in LACO project cards); *single asterisks* make it italic.
"""
from __future__ import annotations

import copy
import json
import os
import re
import sys
from dataclasses import dataclass, field

from lxml import etree
from PIL import ImageFont
from pptx import Presentation
from pptx.oxml.ns import qn

EMU_PER_PT = 12700
A = "http://schemas.openxmlformats.org/drawingml/2006/main"

# ---------------------------------------------------------------- config
TIMELINE_FILL = {          # row colour per entry kind
    "employer": ("scheme", "bg2"),   # grey
    "project": ("srgb", "FFFFFF"),   # white
}
DARK_BLUE = "15487B"
CLIENT_COLOR = "scheme:accent1"   # the company the consultant is placed at, in LACO teal
SUMMARY_BOX = (550863, 2568654, 2786697, 3655933)   # profile slide, as in the LACO deck
SKILLS_BOX = (3712464, 2568654, 7928673, 3655933)
SUM_W0, SUM_GAP, PROF_R, PROF_GAP = 2786697, 252000, 11641137, 374904
SUM_COLS = 1
SUM_MAXC = 3


def fit_summary_box(cv):
    """A summary too long for its column gets more columns of the same width (the skills box moves
    right and narrows). From SUM_MAXC columns on, the skills get profile slides of their own, full width."""
    global SUMMARY_BOX, SKILLS_BOX, SUM_COLS
    ps = [Para(rich(t, 9), align="just", spc_after=9) for t in cv.get("summary", []) if str(t).strip()]
    h = paras_height_emu(ps, SUM_W0) if ps else 0
    n = 1
    while n < SUM_MAXC and h > n * 3655933 * (.96 if n > 1 else 1):
        n += 1
    SUM_COLS = n
    w = n * SUM_W0 + (n - 1) * SUM_GAP
    SUMMARY_BOX = (550863, 2568654, w, 3655933)
    if n < SUM_MAXC:
        skx = 550863 + w + PROF_GAP
        SKILLS_BOX = (skx, 2568654, PROF_R - skx, 3655933)
    else:
        SKILLS_BOX = (550863, 2568654, 11090274, 3655933)
TEAL = "3CB4CC"

FONT_DIR_CANDIDATES = [
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "fonts"),
    "/usr/share/fonts/truetype/google-fonts/ofl/montserrat",
    os.path.expanduser("~/Library/Fonts"),
    "C:/Windows/Fonts",
]

MARKER = "LACO CV builder v1"   # file category; the ingest notebook uses it to recognise these decks

# Montserrat: ascender 968 + descender 251 on 1000 units -> 1.219 line height
LINE_FACTOR = 1.219


# ---------------------------------------------------------------- text measuring
class Metrics:
    """Measures text width with the actual Montserrat font files."""

    STYLE = {  # style -> (file, variation name)
        "regular": ("Montserrat[wght].ttf", "Regular"),
        "light": ("Montserrat[wght].ttf", "Light"),
        "medium": ("Montserrat[wght].ttf", "Medium"),
        "bold": ("Montserrat[wght].ttf", "Bold"),
        "black": ("Montserrat[wght].ttf", "Black"),
        "italic": ("Montserrat-Italic[wght].ttf", "Italic"),
        # "<weight>-i": the italic of that weight (*text* in the CV)
        "regular-i": ("Montserrat-Italic[wght].ttf", "Italic"),
        "light-i": ("Montserrat-Italic[wght].ttf", "Light Italic"),
        "medium-i": ("Montserrat-Italic[wght].ttf", "Medium Italic"),
        "bold-i": ("Montserrat-Italic[wght].ttf", "Bold Italic"),
    }

    def __init__(self):
        self.dir = next((d for d in FONT_DIR_CANDIDATES
                         if os.path.exists(os.path.join(d, "Montserrat[wght].ttf"))), None)
        if not self.dir:
            raise SystemExit("Montserrat font files not found; put them in ./fonts")
        self.cache = {}

    def font(self, style):
        if style not in self.cache:
            fname, var = self.STYLE[style]
            f = ImageFont.truetype(os.path.join(self.dir, fname), 200)  # 200px = 10pt*20
            try:
                f.set_variation_by_name(var)
            except Exception:
                pass
            self.cache[style] = f
        return self.cache[style]

    def width_pt(self, text, style, size_pt):
        return self.font(style).getlength(text) / 200.0 * size_pt


M = None  # set in main()


# ---------------------------------------------------------------- paragraph model
@dataclass
class Run:
    text: str
    style: str = "regular"      # regular / light / medium / bold / italic / black
    size: float = 9.0           # pt
    color: str | None = None    # srgb hex
    br: bool = False            # line break instead of text


@dataclass
class Para:
    runs: list = field(default_factory=list)
    bullet: bool = False
    bullet_color: str | None = None
    bullet_size: float | None = None  # pt
    mar_l: int = 0               # EMU
    indent: int = 0              # EMU
    ln_spc: float = 1.0          # multiple
    spc_before: float = 0.0      # pt
    spc_after: float = 3.0       # pt
    align: str | None = None     # 'just', 'l', ...

    def max_size(self, default=9.0):
        sizes = [r.size for r in self.runs if not r.br]
        return max(sizes) if sizes else default


def rich(text, size=9.0, base="regular", strong="medium", color=None):
    """'**x**' -> emphasised run(s), '*x*' -> italic run(s)."""
    runs, b, i = [], False, False
    for part in re.split(r"(\*\*|\*)", text):
        if part == "**":
            b = not b
        elif part == "*":
            i = not i
        elif part:
            runs.append(Run(part, (strong if b else base) + ("-i" if i else ""), size, color))
    return runs


def count_lines(runs, width_pt):
    """Greedy word wrap over mixed-style runs; returns number of lines."""
    width_pt *= 0.98   # safety: renderers wrap a line that only just fits
    lines, cur = 1, 0.0
    for r in runs:
        if r.br:
            lines, cur = lines + 1, 0.0
            continue
        for tok in re.findall(r"\S+\s*|\s+", r.text):
            w_word = M.width_pt(tok.rstrip(), r.style, r.size)
            w_tok = M.width_pt(tok, r.style, r.size)
            if cur > 0 and cur + w_word > width_pt:
                lines += 1
                cur = 0.0
            if w_word > width_pt:   # a single word longer than the line
                extra = int(w_word // width_pt)
                lines += extra
                cur = w_word - extra * width_pt
            else:
                cur += w_tok
    return lines


def para_height_pt(p: Para, box_width_emu):
    width_pt = (box_width_emu - p.mar_l) / EMU_PER_PT
    n = count_lines(p.runs, width_pt) if p.runs else 1
    return p.spc_before + n * p.max_size() * LINE_FACTOR * p.ln_spc + p.spc_after


def paras_height_emu(paras, box_width_emu):
    return sum(para_height_pt(p, box_width_emu) for p in paras) * EMU_PER_PT


def columns_needed(paras, box_w, box_h, ncols, spc_col):
    """Simulate PowerPoint's multi-column flow line by line."""
    col_w = (box_w - (ncols - 1) * spc_col)
    col_w = col_w / ncols
    col, used = 1, 0.0
    cap = box_h / EMU_PER_PT
    for p in paras:
        width_pt = (col_w - p.mar_l) / EMU_PER_PT
        n = count_lines(p.runs, width_pt) if p.runs else 1
        lh = p.max_size() * LINE_FACTOR * p.ln_spc
        for i in range(n):
            h = lh + (p.spc_before if i == 0 else 0) + (p.spc_after if i == n - 1 else 0)
            if used + h > cap and used > 0:
                col += 1
                used = 0.0
            used += h
    return col


def is_head(p):
    return not p.bullet and len(p.runs) == 1 and p.runs[0].style == "bold" and not p.runs[0].br


def is_blank(p):
    return not p.runs


def paginate(body, w, h, first=(), nxt=None):
    """Fill pages of height h (EMU). A page ends between paragraphs, never on a heading or blank."""
    first, nxt = list(first), list(first if nxt is None else nxt)
    pages, head, cur = [], first, []
    used = paras_height_emu(head, w)
    for p in body:
        ph = paras_height_emu([p], w)
        if cur and used + ph > h:
            carry = []
            while cur and (is_head(cur[-1]) or is_blank(cur[-1])):
                carry.insert(0, cur.pop())
            if cur:
                pages.append(head + cur)
                head, cur = nxt, [c for c in carry if not is_blank(c)]
                used = paras_height_emu(head + cur, w)
                if is_blank(p):
                    continue
            else:
                cur = carry
        cur.append(p)
        used += ph
    if cur or not pages:
        pages.append(head + cur)
    return pages


# ---------------------------------------------------------------- XML writing
def _el(tag, **attrs):
    e = etree.Element(qn(tag))
    for k, v in attrs.items():
        e.set(k, str(v))
    return e


def _sub(parent, tag, **attrs):
    e = _el(tag, **attrs)
    parent.append(e)
    return e


LATIN = {"light": "Montserrat Light", "medium": "Montserrat Medium",
         "black": "Montserrat Black"}


def run_xml(r: Run, lang="en-GB"):
    if r.br:
        br = _el("a:br")
        _sub(br, "a:rPr", lang=lang)
        return br
    ar = _el("a:r")
    rpr = _sub(ar, "a:rPr", lang=lang, sz=int(round(r.size * 100)))
    base = r.style[:-2] if r.style.endswith("-i") else r.style
    rpr.set("b", "1" if base == "bold" else "0")
    if r.style == "italic" or r.style.endswith("-i"):
        rpr.set("i", "1")
    if r.color:
        sf = _sub(rpr, "a:solidFill")
        if r.color.startswith("scheme:"):
            _sub(sf, "a:schemeClr", val=r.color[7:])
        else:
            _sub(sf, "a:srgbClr", val=r.color)
    if base in LATIN:
        _sub(rpr, "a:latin", typeface=LATIN[base])
    t = _sub(ar, "a:t")
    t.text = r.text
    return ar


def para_xml(p: Para):
    ap = _el("a:p")
    ppr = _sub(ap, "a:pPr", marL=p.mar_l, indent=p.indent)
    if p.align:
        ppr.set("algn", p.align)
    ln = _sub(ppr, "a:lnSpc")
    _sub(ln, "a:spcPct", val=round(p.ln_spc * 100000))
    sb = _sub(ppr, "a:spcBef")
    _sub(sb, "a:spcPts", val=int(p.spc_before * 100))
    sa = _sub(ppr, "a:spcAft")
    _sub(sa, "a:spcPts", val=int(p.spc_after * 100))
    if p.bullet:
        if p.bullet_color:
            bc = _sub(ppr, "a:buClr")
            _sub(bc, "a:srgbClr", val=p.bullet_color)
        if p.bullet_size:
            _sub(ppr, "a:buSzPts", val=int(p.bullet_size * 100))
        _sub(ppr, "a:buFont", typeface="Arial")
        _sub(ppr, "a:buChar", char="•")
    else:
        _sub(ppr, "a:buNone")
    for r in p.runs:
        ap.append(run_xml(r))
    end = _sub(ap, "a:endParaRPr", lang="en-GB", sz=int(p.max_size() * 100))
    return ap


def fill_text(shape, paras):
    txBody = shape.text_frame._txBody
    for p in txBody.findall(qn("a:p")):
        txBody.remove(p)
    for p in paras:
        txBody.append(para_xml(p))


def set_plain(shape, text):
    """Fill a placeholder with plain text, inheriting the layout's style."""
    tf = shape.text_frame
    tf.text = text


def remove_shape(shape):
    el = shape._element
    el.getparent().remove(el)


def ph(slide, idx):
    for s in slide.placeholders:
        if s.placeholder_format.idx == idx:
            return s
    return None


# ---------------------------------------------------------------- data helpers
DATE_RE = re.compile(r"^(?:(0[1-9]|1[0-2])/)?(\d{4})$")


def date_ok(s, allow_present=False):
    s = (s or "").strip()
    if not s:
        return True
    if allow_present and s.lower() == "present":
        return True
    return bool(DATE_RE.match(s))


def year_key(s):
    s = (s or "").strip()
    if not s:
        return 0
    if s.lower() == "present":
        return 99999
    m = DATE_RE.match(s)
    if not m:
        return 0
    return int(m.group(2)) + (int(m.group(1)) / 100 if m.group(1) else 0.13)


def period(e):
    s, en = (e.get("start") or "").strip(), (e.get("end") or "").strip()
    if not en or en == s:
        return s
    return f"{s} - {en}"


def sort_key(e):
    return (year_key(e.get("end") or e.get("start")), year_key(e.get("start")))


def split_name(name):
    """'PEETERS Sam' or 'Sam Peeters' -> (first, last)."""
    w = (name or "").split()
    caps = [x for x in w if len(x) > 1 and x.isupper()]
    if caps and len(caps) < len(w):
        return " ".join(x for x in w if x not in caps), " ".join(x.title() for x in caps)
    return (w[0], " ".join(w[1:])) if w else ("", "")


def full_name(pr):
    return " ".join(x for x in (pr.get("first", ""), pr.get("last", "")) if x).strip() or pr.get("name", "")


def file_name(cv):
    """LACO convention: 'LASTNAME Firstname.pptx'."""
    pr = cv["profile"]
    first, last = pr.get("first", ""), pr.get("last", "")
    base = f"{last.upper()} {first}".strip() or "CV"
    return re.sub(r"[^\w .-]", "", base) + ".pptx"


def placement(p):
    return p.get("placement") or ("internal" if p.get("internal") else "client" if p.get("client") else "none")


def tools_to_projects(p):
    """"Environment & tools" belongs to each project; older CVs had one list per position, shown after its last project."""
    if not p.get("projects"):
        p["projects"] = [{"name": "", "layout": "separate", "description": "", "responsibilities": [], "tools": []}]
    old = p.pop("tools", None) or []
    if old:
        q = p["projects"][-1]
        have = q.setdefault("tools", [])
        have += [t for t in old if t.lower() not in {x.lower() for x in have}]
    return p


def upgrade(cv):
    """Bring older formats up to date: names split, positions with a placement, tools per project."""
    pr = cv.setdefault("profile", {})
    if not pr.get("first") and not pr.get("last") and pr.get("name"):
        pr["first"], pr["last"] = split_name(pr["name"])
    pr["name"] = full_name(pr)
    for p in cv.get("positions", []):
        p["placement"] = placement(p)
        tools_to_projects(p)
    if "positions" in cv or "projects" not in cv:
        cv.setdefault("positions", [])
        return cv
    emps = {e["id"]: e for e in cv.get("employers", [])}
    pos = []
    for p in cv.pop("projects"):
        emp = p.get("employer")
        if emp not in emps:
            emp = "x" + str(len(emps))
            emps[emp] = {"id": emp, "organisation": p["organisation"], "function": "", "start": "", "end": ""}
        internal = emps[emp]["organisation"] == p["organisation"]
        pos.append({"employer": emp, "client": "" if internal else p["organisation"], "internal": internal,
                    "role": p.get("function", ""), "start": p.get("start", ""), "end": p.get("end", ""),
                    "projects": [{"name": p.get("project", ""), "layout": "separate",
                                  "description": p.get("description", ""),
                                  "responsibilities": p.get("responsibilities", []),
                                  "tools": p.get("tools", [])}]})
    cv["employers"] = list(emps.values())
    cv["positions"] = pos
    return cv


def validate(cv):
    errors = []
    for e in cv.get("employers", []):
        for k, pres in (("start", False), ("end", True)):
            if not date_ok(e.get(k), pres):
                errors.append(f"Employer {e.get('organisation')}: {k} date '{e.get(k)}' must be digits, like 2026 or 03/2026")
    for c in cv.get("certificates", []):
        if not date_ok(c.get("year")):
            errors.append(f"Certificate {c.get('name')}: year '{c.get('year')}' must be digits, like 2026")
    for p in cv.get("positions", []):
        for k, pres in (("start", False), ("end", True)):
            if not date_ok(p.get(k), pres):
                errors.append(f"Position {p.get('role')}: {k} date '{p.get(k)}' must be digits, like 2026 or 03/2026")
    return errors


def employer_map(cv):
    return {e["id"]: e for e in cv.get("employers", [])}


def has_row(e):
    """An employer gets its own grey timeline row when it has dates."""
    return bool((e.get("start") or "").strip())


def ordered(cv):
    """[('employer', e) | ('position', p)] newest first; positions follow their employer's row."""
    emps = employer_map(cv)
    blocks = []
    for e in emps.values():
        if has_row(e):
            kids = sorted([p for p in cv["positions"] if p.get("employer") == e["id"]], key=sort_key, reverse=True)
            blocks.append((sort_key(e), [("employer", e)] + [("position", k) for k in kids]))
    for p in cv["positions"]:
        e = emps.get(p.get("employer"))
        if not e or not has_row(e):
            blocks.append((sort_key(p), [("position", p)]))
    blocks.sort(key=lambda b: b[0], reverse=True)
    return [item for _, items in blocks for item in items]


def where(p, emps):
    """Organisation shown in the timeline for a position: the client, else the employer."""
    e = emps.get(p.get("employer"), {})
    return p["client"] if placement(p) == "client" and p.get("client") else e.get("organisation", "")


# ---------------------------------------------------------------- builder
class Builder:
    CONTENT_TOP = 1423988
    CONTENT_BOTTOM = 1423988 + 4800600
    HALF = (5343026, 4800600)
    FULL = (11090275, 4800600)

    def __init__(self, template_path, cv, base_dir):
        self.prs = Presentation(template_path)
        self.cv = upgrade(cv)
        self.emps = employer_map(self.cv)
        self.base = base_dir
        self.warnings = []
        self.layouts = {l.name: l for l in self.prs.slide_masters[0].slide_layouts}
        self._grab_prototypes()
        self._clear_slides()

    # -- template plumbing
    def _grab_prototypes(self):
        """Keep the timeline table look and the static closing slide."""
        self.table_proto = None
        self.closing_ids = {}
        for sid, slide in zip(self.prs.slides._sldIdLst, self.prs.slides):
            for s in slide.shapes:
                if s.has_table and self.table_proto is None:
                    self.table_proto = copy.deepcopy(s._element)
            self.closing_ids.setdefault(slide.slide_layout.name, sid)
        if self.table_proto is None:
            raise SystemExit("Template needs one example timeline table")

    def _clear_slides(self):
        keep = None   # every template slide goes; the closing slide is added from its layout
        # "laco_consultant" (the default) is a new slide on the "CV work with a LACO Consultant"
        # layout: its text is part of the layout, the slide only adds the name and photo.
        lst = self.prs.slides._sldIdLst
        for sid in list(lst):
            if sid is keep:
                continue
            self.prs.part.drop_rel(sid.rId)
            lst.remove(sid)
        self.closing = keep

    def _finish(self):
        if self.closing is not None:       # move closing slide to the end
            lst = self.prs.slides._sldIdLst
            lst.remove(self.closing)
            lst.append(self.closing)
        from pptx.opc.packuri import PackURI
        for i, slide in enumerate(self.prs.slides, 1):   # renumber slide parts
            slide.part.partname = PackURI(f"/ppt/slides/slide{i}.xml")

    def new_slide(self, layout):
        return self.prs.slides.add_slide(self.layouts[layout])

    def photo(self, slide, idx):
        p = ph(slide, idx)
        if p is None:
            return
        if self.cv.get("profile", {}).get("noPhoto"):   # freelance CV: no photo
            return
        path = self.cv.get("profile", {}).get("photo")
        if path and path.startswith("data:image"):       # photo embedded by the form
            import base64
            import tempfile
            head, b64 = path.split(",", 1)
            ext = ".png" if "png" in head else ".jpg"
            tmp = tempfile.NamedTemporaryFile(delete=False, suffix=ext)
            tmp.write(base64.b64decode(b64))
            tmp.close()
            path = tmp.name
        elif path and not os.path.isabs(path):
            path = os.path.join(self.base, path)
        if path and os.path.exists(path):
            box_w, box_h = p.width, p.height
            pic = p.insert_picture(path)
            self.frame_photo(pic, box_w, box_h)
        else:
            remove_shape(p)

    def frame_photo(self, pic, box_w, box_h):
        """Crop as the CV builder does: one focus point (x, y in 0..1) and a zoom for every frame."""
        fit = self.cv.get("profile", {}).get("photoFit") or {}
        fx, fy, z = fit.get("x", .5), fit.get("y", .5), max(1.0, float(fit.get("z", 1)))
        iw, ih = pic.image.size
        ia, ba = iw / ih, box_w / box_h
        vw, vh = (ba / ia, 1.0) if ia > ba else (1.0, ia / ba)
        vw, vh = vw / z, vh / z
        left, top = (1 - vw) * fx, (1 - vh) * fy
        pic.crop_left, pic.crop_top = left, top
        pic.crop_right, pic.crop_bottom = 1 - left - vw, 1 - top - vh

    def header(self, slide):
        set_plain(ph(slide, 13), full_name(self.cv["profile"]))
        self.photo(slide, 14)

    # -- slides
    def title_slide(self):
        pr = self.cv["profile"]
        s = self.new_slide("CV title + picture")
        set_plain(ph(s, 10), full_name(pr))
        set_plain(ph(s, 11), pr.get("role", ""))
        tag = ph(s, 12)
        set_plain(tag, pr.get("tagline", ""))
        tag.left, tag.top, tag.width, tag.height = 550862, 4645645, 4657952, 567407   # as in the LACO deck
        self.photo(s, 13)
        h = paras_height_emu([Para(rich(pr.get("tagline", ""), 20, "light"), spc_after=0, ln_spc=0.9)], 4657952)
        if h > 567407 * 1.6:
            self.warnings.append("Title slide: tagline is too long")

    def summary_pages(self):
        ps = []
        for t in self.cv.get("summary", []):
            p = Para(rich(t, 9), align="just", spc_after=9)
            if paras_height_emu([p], SUM_W0) <= SUMMARY_BOX[3]:
                ps.append(p)
                continue
            buf = ""      # a paragraph longer than the box: split between sentences
            for x in re.findall(r"[^.!?]+[.!?]+(?:\s|$)|[^.!?]+$", t) or [t]:
                trial = buf + x
                if buf and paras_height_emu([Para(rich(trial, 9), align="just")], SUM_W0) > SUMMARY_BOX[3] * .9:
                    ps.append(Para(rich(buf.strip(), 9), align="just", spc_after=0))
                    buf = x
                else:
                    buf = trial
            if buf.strip():
                ps.append(Para(rich(buf.strip(), 9), align="just", spc_after=9))
        return paginate(ps, SUM_W0, SUMMARY_BOX[3] * SUM_COLS * (.96 if SUM_COLS > 1 else 1))

    @staticmethod
    def mark_columns(ps0, w=None, h=None, n=3, gap=180000):
        """Walk the column flow. A heading never ends a column: if it and the first line after it do
        not both fit, the paragraph before it gets extra space after (invisible at a column's foot), so
        the heading starts the next column. A heading at a column's top gets the same top spacing as
        the first heading, so every column starts at the same height."""
        w, h = w or SKILLS_BOX[2], h or SKILLS_BOX[3]
        cw, cap, used, prev_h = (w - (n - 1) * gap) / n, h / EMU_PER_PT, 0.0, 0.0
        ps = [copy.copy(p) for p in ps0]
        nl = lambda p: count_lines(p.runs, (cw - p.mar_l) / EMU_PER_PT) if p.runs else 1
        lh = lambda p: p.max_size() * LINE_FACTOR * p.ln_spc
        for j, p in enumerate(ps):
            k = nl(p)
            if is_head(p) and used > 0 and j + 1 < len(ps) and j > 0:
                nx = ps[j + 1]
                need = p.spc_before + lh(p) * k + p.spc_after + nx.spc_before + lh(nx) * min(2, len(ps) - j - 1) + 8
                if used + need > cap:
                    ps[j - 1].spc_after += cap - used + 40   # generous: renderers fit slightly more per column
                    used, p.spc_before = 0.0, 5.65
            # a bullet over several lines is never split over two columns: it moves to the next column whole
            # (with its heading, if it is the first item under one)
            tot = p.spc_before + lh(p) * k + p.spc_after
            if not is_head(p) and k > 1 and used > 0 and used + tot > cap and tot <= cap and j > 0:
                h = ps[j - 1]
                if is_head(h) and j > 1 and not getattr(h, "col_start", False):
                    ps[j - 2].spc_after += cap - (used - prev_h) + 40
                    h.col_start, h.spc_before = True, 5.65
                    used = h.spc_before + lh(h) * nl(h) + h.spc_after
                else:
                    ps[j - 1].spc_after += cap - used + 40
                    used = 0.0
            u0 = used
            for i in range(k):
                hh = lh(p) + (p.spc_before if i == 0 else 0) + (p.spc_after if i == k - 1 else 0)
                if used + hh > cap and used > 0:
                    used = 0.0
                    if i == 0 and is_head(p):
                        p.spc_before = 5.65
                        hh = lh(p) + p.spc_before + (p.spc_after if k == 1 else 0)
                used += hh
            prev_h = used - u0 if used >= u0 else used
        return ps

    def fits3(self, ps):
        return columns_needed(self.mark_columns(ps), SKILLS_BOX[2], SKILLS_BOX[3], 3, 180000) <= 3

    def skill_pages(self):
        pages = self._skill_pages()
        out = []
        for pg in pages:
            m = self.mark_columns(pg)
            if len(pages) == 1 and self.cols_needed(m) < 3:
                m = self.spread_columns(pg) or m
            out.append(m)
        return out

    def cols_needed(self, ps, n=3, gap=180000):
        w, h = SKILLS_BOX[2], SKILLS_BOX[3]
        cw, cap, c, u = (w - (n - 1) * gap) / n, h / EMU_PER_PT, 1, 0.0
        for p in ps:
            k = count_lines(p.runs, (cw - p.mar_l) / EMU_PER_PT) if p.runs else 1
            lh = p.max_size() * LINE_FACTOR * p.ln_spc
            for i in range(k):
                hh = lh + (p.spc_before if i == 0 else 0) + (p.spc_after if i == k - 1 else 0)
                if u + hh > cap and u > 0:
                    c, u = c + 1, 0.0
                u += hh
        return c

    def spread_columns(self, ps0, n=3, gap=180000):
        """Little content: each section gets its own column (hard skills, education, languages ...)."""
        w, h = SKILLS_BOX[2], SKILLS_BOX[3]
        cw, cap = (w - (n - 1) * gap) / n, h / EMU_PER_PT
        groups = []
        for p in ps0:
            if is_head(p) or not groups:
                groups.append([])
            groups[-1].append(copy.copy(p))
        if len(groups) < 2:
            return None
        def g_h(g):
            tot = 0.0
            for p in g:
                k = count_lines(p.runs, (cw - p.mar_l) / EMU_PER_PT) if p.runs else 1
                tot += p.spc_before + p.max_size() * LINE_FACTOR * p.ln_spc * k + p.spc_after
            return tot
        H = [g_h(g) for g in groups]
        col_h = lambda st, end: sum(H[st:end]) - (groups[st][0].spc_before - 5.65)
        m, best = min(n, len(groups)), None
        def cuts(start, left, acc):
            nonlocal best
            if left == 1:
                parts = acc + [start]
                hs = [col_h(st, parts[i + 1] if i + 1 < len(parts) else len(groups)) for i, st in enumerate(parts)]
                if max(hs) <= cap and (best is None or max(hs) < best[0]):
                    best = (max(hs), parts)
                return
            for c in range(start + 1, len(groups) - left + 2):
                cuts(c, left - 1, acc + [start])
        cuts(0, m, [])
        if not best:
            return None
        out, parts = [], best[1]
        for i, st in enumerate(parts):
            end = parts[i + 1] if i + 1 < len(parts) else len(groups)
            hh = col_h(st, end)
            col = [p for g in groups[st:end] for p in g]
            col[0].spc_before = 5.65
            if i + 1 < len(parts):
                col[-1].spc_after += cap - hh + 40   # pad to the foot of the column
            out += col
        return out

    def _skill_pages(self):
        w, h = SKILLS_BOX[2], SKILLS_BOX[3]
        for ln in (1.5, 1.3, 1.15):
            ps = self._skills_paras(ln)
            if self.fits3(ps):
                return [ps]
        pages, cur, last = [], [], None    # more than 3 columns: continue on the next profile slide
        for p in self._skills_paras(1.5):
            if is_head(p):
                last = p
            if cur and not self.fits3(cur + [p]):
                carry = [cur.pop()] if is_head(cur[-1]) else []
                pages.append(cur)
                if carry:
                    cur = carry
                elif is_head(p):
                    cur = []
                else:
                    r = last.runs[0]
                    cur = [Para([Run(r.text + " (continued)", r.style, r.size, r.color)], ln_spc=1.0,
                                spc_before=5.65, spc_after=0)]
            cur.append(p)
        pages.append(cur)
        return pages

    def bio_slide(self):
        cv, pr = self.cv, self.cv["profile"]
        fit_summary_box(cv)
        sums, skills = self.summary_pages(), self.skill_pages()
        global SUMMARY_BOX, SKILLS_BOX
        if SUM_COLS >= SUM_MAXC:
            # the last summary slide uses only the columns it needs; the skills go beside it if they all
            # fit there, else on slides of their own
            last = sums[-1] if sums else []
            lh, nl = paras_height_emu(last, SUM_W0) if last else 0, 1
            while nl < SUM_MAXC and lh > nl * SUMMARY_BOX[3] * (.96 if nl > 1 else 1):
                nl += 1
            wl = nl * SUM_W0 + (nl - 1) * SUM_GAP
            full_box, side = SKILLS_BOX, None
            if nl < SUM_MAXC:
                skx = 550863 + wl + PROF_GAP
                SKILLS_BOX = (skx, 2568654, PROF_R - skx, 3655933)
                side = self.skill_pages()
                if len(side) != 1:
                    side, SKILLS_BOX = None, full_box
            pages = [(sp, None, SUMMARY_BOX, SUM_COLS) for sp in sums[:-1]]
            if side:
                pages.append((last, side[0], (550863, 2568654, wl, 3655933), nl))
            else:
                pages.append((last, None, (550863, 2568654, wl, 3655933), nl))
                pages += [(None, kp, None, 1) for kp in skills]
        else:
            pages = [(sums[i] if i < len(sums) else [Para([])], skills[i] if i < len(skills) else [Para([])], SUMMARY_BOX, SUM_COLS)
                     for i in range(max(len(sums), len(skills)))]
        for sp, kp, sbox, ncol in pages:
            s = self.new_slide("CV bio + small picture")
            set_plain(ph(s, 10), full_name(pr))
            set_plain(ph(s, 14), pr.get("headline", ""))
            self.photo(s, 13)
            summ = ph(s, 12)
            if sp is None:
                remove_shape(summ)
            else:
                self._fill_summary(summ, sp, sbox, ncol)
            box = ph(s, 11)
            if kp is None:
                remove_shape(box)
                continue
            box.left, box.top, box.width, box.height = SKILLS_BOX
            bodyPr = box.text_frame._txBody.find(qn("a:bodyPr"))
            bodyPr.set("numCol", "3")
            bodyPr.set("spcCol", "180000")
            fill_text(box, kp)

    def _fill_summary(self, summ, sp, sbox, ncol):
            summ.left, summ.top, summ.width, summ.height = sbox
            sbp = summ.text_frame._txBody.find(qn("a:bodyPr"))
            sbp.set("numCol", str(ncol))   # the layout has 2 columns here
            if ncol > 1:
                sbp.set("spcCol", str(SUM_GAP))
            fill_text(summ, sp)

    def _skills_paras(self, ln):
        cv = self.cv

        def head(t, first=False):
            return Para([Run(t, "bold", 10, DARK_BLUE)], ln_spc=1.0,
                        spc_before=5.65 if first else 11.75, spc_after=0)

        def item(t):   # **key skill** -> Montserrat Medium, the rest Light (as in the LACO deck)
            return Para(rich(t, 8, "light", "medium", DARK_BLUE), bullet=True, bullet_color=TEAL,
                        bullet_size=7.5, mar_l=182245, indent=-171450, ln_spc=ln, spc_after=0)

        out = []
        sk = cv.get("skills", {})
        if sk.get("hard"):
            out.append(head("Hard skills", True))
            out += [item(x) for x in sk["hard"]]
        if sk.get("soft"):
            out.append(head("Soft skills", not out))
            out += [item(x) for x in sk["soft"]]
        if cv.get("education"):
            out.append(head("Education", not out))
            out += [item(f"{e['degree']} - {', '.join(x for x in (e.get('school'), e.get('city')) if x)} | {period(e)}")
                    for e in cv["education"]]
        if cv.get("certificates"):
            out.append(head("Training & certificates", not out))
            out += [item(f"{c['name']}" + (f": **{c['code']}**" if c.get("code") else "")
                         + (f" | {c['year']}" if c.get("year") else "")) for c in cv["certificates"]]
        if cv.get("languages"):
            out.append(head("Languages", not out))
            out += [item(f"{l['language']}: {l['level']}") for l in cv["languages"]]
        return out

    # -- timeline
    def timeline_rows(self):
        rows = []
        for kind, e in ordered(self.cv):
            if e.get("timeline") is False:
                continue  # hidden from the timeline on purpose
            if kind == "employer":
                rows.append(("employer", [(period(e), "bold"), (e["organisation"], "regular"), ("", "bold"),
                                          (e.get("function", ""), "bold")]))
            else:
                # white rows leave Organisation empty (the grey row above names the employer);
                # a consultant at a client gets one row with the client under Project
                if placement(e) == "client" and e.get("client"):
                    rows.append(("project", [(period(e), "bold"), ("", "regular"),
                                             (e["client"], "bold"), (e.get("role", ""), "bold")]))
                    continue
                for pr in (e.get("projects") or [{"name": ""}]):
                    rows.append(("project", [(period(e), "bold"), ("", "regular"),
                                             (pr.get("name", ""), "bold"), (e.get("role", ""), "bold")]))
        return rows

    def timeline_slides(self):
        proto = self.table_proto
        tbl = proto.find(".//" + qn("a:tbl"))
        grid = tbl.find(qn("a:tblGrid")).findall(qn("a:gridCol"))
        widths = [1745580, 2300000, 4492694, 2549726]   # period, organisation (wider), project, function
        if len(grid) == len(widths):
            for g, w in zip(grid, widths):
                g.set("w", str(w))
        else:
            widths = [int(g.get("w")) for g in grid]
        rows = tbl.findall(qn("a:tr"))
        header_row, body_row = rows[0], rows[min(2, len(rows) - 1)]
        top = int(proto.find(".//" + qn("p:xfrm")).find(qn("a:off")).get("y"))
        avail = self.CONTENT_BOTTOM - top
        min_h = 379354
        header_h = max(int(header_row.get("h")), min_h)

        def row_height(cells):
            hmax = 0.0
            for (text, style), w in zip(cells, widths):
                n = count_lines([Run(text, style, 11)], (w - 180000) / EMU_PER_PT) if text else 1
                hmax = max(hmax, n * 11 * LINE_FACTOR * 1.15 + 2 + 72000 / EMU_PER_PT)
            return max(min_h, int(hmax * EMU_PER_PT))

        prepared = [(k, c, row_height(c)) for k, c in self.timeline_rows()]
        pages, cur, used = [], [], header_h
        for r in prepared:
            if cur and used + r[2] > avail:
                pages.append(cur)
                cur, used = [], header_h
            cur.append(r)
            used += r[2]
        if cur:
            pages.append(cur)

        for page in pages:
            s = self.new_slide("CV 1 column")
            self.header(s)
            remove_shape(ph(s, 10))
            frame = copy.deepcopy(proto)
            t = frame.find(".//" + qn("a:tbl"))
            t.find(qn("a:tblPr")).set("bandRow", "0")
            for tr in t.findall(qn("a:tr")):
                t.remove(tr)
            t.append(copy.deepcopy(header_row))
            for kind, cells, h in page:
                tr = copy.deepcopy(body_row)
                tr.set("h", str(h))
                for tc, (text, style) in zip(tr.findall(qn("a:tc")), cells):
                    self._set_cell(tc, text, style, TIMELINE_FILL[kind])
                t.append(tr)
            ids = [int(x.get("id")) for x in s.shapes._spTree.iter(qn("p:cNvPr"))]
            frame.find(".//" + qn("p:cNvPr")).set("id", str(max(ids + [1]) + 1))
            frame.find(".//" + qn("p:cNvPr")).set("name", "Timeline")
            s.shapes._spTree.append(frame)

    @staticmethod
    def _set_cell(tc, text, style, fill):
        body = tc.find(qn("a:txBody"))
        ps = body.findall(qn("a:p"))
        p = ps[0]
        for extra in ps[1:]:
            body.remove(extra)
        for child in list(p):
            if child.tag != qn("a:pPr"):
                p.remove(child)
        if text:
            r = _sub(p, "a:r")
            rpr = _sub(r, "a:rPr", lang="en-GB", sz=1100, b="1" if style == "bold" else "0", i="0")
            sf = _sub(rpr, "a:solidFill")
            _sub(sf, "a:schemeClr", val="tx2")
            _sub(rpr, "a:latin", typeface="Montserrat")
            _sub(r, "a:t").text = text
        _sub(p, "a:endParaRPr", lang="en-GB", sz=1100)
        tcpr = tc.find(qn("a:tcPr"))
        for old in tcpr.findall(qn("a:solidFill")) + tcpr.findall(qn("a:noFill")):
            tcpr.remove(old)
        sf = _sub(tcpr, "a:solidFill")
        if fill[0] == "scheme":
            _sub(sf, "a:schemeClr", val=fill[1])
        else:
            _sub(sf, "a:srgbClr", val=fill[1])

    # -- position cards
    def card_paras(self, p, projects=None, tools=True, cont=False):
        emp = self.emps.get(p.get("employer"), {}).get("organisation", "")
        pl = placement(p)
        runs = [Run(emp, "bold", 12)]
        if pl == "client" and p.get("client"):
            runs += [Run(" | ", "bold", 12), Run(p["client"], "bold", 12, CLIENT_COLOR)]
        elif pl == "internal":
            runs += [Run(" | Internal", "bold", 12)]
        if cont:
            runs.append(Run(" (continued)", "bold", 12))
        out = [Para(runs, spc_after=0),
               Para([Run(" | ".join(x for x in (period(p), p.get("role", "")) if x), "regular", 10.5)]),
               Para([], spc_after=3)]
        allp = p.get("projects", [])

        def num(pr):  # "Project 2" when a position holds several projects
            if len(allp) < 2:
                return ""
            return " " + str(next(i for i, q in enumerate(allp) if q is pr) + 1)

        for pr in (allp if projects is None else projects):
            intro = ([Run(pr["name"], "medium")] if pr.get("name") else [])
            if pr.get("name") and pr.get("description"):
                intro.append(Run(". "))
            intro += rich(pr.get("description", ""))
            bullets = [Para(rich(r), bullet=True, mar_l=171450, indent=-171450)
                       for r in pr.get("responsibilities", [])]
            if pr.get("layout") == "combined":   # one heading, a longer text, then any responsibilities as bullets
                out.append(Para([Run(f"Project{num(pr)} & Responsibilities", "bold", 9)] +
                                ([Run("", br=True)] + intro if intro else [])))
                out.extend(bullets)
            else:
                out.append(Para([Run(f"Project{num(pr)}", "bold", 9)] + ([Run("", br=True)] + intro if intro else [])))
                if bullets:
                    out.append(Para([], spc_after=3))
                    out.append(Para([Run("Responsibilities", "bold", 9)]))
                    out += bullets
            out.append(Para([], spc_after=3))
            if pr.get("tools"):
                out.append(Para([Run("Environment & tools", "bold", 9)]))
                out.append(Para(rich(", ".join(pr["tools"]))))
                out.append(Para([], spc_after=3))
        return out

    def position_slides(self):
        """Positions fill two columns per slide. A position longer than one column continues in
        the next column; only the last slide may have an empty right column.
        A slide whose first position is in cv["pack"] (by its "pk" key) takes up to four positions:
        short, one-column positions are stacked two to a column (never more), as the CV builder's "Up to 4" does."""
        cols = []
        for c in (e for k, e in ordered(self.cv) if k == "position"):
            paras = self.card_paras(c)
            cont = self.card_paras(c, cont=True)[:3]
            for page in paginate(paras[3:], self.HALF[0], self.HALF[1], paras[:3], cont):
                cols.append((c, page))
                if paras_height_emu(page, self.HALF[0]) > self.HALF[1]:
                    self.warnings.append(f"Position '{where(c, self.emps)} ({c.get('role', '')})': "
                                         "one paragraph is longer than a column - split it")
        n_pages = {}
        for c, _ in cols:
            n_pages[id(c)] = n_pages.get(id(c), 0) + 1
        pack = self.cv.get("pack") or {}
        gap = lambda: [Para(runs=[], spc_after=0, ln_spc=1.6)]
        joined = lambda col: [q for k, (_, pg) in enumerate(col) for q in ((gap() + pg) if k else pg)]
        i = 0
        while i < len(cols):
            packed = bool(pack.get(cols[i][0].get("pk", "")))
            slide_cols = []
            for _ in range(2):
                if i >= len(cols):
                    break
                col = [cols[i]]
                i += 1
                while (packed and len(col) < 2 and i < len(cols) and n_pages[id(cols[i][0])] == 1 and n_pages[id(col[-1][0])] == 1
                       and paras_height_emu(joined(col) + gap() + cols[i][1], self.HALF[0]) <= self.HALF[1]):
                    col.append(cols[i])
                    i += 1
                slide_cols.append(joined(col))
            s = self.new_slide("CV 2 columns")
            self.header(s)
            fill_text(ph(s, 10), slide_cols[0])
            if len(slide_cols) > 1:
                fill_text(ph(s, 12), slide_cols[1])
            else:
                remove_shape(ph(s, 12))

    def _properties(self):
        """Mark the file as made by the CV builder (read by the ingest notebook) and give it
        neutral properties: no title, author or thumbnail left over from the template deck."""
        cp = self.prs.core_properties
        cp.title = f"{full_name(self.cv['profile']) or 'CV'} - LACO CV"
        cp.category = MARKER
        cp.author = "LACO CV builder"
        cp.last_modified_by = "LACO CV builder"
        cp.revision = 1
        thumb = os.path.join(os.path.dirname(os.path.abspath(__file__)), "thumbnail.jpeg")
        for part in self.prs.part.package.iter_parts():
            if str(part.partname) == "/docProps/thumbnail.jpeg" and os.path.exists(thumb):
                part._blob = open(thumb, "rb").read()

    def build(self, out_path):
        errors = validate(self.cv)
        if errors:
            raise SystemExit("Fix these first:\n- " + "\n- ".join(errors))
        self.title_slide()
        self.bio_slide()
        self.timeline_slides()
        self.position_slides()
        closing = self.cv.get("closing", "laco_consultant")
        if closing != "none":   # "laco_academy" from old files: consultant slide too
            name = closing[7:] if closing.startswith("layout:") else "CV work with a LACO Consultant"
            if self.cv.get("finalEdits"):
                self.warnings.append("The final slide was edited in the CV builder; this script uses the template's text.")
            s = self.new_slide(name)
            if name == "CV work with a LACO Consultant":
                self.header(s)
            else:   # another layout: the name in the placeholder that asks for it (or the title), the photo in the picture one
                phs = list(s.placeholders)
                asks = {l.placeholder_format.idx for l in self.layouts[name].placeholders
                        if l.has_text_frame and "name" in l.text_frame.text.lower()}
                nm = next((x for x in phs if x.placeholder_format.idx in asks), None) or \
                    next((x for x in phs if x.placeholder_format.type in (1, 3)), None)
                if nm is not None:
                    set_plain(nm, full_name(self.cv["profile"]))
                pic = next((x for x in phs if x.placeholder_format.type == 18), None)
                if pic is not None:
                    self.photo(s, pic.placeholder_format.idx)
        self._finish()
        self._properties()
        self.prs.save(out_path)
        return self.warnings


def main(argv):
    global M
    if len(argv) != 4:
        print(__doc__)
        return 2
    cv_path, template, out = argv[1:]
    M = Metrics()
    with open(cv_path, encoding="utf-8") as f:
        cv = upgrade(json.load(f))
    if os.path.isdir(out):
        out = os.path.join(out, file_name(cv))
    warnings = Builder(template, cv, os.path.dirname(os.path.abspath(cv_path))).build(out)
    print(f"Saved {out}")
    for w in warnings:
        print("WARNING:", w)
    return 1 if warnings else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
