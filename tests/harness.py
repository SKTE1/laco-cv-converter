"""Shared set-up for the browser tests.

The built tool (dist/cv_builder.html) is served at https://cvtest.example/cv.html through Playwright
routing, so no web server is needed. JSZip and pdf.js load from cdn.jsdelivr.net as in production;
set LIBS_DIR to a node_modules folder holding jszip and pdfjs-dist to run without internet.
Only fictional people are used (Lotte Verbeke, Sam Peeters, Noor De Smet and the people in fixtures/names).
"""
import json, os, pathlib, sys
from contextlib import contextmanager
from playwright.sync_api import sync_playwright

ROOT = pathlib.Path(__file__).resolve().parent.parent
TOOL = ROOT / 'dist' / 'cv_builder.html'
FIX = ROOT / 'tests' / 'fixtures'
OUT = ROOT / 'tests' / 'out'
URL = 'https://cvtest.example/cv.html'
LIBS = {'jszip@3.10.1/dist/jszip.min.js': 'jszip/dist/jszip.min.js',
        'pdfjs-dist@6.2.108/build/pdf.min.mjs': 'pdfjs-dist/build/pdf.min.mjs',
        'pdfjs-dist@6.2.108/build/pdf.worker.min.mjs': 'pdfjs-dist/build/pdf.worker.min.mjs'}

def _cdn(route):
    libs = os.environ.get('LIBS_DIR')
    if libs:
        for k, v in LIBS.items():
            if route.request.url.endswith(k):
                return route.fulfill(path=os.path.join(libs, v), content_type='text/javascript',
                                     headers={'Access-Control-Allow-Origin': '*'})
    return route.continue_()

def _site(route):
    if route.request.url.split('?')[0] == URL:
        return route.fulfill(path=str(TOOL), content_type='text/html')
    return route.abort()

@contextmanager
def tool(seed=None, viewport=(1440, 810)):
    """Open the tool in a fresh browser. seed: localStorage keys to set before the first load."""
    if not TOOL.exists():
        sys.exit('dist/cv_builder.html is missing: run python3 build.py first')
    OUT.mkdir(exist_ok=True)
    with sync_playwright() as p:
        br = p.chromium.launch()
        ctx = br.new_context(viewport={'width': viewport[0], 'height': viewport[1]}, accept_downloads=True)
        ctx.route('https://cdn.jsdelivr.net/**', _cdn)
        ctx.route('https://cvtest.example/**', _site)
        ctx.route('https://fonts.googleapis.com/**', lambda r: r.abort())
        s = {'lacoCvSettings': json.dumps({'theme': 'dark'}), **(seed or {})}
        ctx.add_init_script("(s=>{if(!sessionStorage.getItem('__seeded')){for(const k in s)localStorage.setItem(k,s[k]);"
                            "sessionStorage.setItem('__seeded','1')}})(" + json.dumps(s) + ")")
        pg = ctx.new_page()
        pg.errors = []
        pg.on('pageerror', lambda e: pg.errors.append(str(e)))
        pg.goto(URL)
        pg.wait_for_timeout(2500)
        try:
            yield pg
        finally:
            br.close()

def draft(pg):
    """The CV as the tool keeps it (localStorage lacoCvDraft)."""
    return pg.evaluate("JSON.parse(localStorage.getItem('lacoCvDraft'))")

def start(pg, mode):
    """Pick intake or fine-tune on the 'What are you working on?' screen."""
    pg.click(f'#start .opt[data-mode="{mode}"]')
    pg.wait_for_timeout(500)

def open_pptx(pg, path):
    """Fine-tune: open a PowerPoint from disk."""
    start(pg, 'finetune')
    with pg.expect_file_chooser() as fc:
        pg.click('#ftLocal')
    fc.value.set_files(str(path))
    pg.wait_for_timeout(5000)

def check(cond, what):
    print(('ok    ' if cond else 'FAIL  ') + what)
    if not cond:
        check.failed = True
check.failed = False

def done():
    sys.exit(1 if check.failed else 0)
