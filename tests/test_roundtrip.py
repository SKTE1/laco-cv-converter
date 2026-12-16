"""Export a full CV, open it again in fine-tune, and check that nothing changed.

The export stores the CV data and a per-slide text check in docProps/custom.xml, so unchanged slides
come back exactly. Also writes tests/out/lotte-verbeke.pptx, which test_select_box.py uses.
"""
import json
from harness import tool, draft, open_pptx, check, done, FIX, OUT

seed = {'lacoCvDraft': (FIX / 'lotte-verbeke.json').read_text()}
with tool(seed) as pg:
    c = pg.locator('#startCont')
    if c.count() and c.is_visible():
        c.click(); pg.wait_for_timeout(800)
    a = draft(pg)
    with pg.expect_download(timeout=90000) as dl:
        pg.click('#bSave')
    out = OUT / 'lotte-verbeke.pptx'
    dl.value.save_as(out)
    check(dl.value.suggested_filename == 'VERBEKE Lotte.pptx', f'file name {dl.value.suggested_filename}')
    pg.click('#bMode'); pg.wait_for_timeout(500)
    open_pptx(pg, out)
    b = draft(pg)

    diffs = []
    def cmp(path, x, y):
        if isinstance(x, dict):
            for k in set(x) | set(y if isinstance(y, dict) else {}):
                if k in ('id', 'employer'): continue
                cmp(path + '.' + k, x.get(k), (y or {}).get(k) if isinstance(y, dict) else None)
        elif isinstance(x, list):
            if not isinstance(y, list) or len(x) != len(y): diffs.append(f'{path} length'); return
            for i, (p, q) in enumerate(zip(x, y)): cmp(f'{path}[{i}]', p, q)
        elif path.endswith('.photo'):
            if bool(x) != bool(y): diffs.append(path)
        elif (x or '') != (y or ''):
            diffs.append(f'{path}: {x!r} -> {y!r}')
    for k in ['profile', 'summary', 'skills', 'education', 'certificates', 'languages', 'employers', 'positions', 'closing']:
        cmp(k, a.get(k), b.get(k))
    check(not diffs, 'round trip is exact' + ('' if not diffs else ': ' + '; '.join(diffs[:8])))
    check(not pg.errors, f'no page errors {pg.errors}')
done()
