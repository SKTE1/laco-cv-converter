"""Fine-tune: drag a box over the original CV and add several pieces at once. Needs test_roundtrip.py first."""
from harness import tool, draft, open_pptx, check, done, OUT

src = OUT / 'lotte-verbeke.pptx'
if not src.exists():
    raise SystemExit('run test_roundtrip.py first: it writes tests/out/lotte-verbeke.pptx')
with tool() as pg:
    open_pptx(pg, src)
    pg.locator('#strip button[data-view="1"]').click(); pg.wait_for_timeout(400)
    pg.click('#stage [data-r="skills"]'); pg.wait_for_timeout(500)
    f = pg.locator('#panel textarea[data-k="skills.hard"]')
    f.fill(''); f.dispatch_event('input'); f.click(); pg.wait_for_timeout(300)
    if not pg.locator('#pages .oslide').first.is_visible():
        pg.click('#dTab'); pg.wait_for_timeout(800)
    ps = pg.evaluate_handle("[...document.querySelectorAll('#pages .ot p')].filter(p=>/^\\W*(SQL|dbt|Power BI|DAX)\\s*$/.test(p.textContent.trim()))")
    R = pg.evaluate("a=>a.map(p=>{p.scrollIntoView({block:'center'});return 0})", ps); pg.wait_for_timeout(300)
    R = pg.evaluate("a=>a.map(p=>{const r=p.getBoundingClientRect();return [r.left,r.top,r.right,r.bottom]})", ps)
    check(len(R) == 4, 'the four skills are in the preview')
    l = min(k[0] for k in R) - 6; t = min(k[1] for k in R) - 2; r = max(k[2] for k in R) + 20; b = max(k[3] for k in R) + 1
    pg.mouse.move(l, t); pg.mouse.down(); pg.mouse.move(r, b, steps=6); pg.mouse.up(); pg.wait_for_timeout(300)
    check(pg.locator('#hovSel').is_visible(), 'Add/copy bar shows')
    pg.mouse.move(r + 40, b + 40); pg.wait_for_timeout(500)
    check(pg.locator('#hovSel').is_visible(), 'selection stays when the mouse moves away')
    pg.click('#hovSel [data-g="add"]'); pg.wait_for_timeout(500)
    check(draft(pg)['skills']['hard'] == ['SQL', 'dbt', 'Power BI', 'DAX'], f"skills added in order ({draft(pg)['skills']['hard']})")
done()
