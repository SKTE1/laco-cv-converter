"""Combined layout ("Project & Responsibilities"): one field holds the text and the bullets. Needs test_roundtrip.py first."""
from harness import tool, draft, open_pptx, check, done, OUT

src = OUT / 'lotte-verbeke.pptx'
if not src.exists():
    raise SystemExit('run test_roundtrip.py first: it writes tests/out/lotte-verbeke.pptx')
with tool() as pg:
    open_pptx(pg, src)
    for v in range(pg.locator('#strip button').count()):
        pg.locator(f'#strip button[data-view="{v}"]').click(); pg.wait_for_timeout(300)
        if pg.locator('#stage [data-r="pos:0"]').count():
            break
    pg.locator('#stage [data-r="pos:0"]').first.click(); pg.wait_for_timeout(500)
    pg.click('#panel [data-a="proj"][data-i="0"]'); pg.wait_for_timeout(400)
    base = 'positions.0.projects.0'
    f = pg.locator(f'#panel textarea[data-k="{base}.description"]')
    check(f.get_attribute('data-t') == 'comb', 'the combined project has one text field')
    check(pg.locator(f'#panel [data-k="{base}.responsibilities"]').count() == 0, 'no separate Responsibilities field')
    before = draft(pg)['positions'][0]['projects'][0]
    check(f.input_value().count('\n• ') == len(before['responsibilities']), 'the bullets show in the field, one per line')
    f.fill('Rebuilt the sales reporting.\n- Modelled the data\n• Trained the users')
    f.dispatch_event('input'); pg.wait_for_timeout(400)
    q = draft(pg)['positions'][0]['projects'][0]
    check(q['description'] == 'Rebuilt the sales reporting.', f"text goes to the description ({q['description']!r})")
    check(q['responsibilities'] == ['Modelled the data', 'Trained the users'], f"bullet lines become responsibilities ({q['responsibilities']})")
    check(not pg.errors, f'no page errors {pg.errors}')
done()
