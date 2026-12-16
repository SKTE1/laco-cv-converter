"""Intake: the marked name is used exactly (labels, contact details and titles after a comma are cut off)."""
from harness import tool, draft, start, check, done, FIX

EXPECT = {'a': ('Anne Marie Louise', 'Van den Bossche'), 'b': ('Jan', 'De Smet'), 'c': ('Elke', 'Maes'),
          'd': ("Kobe", "O'Neill"), 'e': ('Hanne', 'Van de Velde'), 'f': ('Jan', 'De Smet')}
for k, want in EXPECT.items():
    with tool() as pg:
        start(pg, 'intake')
        pg.set_input_files('#ikFile', str(FIX / 'names' / f'{k}.pdf'))
        pg.wait_for_timeout(2500)
        ids = pg.evaluate("[...document.querySelectorAll('#pages .hot')].map(h=>h.dataset.i)")
        pg.click('#markbar [data-mk="go"][data-i="0"]')
        for i in ids[:2 if k == 'e' else 1]:       # e.pdf has the first and last name on two lines
            b = pg.locator(f'#pages .hot[data-i="{i}"]').bounding_box()
            pg.mouse.click(b['x'] + b['width'] / 2, b['y'] + b['height'] / 2); pg.wait_for_timeout(120)
        pg.click('#markbar [data-mk="finish"]'); pg.wait_for_timeout(1200)
        p = draft(pg)['profile']
        check((p['first'], p['last']) == want, f"{k}.pdf -> {p['first']} | {p['last']}")
done()
