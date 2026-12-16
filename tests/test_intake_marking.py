"""Intake: upload a PDF CV, mark its parts, and check what lands on the slides."""
from harness import tool, draft, start, check, done, FIX

with tool() as pg:
    start(pg, 'intake')
    check(pg.locator('#ikDrop').is_visible(), 'upload zone is shown')
    pg.set_input_files('#ikFile', str(FIX / 'sam-peeters.pdf'))
    pg.wait_for_timeout(3000)
    check(pg.locator('#ikMark').is_visible(), 'marking view opens')

    def box(i):
        h = pg.locator(f'#pages .hot[data-i="{i}"]'); h.scroll_into_view_if_needed(); return h.bounding_box()
    def click(i):
        b = box(i); pg.mouse.click(b['x'] + b['width'] / 2, b['y'] + b['height'] / 2); pg.wait_for_timeout(150)
    def drag(i, j):
        a = box(i); b = box(j); a = box(i)
        pg.mouse.move(a['x'] - 2, a['y'] - 2); pg.mouse.down()
        pg.mouse.move(b['x'] + b['width'] - 4, b['y'] + b['height'] - 2, steps=8); pg.mouse.up(); pg.wait_for_timeout(200)

    click(0)                                                   # name
    pg.click('#markbar [data-mk="go"][data-i="6"]'); drag(1, 9)  # positions
    pg.click('#markbar [data-mk="go"][data-i="3"]'); drag(10, 11)  # languages
    pg.click('#markbar [data-mk="finish"]'); pg.wait_for_timeout(1500)
    check(pg.locator('#ik').is_hidden(), 'marking closes after Finish')

    d = draft(pg)
    emp = {e['id']: e['organisation'] for e in d['employers']}
    pos = [(emp.get(p['employer']), p['client'], p['role']) for p in d['positions']]
    check((d['profile']['first'], d['profile']['last']) == ('Sam', 'Peeters'), f"name is Sam Peeters ({d['profile']['first']} {d['profile']['last']})")
    check(('TMC', 'Northwind Steel', 'Data Analyst') in pos, f'Northwind Steel position read ({pos})')
    check(('TMC', 'Gearline', 'Data & AI Engineer') in pos, 'Gearline position read')
    check(len(d['languages']) > 0, 'languages filled')
    check(not d['summary'] and not d['skills']['hard'] and not d['education'], 'parts that were not marked stay empty')
    check(not pg.errors, f'no page errors {pg.errors}')
done()
