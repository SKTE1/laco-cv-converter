"""Intake: the number of positions the user gives decides how a marked block is split into positions."""
from harness import tool, draft, start, check, done, FIX

def read(count, pdf='ruben-claes.pdf'):
    with tool() as pg:
        start(pg, 'intake')
        pg.set_input_files('#ikFile', str(FIX / pdf))
        pg.wait_for_timeout(3000)
        hots = pg.locator('#pages .hot')
        n = hots.count()
        def box(i):
            h = pg.locator(f'#pages .hot[data-i="{i}"]'); h.scroll_into_view_if_needed(); return h.bounding_box()
        pg.click('#markbar [data-mk="go"][data-i="6"]')
        if count:
            pg.fill('#mkCount', str(count))
        a, b = box(1), box(n - 1)
        pg.mouse.move(a['x'] - 2, a['y'] - 2); pg.mouse.down()
        pg.mouse.move(b['x'] + b['width'] + 40, b['y'] + b['height'] - 2, steps=8); pg.mouse.up(); pg.wait_for_timeout(200)
        pg.click('#markbar [data-mk="next"]'); pg.wait_for_timeout(1500)   # Positions is the last step: Done
        d = draft(pg)
        errors = pg.errors
    emp = {e['id']: e['organisation'] for e in d['employers']}
    return [(emp.get(p['employer']), p['role'], p['start'], p['end'], [q['name'] for q in p['projects']]) for p in d['positions']], errors

without, _ = read(0)
print('      without a count:', without)
got, errors = read(2)
print('      with 2:', got)
check(len(got) == 2, f'two positions with a count of 2 ({len(got)})')
bp = next((p for p in got if p[0] == 'Brightpath Consulting'), None)
check(bp is not None and bp[1] == 'Data Consultant', 'Brightpath position with its role')
check(bp is not None and bp[4] == ['Havenhuis Noord', 'Fietsfabriek Zuid'], f'the two projects stay under Brightpath ({bp and bp[4]})')
check(any(p[0] == 'Kleurwerk NV' and p[1] == 'BI Developer' for p in got), 'Kleurwerk position read')
one, _ = read(3)
check(len(one) == 3, f'a count of 3 gives three positions ({len(one)})')
# dates in a column of their own, the end date on the next line ("03/2022" / "- Present")
for n in (0, 4):
    iw, errors2 = read(n, 'ines-wouters.pdf')
    want = [('Riverbank Logistics', 'Data Engineer', '03/2022', 'Present'), ('Tulip Retail', 'BI Developer', '09/2019', '02/2022'),
            ('Greenfield Energy', 'Data Analyst', '01/2017', '08/2019'), ('Northside Bank', 'Junior Analyst', '07/2015', '12/2016')]
    check([p[:4] for p in iw] == want, f'date column, count {n or "empty"}: four positions top to bottom ({[p[:4] for p in iw]})')
    errors += errors2
check(not errors, f'no page errors {errors}')
done()
