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
# full dates (day/month/year) in brackets after "Role, Company"
with tool() as pg:
    got = pg.evaluate("""() => {const L = (t, b) => ({t, bullet: !!b, page: 1, col: 0, x: b ? 10 : 0, ind: b ? 10 : 0});
      const r = markedPositions([L('Data Researcher, Lindegroen Labs(01/08/2018 – 01/09/2019)'), L('Analysed plant genomes in Python', 1),
                                 L('Data Scientist, Acme Labs (01/10/2019 – present)'), L('Built models', 1)], 0);
      return r.positions.map(p => [r.employers.find(e => e.id == p.employer).organisation, p.role, p.start, p.end])}""")
    check(got == [['Lindegroen Labs', 'Data Researcher', '08/2018', '09/2019'], ['Acme Labs', 'Data Scientist', '10/2019', 'Present']],
          f'"Role, Company (01/08/2018 – 01/09/2019)" starts a position ({got})')
    # many such lines, each with one short sentence under it (with or without a full stop)
    jobs = [['Data Researcher', 'Lindegroen Labs', '01/08/2018', '01/09/2019', 'Analysed plant genomes in Python.'],
            ['Data Scientist', 'Acme Labs', '01/10/2019', '31/12/2020', 'Built churn models for retail clients'],
            ['BI Developer', 'Tulip Retail', '01/01/2021', '30/06/2021', 'Dashboards in Power BI.'],
            ['Data Engineer', 'Riverbank Logistics', '01/07/2021', 'present', 'Pipelines in Azure Data Factory for the planning team.']]
    got = pg.evaluate("""J => {const ps = []; for (const [r, c, a, b, s] of J) {ps.push({t: `${r}, ${c} (${a} – ${b})`, page: 1, col: 0, x: 0, ind: 0}); ps.push({t: s, page: 1, col: 0, x: 0, ind: 0})}
      const r = markedPositions(ps, 0); return r.positions.map(p => [r.employers.find(e => e.id == p.employer).organisation, p.role, p.projects[0].description])}""", jobs)
    check(got == [[j[1], j[0], j[4]] for j in jobs], f'a short sentence under each header is its text ({got})')
    # "Company, City | dates" with the role on the next line: the role is still header
    got = pg.evaluate("""() => {const L = t => ({t, page: 1, col: 0, x: 0, ind: 0});
      const r = markedPositions([L('Acme Labs, Gent | 2019 - 2021'), L('Data Scientist'), L('Built churn models for retail clients.')], 0);
      return r.positions.map(p => [r.employers.find(e => e.id == p.employer).organisation, p.role])}""")
    check(len(got) == 1 and got[0][1] == 'Data Scientist' and got[0][0].startswith('Acme Labs'), f'a role line under "Company, City | dates" stays the role ({got})')
    # the other positions written as bullets: only the count splits them off, and only bullets with dates
    got = pg.evaluate("""want => {const L = (t, b) => ({t, bullet: !!b, page: 1, col: 0, x: b ? 10 : 0, ind: b ? 10 : 0});
      const r = markedPositions([L('Data Engineer, Riverbank Logistics (2021 - present)'), L('Built pipelines in Azure', 1),
        L('Migrated the warehouse in 2020', 1), L('BI Developer, Tulip Retail (2019 - 2021)', 1), L('Made dashboards in Power BI', 1),
        L('Data Analyst - Greenfield Energy', 1), L('2017 - 2019', 1), L('Cleaned data in Excel', 1)], want);
      return r.positions.map(p => [r.employers.find(e => e.id == p.employer).organisation, p.role, p.start, p.end, p.projects[0].responsibilities])}""", 3)
    check(got == [['Riverbank Logistics', 'Data Engineer', '2021', 'Present', ['Built pipelines in Azure', 'Migrated the warehouse in 2020']],
                  ['Tulip Retail', 'BI Developer', '2019', '2021', ['Made dashboards in Power BI']],
                  ['Greenfield Energy', 'Data Analyst', '2017', '2019', ['Cleaned data in Excel']]],
          f'bullet headers with dates become positions with a count of 3 ({got})')
    errors += pg.errors
check(not errors, f'no page errors {errors}')
done()
