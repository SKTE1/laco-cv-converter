"""Timeline: an employer with one position on one row shows only its grey row (with the position's project and role).
Reading that PowerPoint back without the stored CV data still finds the position. Needs test_roundtrip.py first."""
import io, zipfile, re
from harness import tool, draft, open_pptx, check, done, OUT

src = OUT / 'lotte-verbeke.pptx'
if not src.exists():
    raise SystemExit('run test_roundtrip.py first: it writes tests/out/lotte-verbeke.pptx')
z = zipfile.ZipFile(src)
tl = ''.join(z.read(n).decode() for n in z.namelist() if re.match(r'ppt/slides/slide\d+\.xml', n) and 'Ardent Logistics' in z.read(n).decode() and '<a:tbl>' in z.read(n).decode())
rows = re.findall(r'<a:tr .*?</a:tr>', tl)
ardent = [r for r in rows if 'Ardent Logistics' in r]
check(len(ardent) == 1, 'Ardent Logistics has one row in the timeline')
check(bool(ardent) and 'Warehouse KPI dashboards' in ardent[0] and 'bi developer' in ardent[0].lower(), 'the grey row holds the project and the role')
check('FFFFFF' not in ardent[0], 'that row is grey')
check(len([r for r in rows if 'Brouwerij Verhaegen' in r]) == 1, 'LACO, with two positions, keeps its white rows')

# without the stored CV data the slides are read as they are
buf = io.BytesIO()
with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as w:
    for n in z.namelist():
        d = z.read(n)
        if n == 'docProps/custom.xml':
            d = re.sub(rb'<property[^>]*name="LacoCv(?:Data|Check)".*?</property>', b'', d, flags=re.S)
        w.writestr(n, d)
plain = OUT / 'lotte-verbeke-plain.pptx'
plain.write_bytes(buf.getvalue())
with tool() as pg:
    open_pptx(pg, plain)
    d = draft(pg)
    emp = {e['id']: e['organisation'] for e in d['employers']}
    ard = [p for p in d['positions'] if emp.get(p['employer']) == 'Ardent Logistics']
    check(len(ard) == 1, f'the Ardent Logistics position is read back ({len(ard)})')
    check(len(d['positions']) == 3, f"three positions in all ({len(d['positions'])})")
    check(not pg.errors, f'no page errors {pg.errors}')
done()
