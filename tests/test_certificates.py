"""Certificates (needs test_roundtrip.py first): a line is split into code, date and name, both when a CV is read and when text is added to a field."""
from harness import tool, draft, open_pptx, check, done, OUT

src = OUT / 'lotte-verbeke.pptx'
if not src.exists():
    raise SystemExit('run test_roundtrip.py first: it writes tests/out/lotte-verbeke.pptx')

CASES = [
    ('Microsoft Certified: Power BI Data Analyst Associate (PL-300) – 05/2024',
     {'name': 'Microsoft Certified Power BI Data Analyst Associate', 'code': 'PL-300', 'year': '05/2024'}),
    ('AWS Certified Solutions Architect – Associate | SAA-C03 | Issued Mar 2023 · Expires Mar 2026',
     {'name': 'AWS Certified Solutions Architect – Associate', 'code': 'SAA-C03', 'year': '03/2023'}),
    ('Databricks Certified Data Engineer Associate (2023)',
     {'name': 'Databricks Certified Data Engineer Associate', 'code': '', 'year': '2023'}),
    ('Scrum Master PSM I – Credential ID: 7731-AB92 – behaald 2022',
     {'name': 'Scrum Master PSM I', 'code': '7731-AB92', 'year': '2022'}),
    ('Oracle Database SQL 1Z0-071, 2021', {'name': 'Oracle Database SQL', 'code': '1Z0-071', 'year': '2021'}),
    ('- dbt Fundamentals', {'name': 'dbt Fundamentals', 'code': '', 'year': ''}),
    ('AZ-104: Microsoft Azure Administrator (jan. 2022)', {'name': 'Microsoft Azure Administrator', 'code': 'AZ-104', 'year': '01/2022'}),
    ('Lean Six Sigma Green Belt [Behaald: 12/2019]', {'name': 'Lean Six Sigma Green Belt', 'code': '', 'year': '12/2019'}),
]

with tool() as pg:
    for line, want in CASES:
        got = pg.evaluate('t => splitCert(t)', line)
        check(got == want, f'{line!r} -> {got}')

    # Add from the CV: text added to the certificate name fills code and year too (Lotte Verbeke's CV from test_roundtrip.py)
    open_pptx(pg, src)
    pg.locator('#strip button[data-view="1"]').click(); pg.wait_for_timeout(400)
    pg.click('#stage [data-r="skills"]'); pg.wait_for_timeout(500)
    pg.click('#panel [data-a="sec"][data-i="certificates"]'); pg.wait_for_timeout(400)
    pg.evaluate("""t => addToField(document.querySelector('#panel [data-k="certificates.0.name"]'), t)""",
                'Microsoft Certified: Azure Data Engineer Associate (DP-203) – 11/2023')
    pg.wait_for_timeout(500)
    c = draft(pg)['certificates'][0]
    check(c == {'name': 'Microsoft Certified Azure Data Engineer Associate', 'code': 'DP-203', 'year': '11/2023'}, f'Add fills name, code and year ({c})')
    # text without a code, added to the code field, goes in as it is
    pg.evaluate("""t => addToField(document.querySelector('#panel [data-k="certificates.0.code"]'), t)""", 'X7')
    pg.wait_for_timeout(300)
    c = draft(pg)['certificates'][0]
    check(c['code'] == 'X7' and c['name'] == 'Microsoft Certified Azure Data Engineer Associate', f'plain text in the code field stays as it is ({c})')
    check(not pg.errors, f'no page errors {pg.errors}')
done()
