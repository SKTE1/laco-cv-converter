"""Skills: category labels before a list and knowledge levels in brackets are left out."""
from harness import tool, check, done

LABELS = [
    ('Programming languages: Python, SQL, Scala', ['Python', 'SQL', 'Scala']),
    ('BI tools: Power BI, Tableau | Cloud: Azure, AWS', ['Power BI', 'Tableau', 'Azure', 'AWS']),
    ('Programming languages:', []),
    ('Languages & frameworks: C#, .NET, React', ['C#', '.NET', 'React']),
    ('Databases: PostgreSQL; MongoDB', ['PostgreSQL', 'MongoDB']),
    ('OS: Windows', ['OS: Windows']),                       # one item: the label stays
    ('Python (Pandas, NumPy), dbt', ['Python (Pandas, NumPy)', 'dbt']),
]
LEVELS = [
    ('Python (advanced), SQL (4/5), Excel [expert]', ['Python', 'SQL', 'Excel']),
    ('dbt (80%), Spark (3 years), Power BI (gevorderd)', ['dbt', 'Spark', 'Power BI']),
    ('Java (basic - intermediate), Scala (★★★)', ['Java', 'Scala']),
    ('Azure (Data Factory, Synapse), SQL Server (2019)', ['Azure (Data Factory, Synapse)', 'SQL Server (2019)']),
]

with tool() as pg:
    for line, want in LABELS:
        got = pg.evaluate('t => skillItems(t)', line)
        check(got == want, f'{line!r} -> {got}')
    for line, want in LEVELS:
        got = pg.evaluate('t => skillItems(t)', line)
        check(got == want, f'{line!r} -> {got}')
    check(not pg.errors, f'no page errors {pg.errors}')
done()
