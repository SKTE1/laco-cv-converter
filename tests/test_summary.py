"""Summary: a summary in the first person ("I am … my") is rewritten in the third person, in English and Dutch."""
from harness import tool, check, done

HE = [
    ("I am a data engineer with 5 years of experience. I'm passionate about clean pipelines and I also enjoy coaching my colleagues.",
     'He is a data engineer with 5 years of experience. He is passionate about clean pipelines and he also enjoys coaching his colleagues.'),
    ("In my career I have built data platforms for retail. I work closely with business users and I don't shy away from complex problems.",
     "In his career he has built data platforms for retail. He works closely with business users and he doesn't shy away from complex problems."),
    ('My strengths are structure and calm. People describe me as reliable, and I see myself as a bridge between IT and business.',
     'His strengths are structure and calm. People describe him as reliable, and he sees himself as a bridge between IT and business.'),
    ("Ik ben een data-analist met een passie voor cijfers. In mijn vorige job werkte ik met Power BI. Daarnaast heb ik ervaring met SQL en ik begeleid graag collega's.",
     "Hij is een data-analist met een passie voor cijfers. In zijn vorige job werkte hij met Power BI. Daarnaast heeft hij ervaring met SQL en hij begeleidt graag collega's."),
    ('He is a BI developer certified as PSM I.', 'He is a BI developer certified as PSM I.'),
]

with tool() as pg:
    for src, want in HE:
        got = pg.evaluate("t => thirdPerson(t, 'he')", src)
        check(got == want, f'{src[:40]!r}… -> {got!r}')
    got = pg.evaluate("t => thirdPerson(t, 'she')", HE[0][0])
    check(got.startswith('She is a data engineer') and 'her colleagues' in got, f'with she ({got!r})')
    got = pg.evaluate("t => swapPronoun(t, 'he')", 'She is calm. Her team trusts her and she leads with her heart.')
    check(got == 'He is calm. His team trusts him and he leads with his heart.', f'she to he ({got!r})')
    check(not pg.errors, f'no page errors {pg.errors}')
done()
