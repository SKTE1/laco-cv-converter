# Changelog

The version shown in Settings comes from the first heading below (`build.py` reads it).
Add a new heading at the top for every change that reaches users: the middle number for new behaviour,
the last number for a fix.

## 1.4.1 (2026-12-18)
- Skills: more knowledge levels are left out: "(very good knowledge)", "(good knowledge)", "(goede kennis)", "(basiskennis)", "(advanced level)", "(5 years experience)", and a level after a dash or colon ("Python - very good").
- Skills: one-letter languages (R, C) are kept, and items separated by tabs are split.

## 1.4.0 (2026-12-18)
- Positions: a header ending in an abbreviation ("Data Engineer at Acme N.V.") is no longer read as a sentence.
- Positions: in a one-line header, the order decides the role ("Buyer, Kleurwerk NV"); the job-word list only swaps them when the second part alone is a job.
- Summary: no automatic third person in intake; the He/She switch under the summary rewrites it.

## 1.3.2 (2026-12-18)
- Languages and skills: "improving" is read as a level ("French (improving)").

## 1.3.1 (2026-12-18)
- Marking: with a number of positions, a bullet with a job title and dates can now start a position.
- Marking: when the positions can't be split into the number you gave, the message now stays on screen long enough to read.

## 1.3.0 (2026-12-18)
- Skills: category labels before a list and knowledge levels in brackets are left out.
- Summary: a first-person summary is rewritten in the third person.
- Project & responsibilities: one field for the text and its bullets.
- Timeline: one position under an employer keeps only the grey row.
- Positions: full dates (01/08/2018), "Role, Company" headers and periods over two lines are read.

## 1.2.0 (2026-12-18)
- Certificates: text is split into name, code and date.

## 1.1.0 (2026-12-16)
- Marking: say how many positions a CV has.

## 1.0.0 (2026-12-16)
- First version in this repository.
