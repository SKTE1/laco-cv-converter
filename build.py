"""Build the single-file CV builder: src/cv_builder.src.html -> dist/cv_builder.html.
Inlines the slide backgrounds, the Montserrat fonts, the LACO template, the freelance layouts and the built-in Halden template."""
import base64, os
ROOT = os.path.dirname(os.path.abspath(__file__))
P = lambda *p: os.path.join(ROOT, *p)
b64 = lambda p: base64.b64encode(open(p, 'rb').read()).decode()
s = open(P('src', 'cv_builder.src.html'), encoding='utf-8').read()
for k, f in {'__BG1__': 'bg2x_title.webp', '__BG2__': 'bg2x_bio2.webp', '__BG34__': 'bg2x_bio.webp',
             '__BG3__': 'bg2x_content.webp', '__BG5__': 'bg2x_closing.webp', '__BG6__': 'bg2x_consultant.webp',
             '__BGF1__': 'bg2x_fl_title.webp', '__BGF2__': 'bg2x_fl_bio2.webp', '__BGF3__': 'bg2x_fl_content.webp', '__BGF4__': 'bg2x_fl_consultant.webp'}.items():
    if k in s:
        s = s.replace(k, 'data:image/webp;base64,' + b64(P('assets', 'backgrounds', f)))
for k, f in {'__FONT_R__': 'Montserrat[wght].woff', '__FONT_I__': 'Montserrat-Italic[wght].woff'}.items():
    if k in s:
        s = s.replace(k, b64(P('assets', 'fonts', f)))
if '__HALDEN__' in s:
    s = s.replace('__HALDEN__', b64(P('templates', 'Halden CV template (sample).pptx')))
if '__LACO__' in s:   # the LACO template, built in (a file uploaded beside the page cannot be shared)
    s = s.replace('__LACO__', b64(P('templates', 'LACO CV template.pptx')))
if '__FLDELTA__' in s:   # the freelance template, kept as only the parts that differ from the LACO template
    import io, zipfile
    a, f = zipfile.ZipFile(P('templates', 'LACO CV template.pptx')), zipfile.ZipFile(P('templates', 'LACO CV template (freelance).pptx'))
    an, out = set(a.namelist()), io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        for n in f.namelist():
            d = f.read(n)
            if n not in an or a.read(n) != d: z.writestr(zipfile.ZipInfo(n, (2026, 1, 1, 0, 0, 0)), d, zipfile.ZIP_DEFLATED)   # fixed date: the same build every time
    s = s.replace('__FLDELTA__', base64.b64encode(out.getvalue()).decode())
os.makedirs(P('dist'), exist_ok=True)
open(P('dist', 'cv_builder.html'), 'w', encoding='utf-8').write(s)
print('dist/cv_builder.html', len(s), 'bytes')
