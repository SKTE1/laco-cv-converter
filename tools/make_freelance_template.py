"""Build the freelance LACO CV template from the employee template.

The freelance layouts (no photo, the illustration on the profile slide, the
header band starting at the left) are copied from any freelance LACO CV, with
their pictures. Only the slide layouts are taken: no slide, no notes and no
document properties of that CV end up in the result.

usage: python3 tools/make_freelance_template.py "<a freelance LACO CV>.pptx"
writes templates/LACO CV template (freelance).pptx
"""
import re, sys, zipfile, posixpath
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
BASE = ROOT / 'templates' / 'LACO CV template.pptx'
OUT = ROOT / 'templates' / 'LACO CV template (freelance).pptx'
NAMES = ['CV title + picture', 'CV bio + small picture', 'CV bio + small picture 2', 'CV 1 column', 'CV 2 columns',
         'CV 3 columns', 'CV 3x2 columns', 'CV 4 columns', 'CV empty', 'CV work with a LACO Consultant']

def shrink(data, name):
    # a very large photo (the office photo is ~6 MB) is resized to 2000 px wide, as in the employee template
    if len(data) < 1_000_000 or not name.lower().endswith(('.jpg', '.jpeg')): return data
    import io
    from PIL import Image
    im = Image.open(io.BytesIO(data)).convert('RGB')
    if im.width > 2000: im = im.resize((2000, round(im.height * 2000 / im.width)), Image.LANCZOS)
    out = io.BytesIO(); im.save(out, 'JPEG', quality=85, optimize=True); return out.getvalue()

def layouts(z):
    out = {}
    for n in z.namelist():
        if re.fullmatch(r'ppt/slideLayouts/slideLayout\d+\.xml', n):
            m = re.search(r'<p:cSld name="([^"]+)"', z.read(n).decode())
            if m: out[m.group(1).replace('&amp;', '&')] = n
    return out

def main(src):
    base, fl = zipfile.ZipFile(BASE), zipfile.ZipFile(src)
    lb, lf = layouts(base), layouts(fl)
    files = {n: base.read(n) for n in base.namelist()}
    used = set(n for n in files if n.startswith('ppt/media/'))
    same = {}   # a picture the employee template already has is shared, not copied
    for n in used: same.setdefault(files[n], n)
    k = 0
    for name in NAMES:
        if name not in lb or name not in lf: sys.exit(f'layout missing: {name}')
        dst, srcp = lb[name], lf[name]
        rels_src = posixpath.join(posixpath.dirname(srcp), '_rels', posixpath.basename(srcp) + '.rels')
        rels = fl.read(rels_src).decode()
        def media(m):
            nonlocal k
            tgt = posixpath.normpath(posixpath.join(posixpath.dirname(srcp), m.group(1)))
            if not tgt.startswith('ppt/media/'): return m.group(0)
            data = shrink(fl.read(tgt), tgt)
            if data in same: return f'Target="../media/{posixpath.basename(same[data])}"'
            k += 1
            new = f'ppt/media/freelance{k}{posixpath.splitext(tgt)[1]}'
            files[new] = data; used.add(new); same[data] = new
            return f'Target="../media/{posixpath.basename(new)}"'
        rels = re.sub(r'Target="([^"]+)"', media, rels)
        if re.search(r'Type="[^"]*/(slide|notesSlide|comments?)"', rels): sys.exit(f'unexpected link in {srcp}')
        files[dst] = fl.read(srcp)
        files[posixpath.join(posixpath.dirname(dst), '_rels', posixpath.basename(dst) + '.rels')] = rels.encode()
    ct = files['[Content_Types].xml'].decode()
    for ext, typ in (('svg', 'image/svg+xml'), ('jpeg', 'image/jpeg'), ('png', 'image/png'), ('jpg', 'image/jpeg')):
        if any(n.endswith('.' + ext) for n in used) and f'Extension="{ext}"' not in ct:
            ct = ct.replace('<Default ', f'<Default Extension="{ext}" ContentType="{typ}"/><Default ', 1)
    files['[Content_Types].xml'] = ct.encode()
    with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', files.pop('[Content_Types].xml'))
        for n, b in files.items(): z.writestr(n, b)
    print('wrote', OUT)

if __name__ == '__main__':
    main(sys.argv[1])
