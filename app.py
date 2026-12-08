import io, re, base64, zipfile, threading, webbrowser
from pathlib import Path
from flask import Flask, request, send_file, jsonify, render_template
from PIL import Image, ImageOps, ImageDraw, ImageFont
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

app = Flask(__name__)
BASE = Path(__file__).parent
W, H, TOP, G, U = 1829, 2641, 208, 15, 10000   # page units; 1 unit = 10000 EMU
EXT = ('.jpg', '.jpeg', '.png', '.webp', '.bmp')

def kind_of(path):
    folders = '/'.join(path.replace('\\', '/').split('/')[:-1]).lower()
    if 'minor' in folders or 'minnor' in folders: return 'minor'
    if 'major' in folders: return 'major'

def load(data):
    im = ImageOps.exif_transpose(Image.open(io.BytesIO(data))).convert('RGB')
    im.thumbnail((1600, 1600))
    return im

def collect():
    stores, bad = {}, []
    def add(name, kind, path, data):
        if kind is None: return bad.append(path)
        try: img = load(data)
        except Exception: return bad.append(path)
        stores.setdefault(name, {'major': [], 'minor': []})[kind].append((path, img))
    ok = lambda p: p.lower().endswith(EXT) and '__MACOSX' not in p and not Path(p).name.startswith('._')
    for f in request.files.getlist('zip'):
        if not f.filename: continue
        with zipfile.ZipFile(f.stream) as z:
            for n in z.namelist():
                if ok(n): add(Path(f.filename).stem, kind_of(n), n, z.read(n))
    for f in request.files.getlist('dir'):
        p = f.filename
        if not ok(p): continue
        parts = p.split('/')
        i = next((i for i, x in enumerate(parts) if x.lower() in ('major', 'minor', 'minnor')), 0)
        add(parts[max(i - 1, 0)], kind_of(p), p, f.read())
    for kind in ('major', 'minor'):
        for f in request.files.getlist(kind):
            if f.filename: add(request.form.get('head') or 'Store Report', kind, f.filename, f.read())
    natural = lambda x: [int(t) if t.isdigit() else t.lower() for t in re.split(r'(\d+)', x[0])]
    for s in stores.values():
        for k in s: s[k].sort(key=natural)
    return stores, bad

def pages(s, o):
    per, n = int(o['per']), 0
    for kind in ('major', 'minor'):
        for start in range(0, len(s[kind]), per):
            group = [g[1] for g in s[kind][start:start + per]]
            c, r = {1: (1, 1), 2: (2, 1), 4: (2, 2), 6: (2, 3), 9: (3, 3)}[per]
            if len(group) == 1: c, r = 1, 1
            elif len(group) == 2:
                c, r = (1, 2) if all(i.width > i.height for i in group) else (2, 1)
            w, h = (W - (c - 1) * G) / c, (H - TOP - (r - 1) * G) / r
            items = []
            for j, im in enumerate(group):
                x, y, bw, bh = (j % c) * (w + G), TOP + (j // c) * (h + G), w, h
                if o['fit'] == 'c':
                    q = min(w / im.width, h / im.height); bw, bh = im.width * q, im.height * q
                n += 1
                items.append((im, n, x + (w - bw) / 2, y + (h - bh) / 2, bw, bh))
            yield kind, items

def elements(name, kind, items, o, logo):
    """Ek hi layout PPT, PDF aur preview ke liye."""
    title = (o['head'] or name.replace('_', ' ')).upper()
    yield 'box', (0, 0, W, 198), o['hc']
    yield 'text', (30, 15, 1200, 90), title, int(o['hs']), o['tc'], False
    badge = (1260, 62, 360, 72)
    yield 'box', badge, o['ac' if kind == 'major' else 'bc']
    yield 'text', badge, kind.upper(), 44, '#ffffff', True
    if logo:
        q = min(140 / logo.width, 150 / logo.height)
        yield 'img', (1660, 24, logo.width * q, logo.height * q), logo
    for im, n, x, y, w, h in items:
        yield 'img', (x, y, w, h), im
        if o['num']:
            b = (x + 10, y + 10, 85, 62)
            yield 'box', b, '#ffffff'
            yield 'text', b, str(n), 50, o['nc'], True

def font(size):
    for f in ('calibrib.ttf', 'arialbd.ttf', 'DejaVuSans-Bold.ttf'):
        try: return ImageFont.truetype(f, size)
        except OSError: pass
    return ImageFont.load_default(size)

def raster(els):
    page = Image.new('RGB', (W, H), 'white'); d = ImageDraw.Draw(page)
    for e in els:
        x, y, w, h = map(round, e[1])
        if e[0] == 'box': d.rectangle((x, y, x + w, y + h), fill=e[2])
        elif e[0] == 'img':
            im = e[2].resize((max(w, 1), max(h, 1)))
            page.paste(im, (x, y), im if im.mode == 'RGBA' else None)
        else:
            _, _, text, size, color, center = e
            d.text((x + w / 2 if center else x, y + h / 2), text, font=font(size), fill=color, anchor='mm' if center else 'lm')
    return page

def make_pdf(name, s, o, logo):
    imgs = [raster(elements(name, k, it, o, logo)) for k, it in pages(s, o)]
    out = io.BytesIO()
    imgs[0].save(out, 'PDF', save_all=True, append_images=imgs[1:], resolution=91.44)
    return out.getvalue()

def make_pptx(name, s, o, logo):
    p = Presentation(); p.slide_width, p.slide_height = W * U, H * U
    rgb = lambda c: RGBColor.from_string(c[1:].upper())
    for kind, items in pages(s, o):
        sl = p.slides.add_slide(p.slide_layouts[6])
        for e in elements(name, kind, items, o, logo):
            pos = [Emu(int(v * U)) for v in e[1]]
            if e[0] == 'box':
                b = sl.shapes.add_shape(1, *pos); b.fill.solid(); b.fill.fore_color.rgb = rgb(e[2])
                b.line.fill.background(); b.shadow.inherit = False
            elif e[0] == 'img':
                buf = io.BytesIO(); e[2].save(buf, 'PNG' if e[2].mode == 'RGBA' else 'JPEG'); buf.seek(0)
                sl.shapes.add_picture(buf, *pos)
            else:
                _, _, text, size, color, center = e
                tf = sl.shapes.add_textbox(*pos).text_frame; tf.word_wrap = True
                tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
                tf.vertical_anchor = MSO_ANCHOR.MIDDLE
                q = tf.paragraphs[0]; q.alignment = PP_ALIGN.CENTER if center else PP_ALIGN.LEFT
                r = q.add_run(); r.text = text; r.font.size = Pt(size * .79); r.font.bold = True
                r.font.color.rgb = rgb(color)
    out = io.BytesIO(); p.save(out)
    return out.getvalue()

@app.get('/')
def home(): return render_template('index.html')

@app.post('/make/<kind>')
def make(kind):
    from urllib.parse import quote
    try:
        o = request.form
        stores, bad = collect()
        if not stores: return 'Koi photo nahi mili. major / minor folder check karein.', 400
        up = request.files.get('logo')
        src = up.stream if up and up.filename else BASE / 'logo.png'
        logo = Image.open(src).convert('RGBA') if up and up.filename or src.exists() else None
        note = ' | '.join(f"{n}: Major {len(s['major'])}, Minor {len(s['minor'])}" for n, s in stores.items())
        if bad: note += f' | {len(bad)} files skip hui'
        if kind == 'preview':
            out = []
            for name, s in stores.items():
                for k, it in pages(s, o):
                    im = raster(elements(name, k, it, o, logo)); im.thumbnail((400, 600))
                    b = io.BytesIO(); im.save(b, 'JPEG'); out.append(base64.b64encode(b.getvalue()).decode())
            return jsonify(pages=out, note=note)
        fn = make_pptx if kind == 'pptx' else make_pdf
        files = {re.sub(r'[^\w\- ]', '_', n) + '.' + kind: fn(n, s, o, logo) for n, s in stores.items()}
        if len(files) == 1: (name, data), = files.items()
        else:
            b = io.BytesIO()
            with zipfile.ZipFile(b, 'w') as z:
                for n, d in files.items(): z.writestr(n, d)
            name, data = f'Reports_{kind}.zip', b.getvalue()
        res = send_file(io.BytesIO(data), as_attachment=True, download_name=name)
        res.headers['X-Name'], res.headers['X-Note'] = quote(name), quote(note)
        return res
    except Exception as e:
        return f'Error: {e}', 500

if __name__ == '__main__':
    threading.Timer(1.5, lambda: webbrowser.open('http://127.0.0.1:5000')).start()
    app.run(host='127.0.0.1', port=5000)
