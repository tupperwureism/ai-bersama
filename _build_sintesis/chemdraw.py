import io, os, math, textwrap
from rdkit import Chem, RDLogger
from rdkit.Chem import rdDepictor
from rdkit.Chem.Draw import rdMolDraw2D
from PIL import Image, ImageDraw, ImageFont

RDLogger.DisableLog("rdApp.*")
rdDepictor.SetPreferCoordGen(True)

FONT = r"C:\Windows\Fonts\segoeui.ttf"
FONTB = r"C:\Windows\Fonts\segoeuib.ttf"
F_LABEL = ImageFont.truetype(FONT, 22)
F_ARROW = ImageFont.truetype(FONT, 22)
F_BIG = ImageFont.truetype(FONT, 34)
F_BIGB = ImageFont.truetype(FONTB, 26)
BL = 44  # px per bond
MAXW = 1750
IMGDIR = None
_count = [0]


def set_dir(d):
    global IMGDIR
    IMGDIR = d
    os.makedirs(d, exist_ok=True)


def tw(font, s):
    b = font.getbbox(s)
    return b[2] - b[0]


def th(font):
    b = font.getbbox("Hg")
    return b[3] - b[1] + 6


def _mol(smi):
    m = Chem.MolFromSmiles(smi)
    if m is None:
        m = Chem.MolFromSmiles(smi, sanitize=False)
        m.UpdatePropertyCache(strict=False)
    return m


def _draw_wavy_cut(dr, x1, y1, x2, y2, tag="", amp=3.8, half_len=15, cycles=2.2):
    dx, dy = x2 - x1, y2 - y1
    L = math.hypot(dx, dy)
    if L < 1e-3:
        return
    ux, uy = dx / L, dy / L
    nx, ny = -uy, ux  # unit normal perpendicular to bond
    mx, my = (x1 + x2) / 2.0, (y1 + y2) / 2.0
    col = (205, 0, 0)
    pts = []
    steps = 48
    for i in range(steps + 1):
        u = -1.0 + 2.0 * i / steps  # -1 .. +1 along normal
        s = u * half_len
        w = amp * math.sin(u * math.pi * cycles)
        pts.append((mx + s * nx + w * ux, my + s * ny + w * uy))
    dr.line(pts, fill=col, width=2)
    if tag:
        tx = mx + (half_len + 10) * nx
        ty = my + (half_len + 10) * ny
        bw = tw(F_ARROW, tag)
        bh = th(F_ARROW)
        dr.text((tx - bw / 2.0, ty - bh / 2.0), tag, fill=col, font=F_ARROW)


def mol_image(smi, cut_info=None):
    """cut_info: None or (mapped_smi, [(m1, m2, tag), ...])"""
    if cut_info is not None:
        mapped_smi, pairs = cut_info
        m = _mol(mapped_smi)
        mp = {a.GetAtomMapNum(): a.GetIdx() for a in m.GetAtoms() if a.GetAtomMapNum()}
        for a in m.GetAtoms():
            a.SetAtomMapNum(0)
        c_orig = Chem.CanonSmiles(smi)
        c_strip = Chem.MolToSmiles(m)
        if c_orig != c_strip:
            raise ValueError(f"Cut SMILES mismatch for {smi}: got {c_strip}")
    else:
        m = _mol(smi)
        mp, pairs = {}, []
    rdDepictor.Compute2DCoords(m)
    conf = m.GetConformer()
    xs = [conf.GetAtomPosition(i).x for i in range(m.GetNumAtoms())]
    ys = [conf.GetAtomPosition(i).y for i in range(m.GetNumAtoms())]
    pad_extra = 28 if pairs else 0
    w = int((max(xs) - min(xs)) / 1.5 * BL + 120 + pad_extra)
    h = int((max(ys) - min(ys)) / 1.5 * BL + 90 + pad_extra)
    w, h = max(w, 100), max(h, 80)
    d = rdMolDraw2D.MolDraw2DCairo(w, h)
    o = d.drawOptions()
    o.fixedBondLength = BL
    o.bondLineWidth = 2
    o.useBWAtomPalette()
    o.padding = 0.08 if pairs else 0.06
    o.minFontSize = 20
    o.addStereoAnnotation = False
    try:
        rdMolDraw2D.PrepareAndDrawMolecule(d, m)
    except Exception:
        d.DrawMolecule(m)
    cut_coords = []
    for m1, m2, tag in pairs:
        p1 = d.GetDrawCoords(mp[m1])
        p2 = d.GetDrawCoords(mp[m2])
        cut_coords.append((p1.x, p1.y, p2.x, p2.y, tag))
    d.FinishDrawing()
    img = Image.open(io.BytesIO(d.GetDrawingText())).convert("RGB")
    if cut_coords:
        dr = ImageDraw.Draw(img)
        for x1, y1, x2, y2, tag in cut_coords:
            _draw_wavy_cut(dr, x1, y1, x2, y2, tag)
    return img


def wrap(text, font, maxw):
    out = []
    for para in text.split("\n"):
        words = para.split(" ")
        line = ""
        for wd in words:
            t = (line + " " + wd).strip()
            if tw(font, t) <= maxw or not line:
                line = t
            else:
                out.append(line)
                line = wd
        out.append(line)
    return out


def label_under(img, label, minw=200, maxw=330):
    if not label:
        return img
    width = max(img.width, minw)
    lines = wrap(label, F_LABEL, max(width, maxw) - 10)
    width = max(width, max(tw(F_LABEL, l) for l in lines) + 12)
    lh = th(F_LABEL)
    H = img.height + lh * len(lines) + 8
    can = Image.new("RGB", (width, H), "white")
    can.paste(img, ((width - img.width) // 2, 0))
    dr = ImageDraw.Draw(can)
    y = img.height + 2
    for l in lines:
        dr.text(((width - tw(F_LABEL, l)) // 2, y), l, fill="black", font=F_LABEL)
        y += lh
    return can


def text_tile(text, font=F_BIG, color="black"):
    lines = text.split("\n")
    w = max(tw(font, l) for l in lines) + 24
    lh = th(font)
    h = lh * len(lines) + 16
    can = Image.new("RGB", (w, h), "white")
    dr = ImageDraw.Draw(can)
    for i, l in enumerate(lines):
        dr.text(((w - tw(font, l)) // 2, 8 + i * lh), l, fill=color, font=font)
    return can


def arrow_tile(above="", below="", retro=False):
    al = above.split("\n") if above else []
    bl = below.split("\n") if below else []
    lh = th(F_ARROW)
    tws = [tw(F_ARROW, l) for l in al + bl] or [0]
    L = max(110, max(tws) + 30)
    w = L + 20
    top = lh * len(al) + 10
    bot = lh * len(bl) + 10
    hh = max(top, bot)
    h = hh * 2 + 20
    can = Image.new("RGB", (w, h), "white")
    dr = ImageDraw.Draw(can)
    y = h // 2
    x0, x1 = 10, 10 + L
    col = (180, 0, 0) if retro else (0, 0, 0)
    if retro:
        dr.line([(x0, y - 5), (x1 - 12, y - 5)], fill=col, width=3)
        dr.line([(x0, y + 5), (x1 - 12, y + 5)], fill=col, width=3)
        dr.line([(x1 - 22, y - 16), (x1, y), (x1 - 22, y + 16)], fill=col, width=3)
    else:
        dr.line([(x0, y), (x1 - 4, y)], fill=col, width=3)
        dr.polygon([(x1, y), (x1 - 18, y - 9), (x1 - 18, y + 9)], fill=col)
    for i, l in enumerate(al):
        yy = y - 12 - lh * (len(al) - i)
        dr.text((x0 + (L - tw(F_ARROW, l)) // 2, yy), l, fill=col, font=F_ARROW)
    for i, l in enumerate(bl):
        yy = y + 14 + lh * i
        dr.text((x0 + (L - tw(F_ARROW, l)) // 2, yy), l, fill=col, font=F_ARROW)
    return can


def scheme(items, name=None):
    """items: ('m', smiles, label[, cut_info]) | ('t', text) | ('+',) | ('r', above, below) | ('f', above, below)"""
    tiles = []
    for it in items:
        k = it[0]
        if k == "m":
            cut_info = it[3] if len(it) > 3 else None
            tiles.append(label_under(mol_image(it[1], cut_info=cut_info), it[2] if len(it) > 2 else ""))
        elif k == "t":
            tiles.append(label_under(text_tile(it[1]), it[2] if len(it) > 2 else ""))
        elif k == "+":
            tiles.append(text_tile("+"))
        elif k in ("r", "f"):
            tiles.append(arrow_tile(it[1] if len(it) > 1 else "", it[2] if len(it) > 2 else "", retro=(k == "r")))
    rows, cur, cw = [], [], 0
    for t in tiles:
        if cur and cw + t.width > MAXW:
            rows.append(cur)
            cur, cw = [], 0
        cur.append(t)
        cw += t.width + 6
    if cur:
        rows.append(cur)
    W = max(sum(t.width + 6 for t in r) for r in rows) + 10
    H = sum(max(t.height for t in r) + 18 for r in rows) + 10
    can = Image.new("RGB", (W, H), "white")
    y = 5
    for r in rows:
        rh = max(t.height for t in r)
        x = 5
        for t in r:
            can.paste(t, (x, y + (rh - t.height) // 2))
            x += t.width + 6
        y += rh + 18
    _count[0] += 1
    path = os.path.join(IMGDIR, (name or "skema_%03d" % _count[0]) + ".png")
    can.save(path)
    return path


def cycle(center, nodes, steps, name):
    """nodes: list of text; steps[i]: label for arrow from node i to node i+1"""
    n = len(nodes)
    W, H = 1500, 1150
    cx, cy, rx, ry = W // 2, H // 2, 470, 360
    can = Image.new("RGB", (W, H), "white")
    dr = ImageDraw.Draw(can)
    F = ImageFont.truetype(FONT, 24)
    FB = ImageFont.truetype(FONTB, 26)
    pos = []
    for i in range(n):
        a = -math.pi / 2 + 2 * math.pi * i / n
        pos.append((cx + rx * math.cos(a), cy + ry * math.sin(a), a))
    boxes = []
    for i, (x, y, a) in enumerate(pos):
        lines = nodes[i].split("\n")
        w = max(tw(F, l) for l in lines) + 24
        h = th(F) * len(lines) + 16
        boxes.append((x - w / 2, y - h / 2, x + w / 2, y + h / 2))
    # arrows
    for i in range(n):
        j = (i + 1) % n
        a1, a2 = pos[i][2], pos[j][2]
        if a2 < a1:
            a2 += 2 * math.pi
        pts = []
        for k in range(41):
            t = a1 + (a2 - a1) * (0.22 + 0.56 * k / 40)
            pts.append((cx + rx * math.cos(t), cy + ry * math.sin(t)))
        dr.line(pts, fill=(0, 70, 160), width=4)
        (xa, ya), (xb, yb) = pts[-2], pts[-1]
        ang = math.atan2(yb - ya, xb - xa)
        p1 = (xb - 20 * math.cos(ang - 0.45), yb - 20 * math.sin(ang - 0.45))
        p2 = (xb - 20 * math.cos(ang + 0.45), yb - 20 * math.sin(ang + 0.45))
        dr.polygon([(xb, yb), p1, p2], fill=(0, 70, 160))
        tm = (a1 + a2) / 2
        lx = cx + (rx + 95) * math.cos(tm)
        ly = cy + (ry + 80) * math.sin(tm)
        lx2 = cx + (rx - 150) * math.cos(tm)
        ly2 = cy + (ry - 120) * math.sin(tm)
        lab = steps[i].split("\n")
        # inner label (step name)
        hh = th(F) * len(lab)
        for k, l in enumerate(lab):
            dr.text((lx2 - tw(F, l) / 2, ly2 - hh / 2 + k * th(F)), l, fill=(160, 0, 0), font=F)
    for i, b in enumerate(boxes):
        dr.rounded_rectangle(b, radius=12, fill=(240, 246, 255), outline=(0, 0, 0), width=2)
        lines = nodes[i].split("\n")
        for k, l in enumerate(lines):
            dr.text(((b[0] + b[2]) / 2 - tw(F, l) / 2, b[1] + 8 + k * th(F)), l, fill="black", font=F)
    cl = center.split("\n")
    for k, l in enumerate(cl):
        dr.text((cx - tw(FB, l) / 2, cy - th(FB) * len(cl) / 2 + k * th(FB)), l, fill="black", font=FB)
    path = os.path.join(IMGDIR, name + ".png")
    can.save(path)
    return path
