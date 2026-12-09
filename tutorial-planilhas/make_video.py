#!/usr/bin/env python3
"""Gera um vídeo tutorial de planilhas (estilo Excel) com legendas embutidas."""
import copy
import math
import re
import subprocess
import sys

from PIL import Image, ImageDraw, ImageFont

S = 1.5                      # escala: desenhamos em 1280x720 e exportamos 1920x1080
W, H = 1280, 720
FPS = 30
FD = '/usr/share/fonts/opentype/inter/'
_fc = {}


def F(size, w='Regular'):
    k = (size, w)
    if k not in _fc:
        _fc[k] = ImageFont.truetype(FD + f'Inter-{w}.otf', round(size * S))
    return _fc[k]


_md = ImageDraw.Draw(Image.new('RGB', (10, 10)))


def tw(t, size=13, w='Regular'):
    return _md.textlength(t, font=F(size, w)) / S


GREEN = '#217346'
GREEN_D = '#185c37'
ORANGE = '#ff8a00'
REF_COLORS = ['#3b6fd4', '#d0403a', '#8a5cc2', '#2aa5c4']

# ---------------------------------------------------------------- layout
TITLE_H = 34
TABS_Y, TABS_H = 34, 30
RIB_Y, RIB_H = 64, 80
FB_Y, FB_H = 150, 28
GRID_Y = 184
CH_H = 24
RH_W = 44
ROW_H = 26
GRID_BOTTOM = 568
SHEET_Y, SHEET_H = 568, 26
STATUS_Y = 594
SUB_Y = 610
COLS = 'ABCDEFGHIJKL'
DEFW = 105
NROWS = 14

TABS = ['Arquivo', 'Página Inicial', 'Inserir', 'Layout da Página', 'Fórmulas', 'Dados', 'Revisão', 'Exibir']
TABKEY = {'home': 'Página Inicial', 'insert': 'Inserir', 'data': 'Dados'}
RIBBONS = {
    'home': [
        ('Área de Transferência', [('paste', 'Colar')]),
        ('Fonte', [('bold', 'Negrito'), ('italic', 'Itálico'), ('underline', 'Sublinhado'),
                   ('fill', 'Cor de Preenchimento'), ('fontcolor', 'Cor da Fonte')]),
        ('Alinhamento', [('alignl', 'Esquerda'), ('alignc', 'Centro')]),
        ('Número', [('currency', 'Moeda'), ('percent', 'Porcentagem')]),
        ('Edição', [('sum', 'AutoSoma'), ('sortfilter', 'Classificar')]),
    ],
    'insert': [
        ('Tabelas', [('table', 'Tabela')]),
        ('Ilustrações', [('pics', 'Imagens')]),
        ('Gráficos', [('chartcol', 'Colunas'), ('chartline', 'Linhas'), ('chartpie', 'Pizza')]),
    ],
    'data': [
        ('Classificar e Filtrar', [('sortaz', 'Classificar A a Z'), ('sortza', 'Classificar Z a A'),
                                   ('filter', 'Filtro')]),
        ('Ferramentas de Dados', [('dupes', 'Remover Duplicadas')]),
    ],
}


def cw(st, ci):
    return st['colw'].get(ci, DEFW)


def col_x(st, ci):
    return RH_W + sum(cw(st, c) for c in range(ci))


def row_y(ri):
    return GRID_Y + CH_H + (ri - 1) * ROW_H


def cell_rect(st, ci, ri):
    return (col_x(st, ci), row_y(ri), cw(st, ci), ROW_H)


def pc(name):
    m = re.match(r'([A-Z])(\d+)$', name)
    return (COLS.index(m[1]), int(m[2]))


def pr(name):
    parts = name.split(':')
    a, b = pc(parts[0]), pc(parts[-1])
    return (min(a[0], b[0]), min(a[1], b[1]), max(a[0], b[0]), max(a[1], b[1]))


def cname(ci, ri):
    return f'{COLS[ci]}{ri}'


def range_rect(st, rng):
    c1, r1, c2, r2 = rng
    x, y = col_x(st, c1), row_y(r1)
    return (x, y, col_x(st, c2) + cw(st, c2) - x, row_y(r2) + ROW_H - y)


def layout(st):
    T = {}
    x = 14
    for name in TABS:
        w = tw(name, 12.5, 'Medium') + 20
        T['tab:' + name] = (x, TABS_Y + 2, w, TABS_H - 4)
        x += w + 2
    T['tabsrow'] = (6, TABS_Y + 1, x, TABS_H - 2)
    x = 10
    for glabel, btns in RIBBONS[st['tab']]:
        gx = x
        for key, label in btns:
            bw = max(56, tw(label, 10.5) + 14)
            T['btn:' + key] = (x, RIB_Y + 5, bw, 54)
            x += bw + 4
        lw_ = tw(glabel, 9.5) + 10
        if x - gx < lw_:
            x = gx + lw_
        T['grp:' + glabel] = (gx, RIB_Y, x - gx, RIB_H)
        x += 16
    T['ribbon'] = (2, RIB_Y + 1, W - 4, RIB_H - 2)
    T['namebox'] = (8, FB_Y + 2, 84, FB_H - 4)
    T['fbar'] = (100, FB_Y + 2, W - 108, FB_H - 4)
    T['colhdr'] = (RH_W, GRID_Y, W - RH_W, CH_H)
    T['rowhdr'] = (0, GRID_Y + CH_H, RH_W, GRID_BOTTOM - GRID_Y - CH_H)
    T['sheettabs'] = (4, SHEET_Y + 1, 150, SHEET_H - 2)
    return T


MENU_ITEMS = [('asc', 'Classificar do Menor para o Maior'), ('desc', 'Classificar do Maior para o Menor'),
              ('sep', ''), ('lbl', 'Filtrar por valor:'), ('chk', '(Selecionar Tudo)')]


def menu_box(st):
    ax, ay, aw, ah = target_rect(st, 'farrow:D')
    mw = 270
    x = ax + aw - mw
    y = row_y(1) + ROW_H + 2
    return x, y, mw


def menu_items(st):
    x, y, mw = menu_box(st)
    out = {}
    yy = y + 6
    for key, label in MENU_ITEMS:
        h = 9 if key == 'sep' else 26
        out[key] = (x + 4, yy, mw - 8, h)
        yy += h
    return out


def target_rect(st, t):
    if isinstance(t, tuple):
        return (t[0] - 1, t[1] - 1, 2, 2)
    if t.startswith('colborder:'):
        ci = COLS.index(t[10:])
        x = col_x(st, ci) + cw(st, ci)
        return (x - 3, GRID_Y, 6, CH_H)
    if t == 'handle':
        x, y, w, h = range_rect(st, st['sel'])
        return (x + w - 4, y + h - 4, 8, 8)
    if t.startswith('farrow:'):
        ci = COLS.index(t[7:])
        x, y, w, h = cell_rect(st, ci, 1)
        return (x + w - 20, y + 4, 17, 18)
    if t.startswith('menu:'):
        return menu_items(st)[t[5:]]
    if re.match(r'[A-Z]\d+(:[A-Z]\d+)?$', t):
        return range_rect(st, pr(t))
    return layout(st)[t]


def center(r):
    return (r[0] + r[2] / 2, r[1] + r[3] / 2)


# ---------------------------------------------------------------- formatting
def num_pt(v, dec=None):
    if dec is not None:
        s = f'{v:,.{dec}f}'
        return s.replace(',', 'X').replace('.', ',').replace('X', '.')
    if float(v).is_integer():
        return str(int(v))
    return f'{v}'.replace('.', ',')


def is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def fmt_val(c):
    v = c.get('v')
    if v is None:
        return ''
    if is_num(v):
        if c.get('fmt') == 'moeda':
            return 'R$ ' + num_pt(v, 2)
        return num_pt(v)
    return str(v)


def raw_val(c):
    if c.get('f'):
        return c['f']
    v = c.get('v')
    if v is None:
        return ''
    return num_pt(v) if is_num(v) else str(v)


REF_RE = re.compile(r'[A-Z]\d+(?::[A-Z]\d+)?')


def formula_refs(text):
    if not text.startswith('='):
        return []
    return REF_RE.findall(text)


# ---------------------------------------------------------------- drawing helpers
class G:
    def __init__(s, img):
        s.img = img
        s.d = ImageDraw.Draw(img)

    def rect(s, x, y, w, h, fill=None, outline=None, width=1, r=0):
        box = [x * S, y * S, max(x * S, (x + w) * S - 1), max(y * S, (y + h) * S - 1)]
        lw = max(1, round(width * S))
        if r:
            s.d.rounded_rectangle(box, r * S, fill=fill, outline=outline, width=lw)
        else:
            s.d.rectangle(box, fill=fill, outline=outline, width=lw)

    def line(s, x1, y1, x2, y2, fill, width=1):
        s.d.line([x1 * S, y1 * S, x2 * S, y2 * S], fill=fill, width=max(1, round(width * S)))

    def lines(s, pts, fill, width=1):
        s.d.line([(x * S, y * S) for x, y in pts], fill=fill, width=max(1, round(width * S)), joint='curve')

    def text(s, x, y, t, size=13, w='Regular', fill='#222', anchor='lm'):
        s.d.text((x * S, y * S), t, font=F(size, w), fill=fill, anchor=anchor)

    def poly(s, pts, fill=None, outline=None):
        s.d.polygon([(x * S, y * S) for x, y in pts], fill=fill, outline=outline)

    def ellipse(s, x, y, w, h, fill=None, outline=None, width=1):
        s.d.ellipse([x * S, y * S, (x + w) * S, (y + h) * S], fill=fill, outline=outline,
                    width=max(1, round(width * S)))

    def pie(s, x, y, w, h, a0, a1, fill):
        s.d.pieslice([x * S, y * S, (x + w) * S, (y + h) * S], a0, a1, fill=fill)

    def dashed_rect(s, x, y, w, h, fill, width=1.5, dash=5):
        for (x1, y1, x2, y2) in [(x, y, x + w, y), (x + w, y, x + w, y + h), (x, y + h, x + w, y + h), (x, y, x, y + h)]:
            L = math.hypot(x2 - x1, y2 - y1)
            n = max(1, int(L / dash))
            for i in range(0, n, 2):
                a, b = i / n, min(1, (i + 1) / n)
                s.line(x1 + (x2 - x1) * a, y1 + (y2 - y1) * a, x1 + (x2 - x1) * b, y1 + (y2 - y1) * b, fill, width)


def ease(q):
    q = max(0.0, min(1.0, q))
    return 4 * q * q * q if q < 0.5 else 1 - (-2 * q + 2) ** 3 / 2


def mix(c1, c2, a):
    c1 = tuple(int(c1[i:i + 2], 16) for i in (1, 3, 5))
    c2 = tuple(int(c2[i:i + 2], 16) for i in (1, 3, 5))
    return '#%02x%02x%02x' % tuple(round(c1[i] + (c2[i] - c1[i]) * a) for i in range(3))


def wrap(text, size, maxw, w='Regular'):
    words, lines, cur = text.split(), [], ''
    for wd in words:
        t = (cur + ' ' + wd).strip()
        if tw(t, size, w) <= maxw or not cur:
            cur = t
        else:
            lines.append(cur)
            cur = wd
    if cur:
        lines.append(cur)
    return lines


# ---------------------------------------------------------------- icons
def draw_icon(g, key, cx, cy):
    ink = '#333'
    if key == 'paste':
        g.rect(cx - 9, cy - 10, 18, 22, fill='#f4dfb3', outline='#8a6d3b', width=1.2, r=2)
        g.rect(cx - 5, cy - 13, 10, 6, fill='#cfcfcf', outline='#666', width=1, r=1)
        g.rect(cx - 5, cy - 2, 10, 11, fill='white', outline='#888', width=1)
    elif key == 'bold':
        g.text(cx, cy, 'N', 20, 'Bold', ink, 'mm')
    elif key == 'italic':
        g.text(cx, cy, 'I', 20, 'Italic', ink, 'mm')
    elif key == 'underline':
        g.text(cx, cy - 2, 'S', 19, 'Regular', ink, 'mm')
        g.line(cx - 7, cy + 10, cx + 7, cy + 10, ink, 1.5)
    elif key == 'fill':
        g.poly([(cx - 8, cy - 2), (cx - 1, cy - 10), (cx + 7, cy - 2), (cx, cy + 5)], fill='white', outline=ink)
        g.ellipse(cx + 6, cy - 1, 4, 5, fill='#555')
        g.rect(cx - 11, cy + 8, 22, 5, fill='#92d050')
    elif key == 'fontcolor':
        g.text(cx, cy - 3, 'A', 18, 'SemiBold', ink, 'mm')
        g.rect(cx - 10, cy + 8, 20, 5, fill='#e02020')
    elif key in ('alignl', 'alignc'):
        for i, ln in enumerate([18, 12, 18, 12]):
            x0 = cx - 9 if key == 'alignl' else cx - ln / 2
            g.line(x0, cy - 8 + i * 5.5, x0 + ln, cy - 8 + i * 5.5, ink, 1.6)
    elif key == 'currency':
        g.text(cx, cy, 'R$', 16, 'Bold', ink, 'mm')
    elif key == 'percent':
        g.text(cx, cy, '%', 19, 'Bold', ink, 'mm')
    elif key == 'sum':
        g.text(cx, cy, 'Σ', 23, 'Bold', ink, 'mm')
    elif key in ('sortfilter', 'sortaz', 'sortza'):
        a, b = ('Z', 'A') if key == 'sortza' else ('A', 'Z')
        g.text(cx - 6, cy - 6, a, 11, 'Bold', '#1f5fbf', 'mm')
        g.text(cx - 6, cy + 7, b, 11, 'Bold', '#c0392b', 'mm')
        g.line(cx + 6, cy - 10, cx + 6, cy + 10, ink, 1.5)
        g.poly([(cx + 2, cy + 6), (cx + 10, cy + 6), (cx + 6, cy + 12)], fill=ink)
    elif key == 'filter':
        g.poly([(cx - 11, cy - 9), (cx + 11, cy - 9), (cx + 2, cy + 1), (cx + 2, cy + 10), (cx - 2, cy + 8),
                (cx - 2, cy + 1)], fill='#555')
    elif key == 'dupes':
        g.rect(cx - 10, cy - 10, 14, 14, fill='white', outline=ink, width=1.3)
        g.rect(cx - 4, cy - 4, 14, 14, fill='#dbe8ff', outline=ink, width=1.3)
    elif key == 'table':
        g.rect(cx - 11, cy - 9, 22, 18, fill='white', outline=ink, width=1.3)
        g.rect(cx - 11, cy - 9, 22, 5, fill='#4472c4')
        for i in (1, 2):
            g.line(cx - 11 + i * 7.3, cy - 9, cx - 11 + i * 7.3, cy + 9, ink, 1)
        g.line(cx - 11, cy + 2, cx + 11, cy + 2, ink, 1)
    elif key == 'pics':
        g.rect(cx - 11, cy - 9, 22, 18, fill='#dff0ff', outline=ink, width=1.3)
        g.poly([(cx - 10, cy + 8), (cx - 3, cy - 2), (cx + 3, cy + 5), (cx + 6, cy + 1), (cx + 10, cy + 8)], fill='#4f9d4f')
        g.ellipse(cx + 3, cy - 7, 5, 5, fill='#f2b01e')
    elif key == 'chartcol':
        for i, (hh, col) in enumerate([(10, '#4472c4'), (18, '#4472c4'), (14, '#4472c4')]):
            g.rect(cx - 10 + i * 7.5, cy + 10 - hh, 5.5, hh, fill=col)
        g.line(cx - 12, cy + 10, cx + 12, cy + 10, ink, 1.2)
    elif key == 'chartline':
        g.lines([(cx - 11, cy + 7), (cx - 4, cy - 1), (cx + 2, cy + 4), (cx + 11, cy - 8)], '#4472c4', 2)
        g.line(cx - 12, cy + 10, cx + 12, cy + 10, ink, 1.2)
    elif key == 'chartpie':
        g.pie(cx - 10, cy - 10, 20, 20, 0, 250, '#4472c4')
        g.pie(cx - 10, cy - 10, 20, 20, 250, 360, '#ed7d31')


# ---------------------------------------------------------------- app drawing
def draw_formula_text(g, x, y, text, size=13, caret=False, base='#222'):
    refs = formula_refs(text)
    colors = {}
    for r in refs:
        colors.setdefault(r, REF_COLORS[len(colors) % len(REF_COLORS)])
    pos = 0
    for m in (REF_RE.finditer(text) if text.startswith('=') else []):
        if m.start() > pos:
            seg = text[pos:m.start()]
            g.text(x, y, seg, size, 'Regular', base)
            x += tw(seg, size)
        seg = m.group()
        g.text(x, y, seg, size, 'Regular', colors[seg])
        x += tw(seg, size)
        pos = m.end()
    seg = text[pos:]
    g.text(x, y, seg, size, 'Regular', base)
    x += tw(seg, size)
    if caret:
        g.line(x + 1, y - 8, x + 1, y + 8, '#111', 1.2)
    return colors


def draw_app(g, st, T):
    # barra de título
    g.rect(0, 0, W, TITLE_H, fill=GREEN)
    g.rect(10, 7, 20, 20, fill='#107c41', outline='white', width=1, r=4)
    g.text(20, 17, 'X', 13, 'Bold', 'white', 'mm')
    g.text(W / 2, TITLE_H / 2, 'Pasta1 - Excel', 13, 'Medium', 'white', 'mm')
    for i in range(3):
        xx = W - 110 + i * 38
        if i == 0:
            g.line(xx, 17, xx + 12, 17, 'white', 1.2)
        elif i == 1:
            g.rect(xx, 11, 12, 12, outline='white', width=1.2)
        else:
            g.line(xx, 11, xx + 12, 23, 'white', 1.2)
            g.line(xx + 12, 11, xx, 23, 'white', 1.2)

    # guias
    g.rect(0, TABS_Y, W, TABS_H, fill='#f3f2f1')
    active = TABKEY[st['tab']]
    for name in TABS:
        x, y, w, h = T['tab:' + name]
        if name == active:
            g.text(x + w / 2, y + h / 2, name, 12.5, 'SemiBold', GREEN, 'mm')
            tl = tw(name, 12.5, 'SemiBold')
            g.rect(x + w / 2 - tl / 2, y + h - 2, tl, 3, fill=GREEN, r=1)
        else:
            g.text(x + w / 2, y + h / 2, name, 12.5, 'Medium', '#444', 'mm')

    # faixa de opções
    g.rect(0, RIB_Y, W, RIB_H, fill='white')
    g.line(0, RIB_Y + RIB_H - 1, W, RIB_Y + RIB_H - 1, '#d6d6d6')
    for glabel, btns in RIBBONS[st['tab']]:
        gx, gy, gw, gh = T['grp:' + glabel]
        for key, label in btns:
            x, y, w, h = T['btn:' + key]
            if st.get('pressed') == key:
                g.rect(x, y, w, h, fill='#cde6d5', outline='#9fcbb0', r=4)
            draw_icon(g, key, x + w / 2, y + 18)
            g.text(x + w / 2, y + 43, label, 10.5, 'Regular', '#333', 'mm')
        g.text(gx + gw / 2, RIB_Y + RIB_H - 10, glabel, 9.5, 'Regular', '#8a8a8a', 'mm')
        g.line(gx + gw + 8, RIB_Y + 8, gx + gw + 8, RIB_Y + RIB_H - 8, '#e1e1e1')

    # barra de fórmulas
    g.rect(0, FB_Y - 6, W, FB_H + 12, fill='#f7f7f7')
    nx, ny, nw, nh = T['namebox']
    g.rect(nx, ny, nw, nh, fill='white', outline='#c8c8c8')
    active_cell = (st['sel'][0], st['sel'][1]) if st['sel'] else None
    if st['edit']:
        active_cell = st['edit'][0]
    if active_cell:
        g.text(nx + 10, ny + nh / 2, cname(*active_cell), 13, 'Medium', '#222')
    fx, fy, fw, fh = T['fbar']
    g.text(fx + 14, fy + fh / 2, 'fx', 13, 'Italic', '#666', 'mm')
    g.rect(fx + 30, fy, fw - 30, fh, fill='white', outline='#c8c8c8')
    if st['edit']:
        draw_formula_text(g, fx + 40, fy + fh / 2, st['edit'][1], 13, caret=True)
    elif active_cell and active_cell in st['cells']:
        draw_formula_text(g, fx + 40, fy + fh / 2, raw_val(st['cells'][active_cell]), 13)

    draw_grid(g, st)

    # abas das planilhas + barra de status
    g.rect(0, SHEET_Y, W, SHEET_H, fill='#f3f2f1')
    g.line(0, SHEET_Y, W, SHEET_Y, '#d6d6d6')
    g.text(16, SHEET_Y + SHEET_H / 2, '◀  ▶', 10, 'Regular', '#999')
    g.rect(58, SHEET_Y, 84, SHEET_H - 2, fill='white')
    g.rect(58, SHEET_Y + SHEET_H - 5, 84, 3, fill=GREEN)
    g.text(100, SHEET_Y + SHEET_H / 2 - 1, 'Planilha1', 12, 'SemiBold', GREEN, 'mm')
    g.ellipse(150, SHEET_Y + 4, 18, 18, outline='#888', width=1.2)
    g.text(159, SHEET_Y + 13, '+', 14, 'Medium', '#555', 'mm')
    g.rect(0, STATUS_Y, W, SUB_Y - STATUS_Y, fill='#f3f2f1')
    g.line(0, STATUS_Y, W, STATUS_Y, '#d6d6d6')
    g.text(12, STATUS_Y + 8, 'Pronto', 10, 'Regular', '#555')

    if st['chart'] > 0:
        draw_chart(g, st)
    if st['menu']:
        draw_menu(g, st)


def draw_grid(g, st):
    g.rect(0, GRID_Y, W, GRID_BOTTOM - GRID_Y, fill='white')
    sel = st['sel']
    edit = st['edit']
    # cabeçalhos
    g.rect(0, GRID_Y, W, CH_H, fill='#f3f3f3')
    g.rect(0, GRID_Y, RH_W, GRID_BOTTOM - GRID_Y, fill='#f3f3f3')
    for ci in range(len(COLS)):
        x = col_x(st, ci)
        if x > W:
            break
        w = cw(st, ci)
        insel = sel and sel[0] <= ci <= sel[2]
        if insel:
            g.rect(x, GRID_Y, w, CH_H, fill='#d3e3d9')
            g.rect(x, GRID_Y + CH_H - 2, w, 2, fill=GREEN)
        g.text(x + w / 2, GRID_Y + CH_H / 2, COLS[ci], 12, 'SemiBold' if insel else 'Regular',
               GREEN_D if insel else '#555', 'mm')
        g.line(x + w, GRID_Y, x + w, GRID_BOTTOM, '#e3e3e3')
        g.line(x + w, GRID_Y, x + w, GRID_Y + CH_H, '#c8c8c8')
    for ri in range(1, NROWS + 1):
        y = row_y(ri)
        insel = sel and sel[1] <= ri <= sel[3]
        if insel:
            g.rect(0, y, RH_W, ROW_H, fill='#d3e3d9')
            g.rect(RH_W - 2, y, 2, ROW_H, fill=GREEN)
        g.text(RH_W / 2, y + ROW_H / 2, str(ri), 12, 'SemiBold' if insel else 'Regular',
               GREEN_D if insel else '#555', 'mm')
        g.line(RH_W, y + ROW_H, W, y + ROW_H, '#e3e3e3')
        g.line(0, y + ROW_H, RH_W, y + ROW_H, '#c8c8c8')
    g.line(RH_W, GRID_Y, RH_W, GRID_BOTTOM, '#c8c8c8')
    g.line(0, GRID_Y + CH_H, W, GRID_Y + CH_H, '#c8c8c8')
    g.poly([(RH_W - 4, GRID_Y + 6), (RH_W - 4, GRID_Y + CH_H - 4), (RH_W - 14, GRID_Y + CH_H - 4)], fill='#c0c0c0')

    # preenchimentos
    for (ci, ri), c in st['cells'].items():
        if c.get('fill'):
            x, y, w, h = cell_rect(st, ci, ri)
            g.rect(x + 1, y + 1, w - 1, h - 1, fill=c['fill'])
    if st['flash']:
        cells, q = st['flash']
        a = 1 - q
        for (ci, ri) in cells:
            x, y, w, h = cell_rect(st, ci, ri)
            base = st['cells'].get((ci, ri), {}).get('fill') or '#ffffff'
            g.rect(x + 1, y + 1, w - 1, h - 1, fill=mix(base, '#ffe066', a))
    # sombreado da seleção
    if sel and (sel[0] != sel[2] or sel[1] != sel[3]):
        for ci in range(sel[0], sel[2] + 1):
            for ri in range(sel[1], sel[3] + 1):
                if (ci, ri) == (sel[0], sel[1]):
                    continue
                x, y, w, h = cell_rect(st, ci, ri)
                base = st['cells'].get((ci, ri), {}).get('fill') or '#ffffff'
                g.rect(x + 1, y + 1, w - 1, h - 1, fill=mix(base, '#9e9e9e', 0.22))

    # textos
    for (ci, ri), c in sorted(st['cells'].items()):
        if edit and edit[0] == (ci, ri):
            continue
        txt = fmt_val(c)
        if not txt:
            continue
        x, y, w, h = cell_rect(st, ci, ri)
        wt = 'Bold' if c.get('b') else 'Regular'
        if is_num(c.get('v')):
            g.text(x + w - 6, y + h / 2, txt, 13, wt, '#222', 'rm')
        else:
            avail = w - 8
            cj = ci + 1
            while cj < len(COLS) and not fmt_val(st['cells'].get((cj, ri), {})):
                avail += cw(st, cj)
                cj += 1
                if avail > 600:
                    break
            t = txt
            while tw(t, 13, wt) > avail and len(t) > 1:
                t = t[:-1]
            g.text(x + 5, y + h / 2, t, 13, wt, '#222')
    if st['filter']:
        for ci in range(4):
            ax, ay, aw, ah = target_rect(st, 'farrow:' + COLS[ci])
            g.rect(ax, ay, aw, ah, fill='#f6f6f6', outline='#9a9a9a', r=2)
            g.poly([(ax + 4.5, ay + 7), (ax + aw - 4.5, ay + 7), (ax + aw / 2, ay + 12)], fill='#444')

    # célula em edição
    if edit:
        (ci, ri), text = edit
        x, y, w, h = cell_rect(st, ci, ri)
        ew = max(w, tw(text, 13) + 16)
        g.rect(x + 1, y + 1, ew - 1, h - 1, fill='white')
        colors = draw_formula_text(g, x + 5, y + h / 2, text, 13, caret=True)
        for ref, col in colors.items():
            rx, ry, rw, rh = range_rect(st, pr(ref))
            g.rect(rx, ry, rw + 1, rh + 1, outline=col, width=2)
            for (hx, hy) in [(rx, ry), (rx + rw, ry), (rx, ry + rh), (rx + rw, ry + rh)]:
                g.rect(hx - 2, hy - 2, 5, 5, fill=col)

    # borda da seleção
    if sel:
        x, y, w, h = range_rect(st, sel)
        g.rect(x - 1, y - 1, w + 3, h + 3, outline=GREEN, width=2.2)
        if not edit:
            g.rect(x + w - 3, y + h - 3, 7, 7, fill=GREEN, outline='white', width=1)
    if st['drag']:
        x, y, w, h = range_rect(st, st['drag'])
        g.dashed_rect(x, y, w, h, '#444', 1.6)


def draw_menu(g, st):
    x, y, mw = menu_box(st)
    items = menu_items(st)
    mh = sum(r[3] for r in items.values()) + 12
    g.rect(x + 3, y + 3, mw, mh, fill='#cfcfcf', r=4)
    g.rect(x, y, mw, mh, fill='white', outline='#b8b8b8', r=4)
    cx, cy = st['cur']
    for key, label in MENU_ITEMS:
        ix, iy, iw, ih = items[key]
        if key == 'sep':
            g.line(ix + 6, iy + ih / 2, ix + iw - 6, iy + ih / 2, '#ddd')
            continue
        if key in ('asc', 'desc') and ix <= cx <= ix + iw and iy <= cy <= iy + ih:
            g.rect(ix, iy, iw, ih, fill='#dcebe1', r=3)
        if key in ('asc', 'desc'):
            draw_icon_small_sort(g, ix + 16, iy + ih / 2, key)
            g.text(ix + 34, iy + ih / 2, label, 12, 'Regular', '#222')
        elif key == 'lbl':
            g.text(ix + 10, iy + ih / 2, label, 11.5, 'SemiBold', '#555')
        else:
            g.rect(ix + 12, iy + 7, 12, 12, fill=GREEN, r=2)
            g.lines([(ix + 15, iy + 13), (ix + 17.5, iy + 16), (ix + 22, iy + 10)], 'white', 1.6)
            g.text(ix + 32, iy + ih / 2, label, 12, 'Regular', '#222')


def draw_icon_small_sort(g, cx, cy, key):
    a, b = ('A', 'Z') if key == 'asc' else ('Z', 'A')
    g.text(cx - 3, cy - 5, a, 8.5, 'Bold', '#1f5fbf', 'mm')
    g.text(cx - 3, cy + 5, b, 8.5, 'Bold', '#c0392b', 'mm')
    g.line(cx + 5, cy - 7, cx + 5, cy + 7, '#333', 1.2)
    g.poly([(cx + 2, cy + 4), (cx + 8, cy + 4), (cx + 5, cy + 8)], fill='#333')


def draw_chart(g, st):
    q = ease(st['chart'])
    x, y, w, h = 690, row_y(1) + 4, 545, 316
    g.rect(x + 4, y + 4, w, h, fill='#d9d9d9', r=6)
    g.rect(x, y, w, h, fill='white', outline='#bdbdbd', r=6)
    g.text(x + w / 2, y + 24, 'Total por produto', 16, 'SemiBold', '#333', 'mm')
    rows = []
    for ri in range(2, 6):
        name = fmt_val(st['cells'].get((0, ri), {}))
        val = st['cells'].get((3, ri), {}).get('v') or 0
        rows.append((name.split(' ')[0], val))
    px, py, pw, ph = x + 70, y + 50, w - 100, h - 100
    vmax = 200
    for i in range(5):
        v = vmax * i / 4
        yy = py + ph - ph * i / 4
        g.line(px, yy, px + pw, yy, '#e6e6e6')
        g.text(px - 8, yy, 'R$ ' + num_pt(v), 10.5, 'Regular', '#777', 'rm')
    bw = pw / len(rows)
    for i, (name, val) in enumerate(rows):
        bh = ph * (val / vmax) * q
        bx = px + i * bw + bw * 0.22
        g.rect(bx, py + ph - bh, bw * 0.56, bh, fill='#4472c4')
        if q > 0.95:
            g.text(bx + bw * 0.28, py + ph - bh - 10, 'R$ ' + num_pt(val, 2), 10.5, 'SemiBold', '#333', 'mm')
        g.text(bx + bw * 0.28, py + ph + 16, name, 11.5, 'Regular', '#444', 'mm')
    g.line(px, py + ph, px + pw, py + ph, '#999')


# ---------------------------------------------------------------- overlays
def spotlight(img, st, T, tloc):
    layer = Image.new('RGBA', img.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)
    d.rectangle([0, 0, W * S, SUB_Y * S], fill=(10, 20, 30, 120))
    rects = [target_rect(st, t) for t in st['highlight']]
    pad = 4
    for (x, y, w, h) in rects:
        d.rounded_rectangle([(x - pad) * S, (y - pad) * S, (x + w + pad) * S, (y + h + pad) * S], 6 * S,
                            fill=(0, 0, 0, 0))
    img = Image.alpha_composite(img, layer)
    g = G(img)
    pulse = 0.5 + 0.5 * math.sin(tloc * 5)
    for (x, y, w, h) in rects:
        g.rect(x - pad, y - pad, w + 2 * pad, h + 2 * pad, outline=mix('#ff8a00', '#ffc04d', pulse),
               width=3, r=6)
    return img


def draw_callout(g, st):
    target, text, side = st['callout']
    tx, ty, tw_, th = target_rect(st, target)
    lines = wrap(text, 15, 320, 'SemiBold')
    bw = max(tw(l, 15, 'SemiBold') for l in lines) + 28
    bh = len(lines) * 21 + 18
    cx = tx + tw_ / 2
    if side == 'below':
        by = ty + th + 16
        bx = min(max(cx - bw / 2, 10), W - bw - 10)
        tri = [(cx - 9, by + 1), (cx + 9, by + 1), (cx, by - 10)]
    elif side == 'above':
        by = ty - 16 - bh
        bx = min(max(cx - bw / 2, 10), W - bw - 10)
        tri = [(cx - 9, by + bh - 1), (cx + 9, by + bh - 1), (cx, by + bh + 10)]
    elif side == 'right':
        bx = tx + tw_ + 18
        by = ty + th / 2 - bh / 2
        tri = [(bx + 1, ty + th / 2 - 9), (bx + 1, ty + th / 2 + 9), (bx - 11, ty + th / 2)]
    else:  # left
        bx = tx - 18 - bw
        by = ty + th / 2 - bh / 2
        tri = [(bx + bw - 1, ty + th / 2 - 9), (bx + bw - 1, ty + th / 2 + 9), (bx + bw + 11, ty + th / 2)]
    g.rect(bx + 3, by + 4, bw, bh, fill='#00000055' if False else '#9aa5a0', r=10)
    g.rect(bx, by, bw, bh, fill=ORANGE, r=10)
    g.poly(tri, fill=ORANGE)
    for i, l in enumerate(lines):
        g.text(bx + bw / 2, by + 9 + 10.5 + i * 21, l, 15, 'SemiBold', 'white', 'mm')


def draw_panel(img, st):
    panel, q = st['panel']
    e = ease(q)
    layer = Image.new('RGBA', img.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)
    d.rectangle([0, 0, W * S, SUB_Y * S], fill=(10, 20, 30, int(150 * e)))
    img = Image.alpha_composite(img, layer)
    g = G(img)
    rows = panel['rows']
    rh = panel.get('rh', 44)
    pw = panel.get('w', 700)
    note_lines = wrap(panel['note'], 15, pw - 60) if panel.get('note') else []
    ph = 78 + len(rows) * rh + (len(note_lines) * 20 + 14 if note_lines else 0) + 14
    px = W / 2 - pw / 2
    py = SUB_Y / 2 - ph / 2 + (1 - e) * 24
    g.rect(px + 4, py + 6, pw, ph, fill='#0b1a12', r=18)
    g.rect(px, py, pw, ph, fill='white', r=18)
    g.rect(px, py, pw, 8, fill=GREEN, r=4)
    g.text(W / 2, py + 44, panel['title'], 24, 'Bold', GREEN_D, 'mm')
    lw = max(tw(r[0], 16, 'Bold') for r in rows) + 28
    for i, row in enumerate(rows):
        yy = py + 78 + i * rh
        if panel.get('kind') == 'check':
            g.ellipse(px + 34, yy + rh / 2 - 11, 22, 22, fill=GREEN)
            g.lines([(px + 40, yy + rh / 2), (px + 44, yy + rh / 2 + 5), (px + 51, yy + rh / 2 - 5)], 'white', 2.2)
            g.text(px + 68, yy + rh / 2, row[0], 16, 'Bold', '#1f2937')
            g.text(px + 68 + tw(row[0], 16, 'Bold') + 12, yy + rh / 2, row[1], 16, 'Regular', '#444')
        else:
            g.rect(px + 30, yy + 6, lw, rh - 12, fill='#e8f3ec', outline='#b9dcc6', r=8)
            g.text(px + 30 + lw / 2, yy + rh / 2, row[0], 16, 'Bold', GREEN_D, 'mm')
            g.text(px + 30 + lw + 20, yy + rh / 2, row[1], 16, 'Regular', '#333')
            if len(row) > 2:
                g.text(px + 30 + lw + 170, yy + rh / 2, row[2], 16, 'Medium', '#1f5fbf')
    for i, l in enumerate(note_lines):
        g.text(W / 2, py + 78 + len(rows) * rh + 16 + i * 20, l, 15, 'Italic', '#555', 'mm')
    return img


def draw_keys(g, label):
    toks = label.split(' + ')
    widths = [max(46, tw(t, 18, 'Bold') + 26) for t in toks]
    total = sum(widths) + 30 * (len(toks) - 1) + 40
    x0 = W - 24 - total
    y0 = SHEET_Y - 70
    g.rect(x0, y0, total, 58, fill='#111827', r=14)
    x = x0 + 20
    for i, (t, w) in enumerate(zip(toks, widths)):
        g.rect(x, y0 + 12, w, 36, fill='#6b7280', r=7)
        g.rect(x, y0 + 10, w, 34, fill='white', r=7)
        g.text(x + w / 2, y0 + 27, t, 18, 'Bold', '#111', 'mm')
        x += w
        if i < len(toks) - 1:
            g.text(x + 15, y0 + 28, '+', 20, 'Bold', 'white', 'mm')
            x += 30


def draw_cursor(g, st):
    x, y = st['cur']
    if st.get('click') is not None:
        q = st['click']
        r = 6 + 16 * q
        col = mix('#ff8a00', '#ffffff', q)
        g.ellipse(x - r, y - r, 2 * r, 2 * r, outline=col, width=3 * (1 - q) + 0.5)
    k = 1.25
    pts = [(0, 0), (0, 17), (4.2, 13), (7, 19.5), (9.8, 18.3), (7.1, 12), (12.5, 12)]
    g.poly([(x + px * k + 1, y + py * k + 1.5) for px, py in pts], fill='#00000066' if False else '#777')
    g.poly([(x + px * k, y + py * k) for px, py in pts], fill='white')
    g.lines([(x + px * k, y + py * k) for px, py in pts + [pts[0]]], '#111', 1.3)


_title_bg = None


def title_bg():
    global _title_bg
    if _title_bg is None:
        im = Image.new('RGBA', (int(W * S), int(SUB_Y * S)))
        d = ImageDraw.Draw(im)
        h = int(SUB_Y * S)
        for yy in range(h):
            d.line([0, yy, W * S, yy], fill=mix('#1e7b4b', '#0f4a2c', yy / h))
        # grade decorativa
        for xx in range(0, int(W * S), int(60 * S)):
            d.line([xx, 0, xx, h], fill=(255, 255, 255, 7))
        for yy in range(0, h, int(30 * S)):
            d.line([0, yy, W * S, yy], fill=(255, 255, 255, 7))
        _title_bg = im
    return _title_bg


def draw_title(img, st):
    big, small = st['title']
    bg = title_bg()
    img.paste(bg, (0, 0))
    g = G(img)
    cy = SUB_Y / 2 - (20 if small else 0)
    # ícone de planilha
    ix, iy = W / 2 - 34, cy - 130
    g.rect(ix, iy, 68, 68, fill='white', r=14)
    g.rect(ix + 10, iy + 12, 48, 44, fill='#e8f3ec', outline=GREEN, width=2, r=3)
    for i in (1, 2):
        g.line(ix + 10 + i * 16, iy + 12, ix + 10 + i * 16, iy + 56, GREEN, 1.6)
    for i in (1, 2, 3):
        g.line(ix + 10, iy + 12 + i * 11, ix + 58, iy + 12 + i * 11, GREEN, 1.6)
    g.rect(ix + 10, iy + 12, 48, 11, fill=GREEN, r=2)
    for i, l in enumerate(wrap(big, 46, 1100, 'Bold')):
        g.text(W / 2, cy - 10 + i * 56, l, 46, 'Bold', 'white', 'mm')
    if small:
        g.text(W / 2, cy + 50, small, 21, 'Medium', '#cdeedb', 'mm')


def draw_sub(g, sub, sec, tloc):
    g.rect(0, SUB_Y, W, H - SUB_Y, fill='#0f172a')
    g.rect(0, SUB_Y, W, 3, fill=GREEN)
    if sec:
        g.text(24, SUB_Y + 20, sec.upper(), 11.5, 'Bold', '#5fd394')
    a = min(1, tloc / 0.25)
    col = mix('#0f172a', '#ffffff', a)
    lines = wrap(sub, 25, 1160, 'SemiBold')
    total = len(lines) * 34
    y0 = SUB_Y + 4 + (H - SUB_Y - 4) / 2 - total / 2 + 17 + 6
    for i, l in enumerate(lines):
        g.text(W / 2, y0 + i * 34, l, 25, 'SemiBold', col, 'mm')


def render(st, sub, sec, tloc):
    img = Image.new('RGBA', (int(W * S), int(H * S)), 'white')
    if st['title']:
        draw_title(img, st)
    else:
        T = layout(st)
        g = G(img)
        draw_app(g, st, T)
        if st['highlight']:
            img = spotlight(img, st, T, tloc)
            g = G(img)
        if st['callout']:
            draw_callout(g, st)
        if st['panel']:
            img = draw_panel(img, st)
            g = G(img)
        if st['keys']:
            draw_keys(g, st['keys'])
        if not st['panel']:
            draw_cursor(g, st)
    draw_sub(G(img), sub, sec, tloc)
    return img.convert('RGB')


# ---------------------------------------------------------------- actions
def SET(t, **kw):
    def fn(st, q):
        for k, v in kw.items():
            st[k] = copy.deepcopy(v)
    return (t, t, fn)


def M(t0, t1, target, dx=0, dy=0):
    def fn(st, q):
        sx, sy = st['cur']
        ex, ey = center(target_rect(st, target))
        ex += dx
        ey += dy
        e = ease(q)
        st['cur'] = (sx + (ex - sx) * e, sy + (ey - sy) * e)
    return (t0, t1, fn)


def C(t):
    def fn(st, q):
        st['click'] = q if q < 1 else None
    return (t, t + 0.4, fn)


def P(t, key):
    def fn(st, q):
        st['pressed'] = key if q < 1 else None
    return (t, t + 0.45, fn)


def Sel(t, rng):
    return SET(t, sel=pr(rng))


def T(t0, t1, cell, text, prefix=''):
    def fn(st, q):
        n = int(round(q * len(text)))
        st['edit'] = (pc(cell), prefix + text[:n])
    return (t0, t1, fn)


def E(t, cell, text):
    return SET(t, edit=(pc(cell), text))


def COMMIT(t, cell, v, **props):
    def fn(st, q):
        c = st['cells'].setdefault(pc(cell), {})
        c['v'] = v
        c.update(props)
        st['edit'] = None
    return (t, t, fn)


def PROPS(t, rng, **props):
    def fn(st, q):
        c1, r1, c2, r2 = pr(rng)
        for ci in range(c1, c2 + 1):
            for ri in range(r1, r2 + 1):
                st['cells'].setdefault((ci, ri), {}).update(props)
    return (t, t, fn)


def KEYS(t0, t1, label):
    def fn(st, q):
        st['keys'] = label if q < 1 else None
    return (t0, t1, fn)


def HL(t, *targets):
    return SET(t, highlight=list(targets))


def CO(t, target, text, side='below'):
    return SET(t, callout=(target, text, side))


def PANEL(t, panel):
    def fn(st, q):
        st['panel'] = (panel, q)
    return (t, t + 0.4, fn)


def FL(t0, t1, rng):
    c1, r1, c2, r2 = pr(rng)
    cells = [(ci, ri) for ci in range(c1, c2 + 1) for ri in range(r1, r2 + 1)]

    def fn(st, q):
        st['flash'] = (cells, q) if q < 1 else None
    return (t0, t1, fn)


def DRAGSEL(t0, t1, a, b, edit_cell=None, prefix=''):
    def fn(st, q):
        pa = center(target_rect(st, a))
        pb = center(target_rect(st, b))
        e = ease(q)
        st['cur'] = (pa[0] + (pb[0] - pa[0]) * e, pa[1] + (pb[1] - pa[1]) * e)
        ca, cb = pc(a), pc(b)
        cur = (round(ca[0] + (cb[0] - ca[0]) * e), round(ca[1] + (cb[1] - ca[1]) * e))
        rng = f'{a}:{cname(*cur)}'
        if edit_cell:
            st['edit'] = (pc(edit_cell), prefix + (a if cur == ca else rng))
        else:
            st['sel'] = pr(rng)
    return (t0, t1, fn)


def DRAGFILL(t0, t1, src, dst):
    def fn(st, q):
        sx, sy = center(target_rect(st, 'handle'))
        dx_, dy_, dw, dh = target_rect(st, dst)
        ex, ey = dx_ + dw - 1, dy_ + dh - 2
        e = ease(q)
        st['cur'] = (sx + (ex - sx) * e, sy + (ey - sy) * e)
        a, b = pc(src), pc(dst)
        r = round(a[1] + (b[1] - a[1]) * e)
        st['drag'] = (a[0], a[1], a[0], r) if q < 1 else None
    return (t0, t1, fn)


def SETW(t0, t1, col, w0, w1):
    ci = COLS.index(col)

    def fn(st, q):
        st['colw'][ci] = w0 + (w1 - w0) * ease(q)
    return (t0, t1, fn)


def REORDER(t, order):
    def fn(st, q):
        old = {ri: {ci: copy.deepcopy(st['cells'].get((ci, ri))) for ci in range(4)} for ri in order}
        for new_ri, old_ri in zip(range(2, 2 + len(order)), order):
            for ci in range(4):
                c = old[old_ri][ci]
                if c is None:
                    st['cells'].pop((ci, new_ri), None)
                else:
                    if c.get('f'):
                        c['f'] = f'=B{new_ri}*C{new_ri}'
                    st['cells'][(ci, new_ri)] = c
    return (t, t, fn)


def TITLE(big, small=''):
    return SET(0, title=(big, small))


def txt_of(v):
    return num_pt(v) if is_num(v) else str(v)


def type_cell(t, cell, value, key, nxt, speed=0.09, keyhold=0.55, **props):
    """Digita o valor numa célula, mostra a tecla e confirma. Retorna (ações, tempo final)."""
    text = txt_of(value)
    dur = max(0.3, len(text) * speed)
    acts = [Sel(t, cell), T(t, t + dur, cell, text)]
    t += dur + 0.15
    acts += [KEYS(t, t + keyhold, key), COMMIT(t, cell, value, **props), Sel(t, nxt)]
    return acts, t + 0.1


# ---------------------------------------------------------------- roteiro
DATA = [('Caneta', 10, 2.5), ('Caderno', 5, 15), ('Mochila', 2, 89.9), ('Calculadora científica', 3, 45)]

PANEL_OPS = {'title': 'Os sinais das contas', 'rows': [
    ('+', 'Somar', 'exemplo:  =A1+B1'),
    ('-', 'Subtrair', 'exemplo:  =A1-B1'),
    ('*', 'Multiplicar', 'exemplo:  =A1*B1'),
    ('/', 'Dividir', 'exemplo:  =A1/B1'),
], 'w': 600, 'note': 'Toda fórmula começa com o sinal de igual ( = ).'}

PANEL_FUNCS = {'title': 'Funções mais usadas', 'rows': [
    ('=SOMA(D2:D5)', 'Soma todos os valores'),
    ('=MÉDIA(D2:D5)', 'Calcula a média'),
    ('=MÁXIMO(D2:D5)', 'Mostra o maior valor'),
    ('=MÍNIMO(D2:D5)', 'Mostra o menor valor'),
], 'w': 640, 'note': 'D2:D5 quer dizer "de D2 até D5". No Google Planilhas os nomes são os mesmos.'}

PANEL_KEYS = {'title': 'Atalhos que salvam tempo', 'rows': [
    ('Ctrl + C', 'Copiar'),
    ('Ctrl + V', 'Colar'),
    ('Ctrl + X', 'Recortar'),
    ('Ctrl + Z', 'Desfazer o último passo'),
    ('Ctrl + B', 'Salvar (Excel em português)'),
    ('Ctrl + N', 'Negrito (Excel em português)'),
], 'w': 640, 'rh': 40,
    'note': 'No Google Planilhas, negrito é Ctrl + B e o arquivo é salvo sozinho.'}

PANEL_RECAP = {'title': 'Resumo do que você aprendeu', 'kind': 'check', 'rh': 38, 'w': 720, 'rows': [
    ('Célula:', 'letra da coluna + número da linha (B3)'),
    ('Digitar:', 'Enter desce, Tab vai para a direita'),
    ('Formatar:', 'Negrito, cor de fundo e Moeda (R$)'),
    ('Fórmulas:', 'sempre começam com =  (ex.: =B2*C2)'),
    ('Copiar fórmula:', 'arraste o quadradinho do canto'),
    ('Funções:', '=SOMA(D2:D5), MÉDIA, MÁXIMO, MÍNIMO'),
    ('Organizar:', 'guia Dados > Filtro'),
    ('Gráfico:', 'guia Inserir > Colunas'),
]}


def build_steps():
    steps = []

    def add(sec, sub, acts=(), dur=None):
        steps.append({'sec': sec, 'sub': sub, 'acts': list(acts), 'dur': dur})

    # Introdução
    sec = 'Introdução'
    add(sec, 'Olá! Vamos aprender o básico para usar planilhas no trabalho.',
        [TITLE('Planilhas para iniciantes', 'O básico do Excel (e vale também para o Google Planilhas)')])
    add(sec, 'Vamos usar o Excel como exemplo, mas quase tudo funciona igual no Google Planilhas.',
        [TITLE('Planilhas para iniciantes', 'O básico do Excel (e vale também para o Google Planilhas)')])

    # 1. Tela
    sec = '1 · Conhecendo a tela'
    add(sec, 'Primeiro, vamos conhecer as partes da tela.', [TITLE('1. Conhecendo a tela')], dur=3)
    add(sec, 'Esta é a tela do Excel. Cada arquivo do Excel é chamado de "pasta de trabalho".',
        [M(0.3, 1.5, (700, 420))])
    add(sec, 'No topo fica a Faixa de Opções: são os botões para formatar, inserir e calcular.',
        [HL(0, 'ribbon'), CO(0, 'ribbon', 'Faixa de Opções')])
    add(sec, 'Cada guia (Página Inicial, Inserir, Dados...) mostra um conjunto diferente de botões.',
        [HL(0, 'tabsrow'), CO(0, 'tabsrow', 'Guias', 'right')])
    add(sec, 'As colunas são identificadas por letras: A, B, C, D...',
        [HL(0, 'colhdr'), CO(0, 'colhdr', 'Colunas = letras')])
    add(sec, 'E as linhas são identificadas por números: 1, 2, 3...',
        [HL(0, 'rowhdr'), CO(0, 'rowhdr', 'Linhas = números', 'right')])
    add(sec, 'Cada quadradinho é uma célula. O nome dela junta a letra da coluna e o número da linha.',
        [M(0.2, 1.1, 'B3'), C(1.1), Sel(1.1, 'B3'), HL(1.4, 'B3'), CO(1.4, 'B3', 'Coluna B + linha 3 = célula B3')])
    add(sec, 'O nome da célula selecionada aparece aqui, na Caixa de Nome.',
        [HL(0, 'namebox', 'B3'), CO(0, 'namebox', 'Caixa de Nome: B3')])
    add(sec, 'Na Barra de Fórmulas você vê e edita o que está dentro da célula selecionada.',
        [HL(0, 'fbar'), CO(0, 'fbar', 'Barra de Fórmulas')])
    add(sec, 'Lá embaixo ficam as abas. Clique no + para criar outra planilha dentro do mesmo arquivo.',
        [HL(0, 'sheettabs'), CO(0, 'sheettabs', 'Abas das planilhas', 'above')])

    # 2. Digitando
    sec = '2 · Digitando dados'
    add(sec, 'Agora vamos montar uma tabela simples.', [TITLE('2. Digitando dados')], dur=3)
    add(sec, 'Para digitar, é só clicar em uma célula e escrever.',
        [M(0.2, 1.0, 'A1'), C(1.0), Sel(1.0, 'A1'), T(1.4, 2.4, 'A1', 'Produto')])
    a1, t = type_cell(0.4, 'A1', 'Produto', 'Tab', 'B1')
    a1 = a1[2:]  # o texto já foi digitado no passo anterior
    acts = [Sel(0, 'A1'), E(0, 'A1', 'Produto')] + a1
    a2, t = type_cell(t + 0.3, 'B1', 'Quantidade', 'Tab', 'C1')
    acts += a2 + [CO(0.4, 'A1', 'Tab = confirma e vai para a direita')]
    add(sec, 'Aperte Tab para confirmar e ir para a célula da direita.', acts)
    acts = []
    a, t = type_cell(0.3, 'C1', 'Preço', 'Tab', 'D1')
    acts += a
    a, t = type_cell(t + 0.3, 'D1', 'Total', 'Enter', 'A2')
    acts += a + [CO(t, 'A2', 'Enter = confirma e desce')]
    add(sec, 'Ou aperte Enter para confirmar e descer para a próxima linha.', acts)
    acts, t = [], 0.3
    for i, row in enumerate(DATA):
        ri = i + 2
        for ci, val in enumerate(row):
            last = ci == len(row) - 1
            nxt = cname(0, ri + 1) if last else cname(ci + 1, ri)
            a, t = type_cell(t, cname(ci, ri), val, 'Enter' if last else 'Tab', nxt, speed=0.045, keyhold=0.3)
            acts += a
    add(sec, 'Agora é só preencher os dados de cada produto, linha por linha.', acts)
    add(sec, 'Repare: textos ficam alinhados à esquerda e números à direita. Assim você sabe que o Excel entendeu o número.',
        [HL(0, 'A2:A5', 'B2:C5'), CO(0, 'B2:C5', 'Números ficam à direita')])
    add(sec, 'O texto "Calculadora científica" ficou cortado, porque a coluna A é estreita demais.',
        [HL(0, 'A5'), CO(0, 'A5', 'Texto cortado')])
    fitw = tw('Calculadora científica', 13) + 20
    add(sec, 'Para ajustar, dê dois cliques na divisa entre as letras A e B, lá no cabeçalho.',
        [M(0.2, 1.3, 'colborder:A'), C(1.5), C(1.75), SETW(1.9, 2.4, 'A', DEFW, fitw)])
    add(sec, 'Errou alguma coisa? Aperte Ctrl + Z para desfazer. Para corrigir, clique na célula e digite de novo.',
        [KEYS(0.4, 3.6, 'Ctrl + Z')])

    # 3. Formatação
    sec = '3 · Formatando'
    add(sec, 'Agora vamos deixar a tabela mais bonita e fácil de ler.', [TITLE('3. Deixando a tabela bonita')], dur=3)
    add(sec, 'Para selecionar várias células, clique e arraste o mouse por cima delas.',
        [M(0.2, 1.0, 'A1'), C(1.0), Sel(1.0, 'A1'), DRAGSEL(1.2, 2.4, 'A1', 'D1')])
    add(sec, 'Com os títulos selecionados, clique em N (Negrito) para destacar o texto.',
        [M(0.2, 1.2, 'btn:bold'), C(1.3), P(1.3, 'bold'), PROPS(1.4, 'A1:D1', b=True)])
    add(sec, 'Use o balde de tinta (Cor de Preenchimento) para colorir o fundo das células.',
        [M(0.2, 1.2, 'btn:fill'), C(1.3), P(1.3, 'fill'), PROPS(1.4, 'A1:D1', fill='#c6efce')])
    add(sec, 'Agora selecione os preços e clique em Moeda para mostrar os valores com R$.',
        [M(0.2, 1.0, 'C2'), C(1.0), Sel(1.0, 'C2'), DRAGSEL(1.2, 2.0, 'C2', 'C5'),
         M(2.3, 3.2, 'btn:currency'), C(3.3), P(3.3, 'currency'), PROPS(3.4, 'C2:C5', fmt='moeda'),
         FL(3.4, 4.2, 'C2:C5')])

    # 4. Fórmulas
    sec = '4 · Fórmulas'
    add(sec, 'Agora a parte mais importante: as fórmulas. É aqui que o Excel faz as contas por você.',
        [TITLE('4. Fórmulas: o Excel faz as contas')])
    add(sec, 'Vamos calcular o Total de cada produto, que é a Quantidade vezes o Preço. Clique na célula D2.',
        [M(0.2, 1.2, 'D2'), C(1.2), Sel(1.2, 'D2')])
    add(sec, 'Toda fórmula começa com o sinal de igual (=). Digite o = primeiro.',
        [Sel(0, 'D2'), T(0.6, 0.9, 'D2', '='), KEYS(0.6, 2.0, '='), CO(1.0, 'D2', 'Sempre comece com =', 'right')])
    add(sec, 'Clique na quantidade (B2), digite * (que é o sinal de vezes) e clique no preço (C2).',
        [E(0, 'D2', '='), M(0.3, 1.1, 'B2'), C(1.1), E(1.1, 'D2', '=B2'),
         KEYS(1.8, 2.8, '*'), E(2.0, 'D2', '=B2*'), M(2.8, 3.5, 'C2'), C(3.5), E(3.5, 'D2', '=B2*C2')])
    add(sec, 'Aperte Enter e pronto: o Excel calcula sozinho! 10 vezes R$ 2,50 dá R$ 25,00.',
        [E(0, 'D2', '=B2*C2'), KEYS(0.4, 1.4, 'Enter'),
         COMMIT(0.6, 'D2', 25, f='=B2*C2', fmt='moeda'), Sel(0.6, 'D3'), FL(0.6, 1.8, 'D2')])
    add(sec, 'Estes são os sinais usados nas contas: + soma, - subtrai, * multiplica e / divide.',
        [PANEL(0.1, PANEL_OPS)])
    add(sec, 'Para repetir a fórmula nas outras linhas, use o quadradinho verde no canto da célula.',
        [M(0.2, 1.0, 'D2'), C(1.0), Sel(1.0, 'D2'), M(1.4, 2.2, 'handle'),
         HL(2.2, 'handle'), CO(2.2, 'handle', 'Alça de preenchimento', 'right')])
    add(sec, 'Clique nele e arraste para baixo. A fórmula é copiada para as outras linhas.',
        [DRAGFILL(0.4, 2.0, 'D2', 'D5'),
         COMMIT(2.0, 'D3', 75, f='=B3*C3', fmt='moeda'), COMMIT(2.0, 'D4', 179.8, f='=B4*C4', fmt='moeda'),
         COMMIT(2.0, 'D5', 135, f='=B5*C5', fmt='moeda'), Sel(2.0, 'D2:D5'), FL(2.0, 3.0, 'D3:D5')])
    add(sec, 'Repare que o Excel ajusta a fórmula sozinho para cada linha: na linha 3 ela virou =B3*C3.',
        [M(0.2, 1.0, 'D3'), C(1.0), Sel(1.0, 'D3'), HL(1.3, 'fbar', 'D3'), CO(1.3, 'fbar', '=B3*C3')])
    acts = [M(0.2, 1.0, 'B2'), C(1.0), Sel(1.0, 'B2'), T(1.3, 1.6, 'B2', '12'), KEYS(1.8, 2.6, 'Enter'),
            COMMIT(1.9, 'B2', 12), Sel(1.9, 'B3'), PROPS(2.3, 'D2', v=30), FL(2.3, 3.6, 'D2'),
            CO(2.3, 'D2', 'Atualizou sozinho!', 'right')]
    add(sec, 'E se você mudar um número, o total se atualiza na hora. Veja: trocando 10 por 12...', acts)

    # 5. Funções
    sec = '5 · Funções'
    add(sec, 'O Excel também tem funções prontas. A mais usada é a SOMA.', [TITLE('5. Funções prontas: SOMA')], dur=3.2)
    a, t = type_cell(1.4, 'A6', 'Total geral', 'Enter', 'A7', b=True)
    add(sec, 'Vamos somar todos os totais. Primeiro, escreva "Total geral" na célula A6.',
        [M(0.2, 1.0, 'A6'), C(1.0), Sel(1.0, 'A6')] + a)
    add(sec, 'Na célula D6, digite =SOMA( e selecione de D2 até D5 com o mouse. Depois feche com ).',
        [M(0.2, 1.0, 'D6'), C(1.0), Sel(1.0, 'D6'), T(1.3, 2.1, 'D6', '=SOMA('),
         M(2.3, 3.0, 'D2'), C(3.0), DRAGSEL(3.1, 4.1, 'D2', 'D5', edit_cell='D6', prefix='=SOMA('),
         T(4.4, 4.6, 'D6', ')', prefix='=SOMA(D2:D5')])
    add(sec, 'Aperte Enter: aparece a soma de todos os produtos. D2:D5 quer dizer "de D2 até D5".',
        [E(0, 'D6', '=SOMA(D2:D5)'), Sel(0, 'D6'), KEYS(0.4, 1.4, 'Enter'),
         COMMIT(0.6, 'D6', 419.8, f='=SOMA(D2:D5)', fmt='moeda', b=True), Sel(0.6, 'D7'), FL(0.6, 1.8, 'D6')])
    add(sec, 'Dica: o botão AutoSoma (Σ) faz essa mesma soma automaticamente, com um clique só.',
        [HL(0, 'btn:sum'), CO(0, 'btn:sum', 'AutoSoma')])
    add(sec, 'Outras funções muito usadas são MÉDIA, MÁXIMO e MÍNIMO. Elas funcionam do mesmo jeito que a SOMA.',
        [PANEL(0.1, PANEL_FUNCS)])

    # 6. Ordenar e filtrar
    sec = '6 · Ordenar e filtrar'
    add(sec, 'Com muitos dados, é útil ordenar e filtrar a tabela.', [TITLE('6. Ordenar e filtrar')], dur=3)
    add(sec, 'Selecione a tabela e clique na guia Dados.',
        [M(0.2, 1.0, 'A1'), C(1.0), Sel(1.0, 'A1'), DRAGSEL(1.2, 2.2, 'A1', 'D5'),
         M(2.5, 3.3, 'tab:Dados'), C(3.4), SET(3.5, tab='data')])
    add(sec, 'Clique em Filtro. Aparecem setinhas nos títulos das colunas.',
        [M(0.2, 1.1, 'btn:filter'), C(1.2), P(1.2, 'filter'), SET(1.3, filter=True),
         HL(1.6, 'A1:D1'), CO(1.6, 'D1', 'Setinhas do filtro', 'right')])
    add(sec, 'Clique na setinha de Total e escolha "Classificar do Maior para o Menor".',
        [M(0.2, 1.1, 'farrow:D'), C(1.2), SET(1.3, menu=True), M(1.8, 2.8, 'menu:desc', dx=-40)])
    add(sec, 'Pronto! Agora os produtos estão em ordem, do maior total para o menor.',
        [SET(0, menu=True), C(0.2), SET(0.4, menu=False), REORDER(0.4, [4, 5, 3, 2]), FL(0.4, 1.8, 'A2:D5'),
         M(0.8, 1.6, (640, 470))])
    add(sec, 'A setinha também deixa você escolher só os itens que quer ver. Para tirar, clique em Filtro de novo.',
        [HL(0, 'btn:filter'), CO(0, 'btn:filter', 'Liga e desliga o filtro')])

    # 7. Gráfico
    sec = '7 · Gráficos'
    add(sec, 'Um gráfico ajuda a enxergar os números de um jeito visual.', [TITLE('7. Criando um gráfico')], dur=3)
    add(sec, 'Com a tabela selecionada, vá na guia Inserir e escolha um gráfico, como o de Colunas.',
        [Sel(0, 'A1:D5'), M(0.2, 1.1, 'tab:Inserir'), C(1.2), SET(1.3, tab='insert'),
         M(1.7, 2.6, 'btn:chartcol'), C(2.7), P(2.7, 'chartcol'),
         (2.9, 4.0, lambda st, q: st.__setitem__('chart', max(q, 0.001)))])
    add(sec, 'O gráfico aparece na hora. E se os números mudarem, ele se atualiza sozinho.',
        [M(0.3, 1.4, (960, 420))])

    # 8. Salvar e atalhos
    sec = '8 · Salvando e atalhos'
    add(sec, 'Para terminar: como salvar e alguns atalhos úteis.', [TITLE('8. Salvando e atalhos')], dur=3)
    add(sec, 'Salve sempre! No Excel, clique em Arquivo e depois em Salvar. No Google Planilhas, tudo é salvo sozinho.',
        [M(0.2, 1.2, 'tab:Arquivo'), HL(1.2, 'tab:Arquivo'), CO(1.2, 'tab:Arquivo', 'Arquivo > Salvar', 'right')])
    add(sec, 'Ctrl + C copia, Ctrl + V cola, Ctrl + X recorta e Ctrl + Z desfaz. No Excel em português, Ctrl + B salva e Ctrl + N deixa em negrito.', [PANEL(0.1, PANEL_KEYS)])

    # Resumo
    sec = 'Resumo'
    add(sec, 'Recapitulando tudo o que você aprendeu hoje.', [PANEL(0.1, PANEL_RECAP)], dur=8)
    add(sec, 'Pratique um pouquinho todo dia e logo você vai estar craque. Boa sorte no trabalho novo!',
        [TITLE('Você consegue!', 'Pratique um pouquinho todo dia. Boa sorte no trabalho novo!')], dur=6)
    return steps


SAY = {
    'Esta é a tela do Excel. Cada arquivo do Excel é chamado de "pasta de trabalho".':
        'Esta é a tela do Excel. Cada arquivo do Excel é chamado de pasta de trabalho.',
    'Cada guia (Página Inicial, Inserir, Dados...) mostra um conjunto diferente de botões.':
        'Cada guia, como Página Inicial, Inserir e Dados, mostra um conjunto diferente de botões.',
    'As colunas são identificadas por letras: A, B, C, D...': 'As colunas são identificadas por letras: A, B, C, D, e assim por diante.',
    'E as linhas são identificadas por números: 1, 2, 3...': 'E as linhas são identificadas por números: um, dois, três...',
    'Lá embaixo ficam as abas. Clique no + para criar outra planilha dentro do mesmo arquivo.':
        'Lá embaixo ficam as abas. Clique no sinal de mais para criar outra planilha dentro do mesmo arquivo.',
    'O texto "Calculadora científica" ficou cortado, porque a coluna A é estreita demais.':
        'O texto Calculadora científica ficou cortado, porque a coluna A é estreita demais.',
    'Errou alguma coisa? Aperte Ctrl + Z para desfazer. Para corrigir, clique na célula e digite de novo.':
        'Errou alguma coisa? Aperte Control Z para desfazer. Para corrigir, clique na célula e digite de novo.',
    'Com os títulos selecionados, clique em N (Negrito) para destacar o texto.':
        'Com os títulos selecionados, clique no N, de Negrito, para destacar o texto.',
    'Use o balde de tinta (Cor de Preenchimento) para colorir o fundo das células.':
        'Use o balde de tinta, que é a Cor de Preenchimento, para colorir o fundo das células.',
    'Agora selecione os preços e clique em Moeda para mostrar os valores com R$.':
        'Agora selecione os preços e clique em Moeda, para mostrar os valores em reais.',
    'Vamos calcular o Total de cada produto, que é a Quantidade vezes o Preço. Clique na célula D2.':
        'Vamos calcular o total de cada produto, que é a quantidade vezes o preço. Clique na célula D2.',
    'Toda fórmula começa com o sinal de igual (=). Digite o = primeiro.':
        'Toda fórmula começa com o sinal de igual. Então, digite o igual primeiro.',
    'Clique na quantidade (B2), digite * (que é o sinal de vezes) e clique no preço (C2).':
        'Clique na quantidade, B2. Digite o asterisco, que é o sinal de vezes. E clique no preço, C2.',
    'Aperte Enter e pronto: o Excel calcula sozinho! 10 vezes R$ 2,50 dá R$ 25,00.':
        'Aperte Enter e pronto: o Excel calcula sozinho! Dez vezes dois reais e cinquenta dá vinte e cinco reais.',
    'Estes são os sinais usados nas contas: + soma, - subtrai, * multiplica e / divide.':
        'Estes são os sinais usados nas contas: o mais soma, o menos subtrai, o asterisco multiplica e a barra divide.',
    'Repare que o Excel ajusta a fórmula sozinho para cada linha: na linha 3 ela virou =B3*C3.':
        'Repare que o Excel ajusta a fórmula sozinho para cada linha: na linha três, ela virou B3 vezes C3.',
    'E se você mudar um número, o total se atualiza na hora. Veja: trocando 10 por 12...':
        'E se você mudar um número, o total se atualiza na hora. Veja só, trocando dez por doze.',
    'O Excel também tem funções prontas. A mais usada é a SOMA.': 'O Excel também tem funções prontas. A mais usada é a Soma.',
    'Vamos somar todos os totais. Primeiro, escreva "Total geral" na célula A6.':
        'Vamos somar todos os totais. Primeiro, escreva Total geral na célula A6.',
    'Na célula D6, digite =SOMA( e selecione de D2 até D5 com o mouse. Depois feche com ).':
        'Na célula D6, digite igual, Soma, abre parênteses. Selecione de D2 até D5 com o mouse, e depois feche o parênteses.',
    'Aperte Enter: aparece a soma de todos os produtos. D2:D5 quer dizer "de D2 até D5".':
        'Aperte Enter, e aparece a soma de todos os produtos. Os dois pontos entre D2 e D5 querem dizer: de D2 até D5.',
    'Dica: o botão AutoSoma (Σ) faz essa mesma soma automaticamente, com um clique só.':
        'Dica: o botão AutoSoma faz essa mesma soma automaticamente, com um clique só.',
    'Outras funções muito usadas são MÉDIA, MÁXIMO e MÍNIMO. Elas funcionam do mesmo jeito que a SOMA.':
        'Outras funções muito usadas são Média, Máximo e Mínimo. Elas funcionam do mesmo jeito que a Soma.',
    'Clique na setinha de Total e escolha "Classificar do Maior para o Menor".':
        'Clique na setinha de Total e escolha: Classificar do Maior para o Menor.',
    'Ctrl + C copia, Ctrl + V cola, Ctrl + X recorta e Ctrl + Z desfaz. No Excel em português, Ctrl + B salva e Ctrl + N deixa em negrito.':
        'Alguns atalhos úteis: Control C copia, Control V cola, Control X recorta e Control Z desfaz. No Excel em português, Control B salva, e Control N deixa em negrito.',
    'Recapitulando tudo o que você aprendeu hoje.':
        'Recapitulando: células, digitação, formatação, fórmulas, funções, filtros e gráficos. Você já sabe o essencial!',
    'Pratique um pouquinho todo dia e logo você vai estar craque. Boa sorte no trabalho novo!':
        'Pratique um pouquinho todo dia, e logo você vai estar craque. Boa sorte no trabalho novo!',
}
VOICE = 'pt-BR-ThalitaMultilingualNeural'
AUDIO_DIR = 'audio'
SR = 24000
NARR_START = 0.35


def narrate(steps):
    """Gera a narração de cada passo (vozes neurais) e devolve a duração de cada áudio."""
    import asyncio, hashlib, os
    import edge_tts
    os.makedirs(AUDIO_DIR, exist_ok=True)
    proxy = os.environ.get('HTTPS_PROXY')

    async def one(text, path):
        for attempt in range(4):
            try:
                await edge_tts.Communicate(text, VOICE, rate='-3%', proxy=proxy).save(path)
                return
            except Exception as e:  # rede instável: tenta de novo
                print('tts erro', e, file=sys.stderr)
                await asyncio.sleep(2 * (attempt + 1))
        raise RuntimeError('falha no TTS')

    for s in steps:
        text = SAY.get(s['sub'], s['sub'])
        h = hashlib.md5((VOICE + text).encode()).hexdigest()[:12]
        mp3 = f'{AUDIO_DIR}/{h}.mp3'
        if not os.path.exists(mp3) or os.path.getsize(mp3) == 0:
            asyncio.run(one(text, mp3))
        raw = subprocess.run(['ffmpeg', '-v', 'error', '-i', mp3, '-f', 's16le', '-ac', '1', '-ar', str(SR), '-'],
                             capture_output=True, check=True).stdout
        s['pcm'] = raw
        s['adur'] = len(raw) / 2 / SR


TRANSIENT = dict(highlight=None, callout=None, panel=None, title=None, keys=None, click=None, pressed=None,
                 flash=None, drag=None)


def initial_state():
    st = dict(cells={}, sel=pr('A1'), edit=None, cur=(760.0, 430.0), tab='home', colw={}, filter=False,
              menu=False, chart=0.0)
    st.update(TRANSIENT)
    return st


def step_duration(step):
    act_end = max([a[1] for a in step['acts']] + [0]) + 1.0
    voice = NARR_START + step.get('adur', 0) + 0.7
    return max(step['dur'] or 0, act_end, voice, 2.5)


def apply_step(step, base, t):
    st = copy.deepcopy(base)
    st.update(TRANSIENT)
    for t0, t1, fn in step['acts']:
        if t < t0:
            continue
        q = 1.0 if t1 <= t0 else max(0.0, min(1.0, (t - t0) / (t1 - t0)))
        fn(st, q)
    return st


def srt_time(t):
    ms = int(round(t * 1000))
    h, ms = divmod(ms, 3600000)
    m, ms = divmod(ms, 60000)
    s, ms = divmod(ms, 1000)
    return f'{h:02}:{m:02}:{s:02},{ms:03}'


JOB_CTX = None


def render_job(job):
    i, tloc = job
    steps, bases = JOB_CTX
    s = steps[i]
    return render(apply_step(s, bases[i], tloc), s['sub'], s['sec'], tloc).tobytes()


def main():
    out = sys.argv[1]
    srt = sys.argv[2]
    preview = sys.argv[3] if len(sys.argv) > 3 else None
    steps = build_steps()
    narrate(steps)
    durs = [step_duration(s) for s in steps]
    bases = [initial_state()]
    for s, d in zip(steps, durs):
        bases.append(apply_step(s, bases[-1], d + 1))
    total = sum(durs)
    print(f'{len(steps)} passos, {total:.1f}s', file=sys.stderr)

    # legendas .srt
    with open(srt, 'w', encoding='utf-8') as f:
        t = 0
        for i, (s, d) in enumerate(zip(steps, durs), 1):
            f.write(f'{i}\n{srt_time(t)} --> {srt_time(t + d - 0.05)}\n')
            f.write('\n'.join(wrap(s['sub'], 25, 1160, 'SemiBold')) + '\n\n')
            t += int(round(d * FPS)) / FPS

    if preview:
        # salva um quadro do meio de cada passo para conferência
        for i, (s, d) in enumerate(zip(steps, durs)):
            st = apply_step(s, bases[i], d * 0.85)
            render(st, s['sub'], s['sec'], d * 0.85).save(f'{preview}/step{i:02}.png')
        return

    W2, H2 = int(W * S), int(H * S)
    import numpy as np
    nframes = sum(int(round(d * FPS)) for d in durs)
    track = np.zeros(int(nframes / FPS * SR) + SR, dtype=np.int16)
    t = 0.0
    for s, d in zip(steps, durs):
        pcm = np.frombuffer(s['pcm'], dtype=np.int16)
        i0 = int((t + NARR_START) * SR)
        track[i0:i0 + len(pcm)] = pcm[:len(track) - i0]
        t += int(round(d * FPS)) / FPS
    wav = AUDIO_DIR + '/narracao.raw'
    track.tobytes() and open(wav, 'wb').write(track.tobytes())
    ff = subprocess.Popen(['ffmpeg', '-y', '-loglevel', 'error', '-f', 'rawvideo', '-pix_fmt', 'rgb24',
                           '-s', f'{W2}x{H2}', '-r', str(FPS), '-i', '-',
                           '-f', 's16le', '-ar', str(SR), '-ac', '1', '-i', wav,
                           '-c:v', 'libx264', '-preset', 'medium', '-crf', '20', '-pix_fmt', 'yuv420p',
                           '-af', 'highpass=f=70,loudnorm=I=-16:TP=-1.5:LRA=11,aresample=48000',
                           '-c:a', 'aac', '-b:a', '160k', '-ac', '2', '-shortest', '-movflags', '+faststart', out],
                          stdin=subprocess.PIPE)
    global JOB_CTX
    JOB_CTX = (steps, bases)
    jobs = [(i, k / FPS) for i, d in enumerate(durs) for k in range(int(round(d * FPS)))]
    import multiprocessing as mp
    with mp.get_context('fork').Pool(4) as pool:
        for n, buf in enumerate(pool.imap(render_job, jobs, chunksize=16)):
            ff.stdin.write(buf)
            if n % 900 == 0:
                print(f'quadro {n}/{len(jobs)}', file=sys.stderr)
    ff.stdin.close()
    ff.wait()


if __name__ == '__main__':
    main()
