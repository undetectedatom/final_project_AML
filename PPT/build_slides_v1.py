"""Build the model-results slides on the GCOE template (minimal research style)."""
from pathlib import Path

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

PROJ = Path('/home/maxwell/project/courses/fall_2026/final_project_AML')
TEMPLATE = PROJ / 'PPT/GCOE-PowerPoint Template_2023.pptx'
OUT = PROJ / 'PPT/model_results_slides_v1.pptx'
W = Path('/tmp/claude-1000/s/110925120188/scratchpad')


def rgb(h):
    return RGBColor.from_string(h)


# Template colors: header/logo + one accent per slide only
ACCENT = rgb('E8590C')       # UIUC orange, slightly deepened for text legibility
ACCENT_TINT = rgb('FFF3EB')
# Neutral scientific palette
INK = rgb('1F2933')          # titles / strong text
TEXT = rgb('3E4C59')         # body
MUTED = rgb('7B8794')        # captions
RULE = rgb('D3D9E0')         # 1pt borders, dividers
CARD = rgb('F6F7F9')         # light card fill
WHITE = rgb('FFFFFF')
STEEL = rgb('5B7A99')        # muted steel blue (data)
STEEL_LIGHT = rgb('EEF2F6')
ARROW = rgb('9AA5B1')

# Strict type scale
T_TITLE, T_SUB, T_BODY, T_CAP = 30, 15, 12, 10
MONO = 'Consolas'
FOOTER = 'CS 441 · COTTON VS. PALMER WEED'


# ---------- sample input images ----------
def square_thumb(src, dst, size=300):
    im = Image.open(src).convert('RGB')
    side = max(im.size)
    canvas = Image.new('RGB', (side, side), (0, 0, 0))
    canvas.paste(im, ((side - im.width) // 2, (side - im.height) // 2))
    canvas.resize((size, size)).save(dst)
    return dst


DS = PROJ / 'processed_dataset/train'
COTTON_IMG = square_thumb(sorted((DS / 'cotton').glob('*.png'))[0], W / 'cotton.png')
PALMER_IMG = square_thumb(sorted((DS / 'palmer').glob('*.png'))[0], W / 'palmer.png')

# ---------- open template, drop its sample slides ----------
prs = Presentation(TEMPLATE)
sldIdLst = prs.slides._sldIdLst
for sldId in list(sldIdLst):
    prs.part.drop_rel(sldId.rId)
    sldIdLst.remove(sldId)
LAYOUT = prs.slide_layouts[10]  # "2 Column White"


# ---------- text helpers ----------
def set_text(tf, runs, size=T_BODY, color=TEXT, bold=False, align=None, mono=False):
    """runs: str, or list of paragraphs; each paragraph a str or list of (text, opts)."""
    if isinstance(runs, str):
        runs = [runs]
    tf.clear()
    for i, para in enumerate(runs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if align is not None:
            p.alignment = align
        if isinstance(para, str):
            para = [(para, {})]
        for text, o in para:
            r = p.add_run()
            r.text = text
            f = r.font
            f.size = Pt(o.get('size', size))
            f.color.rgb = o.get('color', color)
            f.bold = o.get('bold', bold)
            if o.get('mono', mono):
                f.name = MONO
            r._r.get_or_add_rPr().set('spc', '0')  # normal tracking everywhere
    return tf


def textbox(slide, x, y, w, h, runs, size=T_BODY, color=TEXT, bold=False, align=PP_ALIGN.LEFT,
            anchor=MSO_ANCHOR.TOP, mono=False, name=None):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    for side in ('left', 'right', 'top', 'bottom'):
        setattr(tf, f'margin_{side}', 0)
    set_text(tf, runs, size, color, bold, align, mono)
    if name:
        tb.name = name
    return tb


def card(slide, x, y, w, h, fill=CARD, border=RULE, width=1.0, dash=False, radius=0.06, name=None):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    s.adjustments[0] = radius
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    if border is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = border
        s.line.width = Pt(width)
        if dash:
            s.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    s.shadow.inherit = False
    s.text_frame.text = ''
    if name:
        s.name = name
    return s


def card_text(slide, x, y, w, h, title, lines=(), title_color=INK, **kw):
    """Card with centred title (body size, bold) and caption-size detail lines."""
    s = card(slide, x, y, w, h, **kw)
    tf = s.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for side in ('left', 'right'):
        setattr(tf, f'margin_{side}', Inches(0.06))
    paras = [[(title, {'bold': True, 'color': title_color})]] + [[(l, {'size': T_CAP, 'color': MUTED})] for l in lines]
    set_text(tf, paras, T_BODY, TEXT, False, PP_ALIGN.CENTER)
    return s


def arrow(slide, x1, y, x2):
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y), Inches(x2), Inches(y))
    c.line.color.rgb = ARROW
    c.line.width = Pt(1.25)
    ln = c.line._get_or_add_ln()
    tail = etree.SubElement(ln, qn('a:tailEnd'))
    tail.set('type', 'triangle')
    tail.set('w', 'sm')
    tail.set('len', 'sm')
    return c


def vline(slide, x, y1, y2):
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y1), Inches(x), Inches(y2))
    c.line.color.rgb = RULE
    c.line.width = Pt(1)
    return c


def status_tag(slide, x, y, trained):
    """Small text tag: accent text for trained, muted for frozen; no solid fill."""
    return textbox(slide, x, y, 0.9, 0.22, 'TRAINED' if trained else 'FROZEN', size=T_CAP,
                   color=ACCENT if trained else MUTED, bold=True, align=PP_ALIGN.RIGHT)


def section(slide, x, y, w, text):
    return textbox(slide, x, y, w, 0.3, text, size=T_SUB, color=INK, bold=True)


def new_slide(heading, subhead):
    s = prs.slides.add_slide(LAYOUT)
    for ph in list(s.placeholders):
        idx = ph.placeholder_format.idx
        if idx == 10:
            ph.left, ph.top, ph.width, ph.height = Inches(0.73), Inches(0.68), Inches(10.4), Inches(0.6)
            ph.text_frame.vertical_anchor = MSO_ANCHOR.BOTTOM
            set_text(ph.text_frame, heading, T_TITLE, INK, True)
        elif idx == 11:
            ph.left, ph.top, ph.width, ph.height = Inches(0.73), Inches(1.32), Inches(10.4), Inches(0.35)
            set_text(ph.text_frame, subhead, T_SUB, MUTED)
        elif idx == 30:
            ph.width = Inches(9.0)
            set_text(ph.text_frame, FOOTER, T_CAP, MUTED)
        else:
            ph._element.getparent().remove(ph._element)
    return s


# ---------- table helpers ----------
def cell_borders(cell, bottom=None, top=None):
    """Remove all cell borders, then add optional bottom/top rules: (hex, pt)."""
    tcPr = cell._tc.get_or_add_tcPr()
    for tag_ in ('a:lnL', 'a:lnR', 'a:lnT', 'a:lnB'):
        for old in tcPr.findall(qn(tag_)):
            tcPr.remove(old)
    spec = {'a:lnL': None, 'a:lnR': None, 'a:lnT': top, 'a:lnB': bottom}
    # schema order: lnL, lnR, lnT, lnB must precede fill elements
    for i, (tag_, val) in enumerate(spec.items()):
        ln = etree.Element(qn(tag_))
        if val is None:
            ln.set('w', '0')
            etree.SubElement(ln, qn('a:noFill'))
        else:
            ln.set('w', str(int(val[1] * 12700)))
            sf = etree.SubElement(ln, qn('a:solidFill'))
            c = etree.SubElement(sf, qn('a:srgbClr'))
            c.set('val', val[0])
        tcPr.insert(i, ln)


def plain_table(slide, rows, cols, x, y, w, h):
    gf = slide.shapes.add_table(rows, cols, Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = gf.table
    tblPr = tbl._tbl.tblPr
    tblPr.set('firstRow', '0')
    tblPr.set('bandRow', '0')
    return tbl


def fill_cell(cell, text, fill=None, **kw):
    if fill is None:
        cell.fill.background()
    else:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = cell.margin_right = Inches(0.08)
    cell.margin_top = cell.margin_bottom = Inches(0.03)
    set_text(cell.text_frame, text, **kw)


def lerp_hex(a, b, t):
    a = [int(a[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(b[i:i + 2], 16) for i in (0, 2, 4)]
    return ''.join(f'{round(x + (y - x) * t):02X}' for x, y in zip(a, b))


# ---------- diagram geometry ----------
L, R = 0.73, 12.6
DY = 2.45          # top of diagram row
DH = 1.35
MID = DY + DH / 2
AW = 0.32          # arrow length


def input_block(s, x):
    w = 1.45
    card(s, x, DY, w, DH)
    s.shapes.add_picture(str(COTTON_IMG), Inches(x + 0.1), Inches(DY + 0.12), Inches(0.6), Inches(0.6))
    s.shapes.add_picture(str(PALMER_IMG), Inches(x + 0.75), Inches(DY + 0.12), Inches(0.6), Inches(0.6))
    textbox(s, x + 0.05, DY + 0.8, w - 0.1, 0.5,
            [[('Input image', {'bold': True, 'color': INK})], [('plant crop', {'size': T_CAP, 'color': MUTED})]],
            align=PP_ALIGN.CENTER)
    return x + w


def output_block(s, x):
    w = R - x
    card(s, x, DY, w, DH)
    for i, name in enumerate(('Cotton', 'Palmer')):
        b = card(s, x + 0.12, DY + 0.2 + i * 0.52, w - 0.24, 0.42, fill=WHITE, radius=0.15)
        b.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_text(b.text_frame, name, T_BODY, INK, True, PP_ALIGN.CENTER)


def resnet_diagram(s, frozen):
    x = input_block(s, L)
    arrow(s, x, MID, x + AW); x += AW
    card_text(s, x, DY, 1.55, DH, 'Preprocess',
              ['pad + resize 224²', 'flip, rotate ±20°', 'ImageNet norm.'])
    x += 1.55
    arrow(s, x, MID, x + AW); x += AW
    # Backbone container
    bw = 5.15
    if frozen:
        card(s, x, DY, bw, DH, fill=CARD, border=ARROW, width=1.0, dash=True)
    else:
        card(s, x, DY, bw, DH, fill=ACCENT_TINT, border=ACCENT, width=1.25)
    textbox(s, x + 0.14, DY + 0.1, 3.5, 0.25,
            [[('ResNet18 backbone', {'bold': True, 'color': INK}),
              ('   ImageNet-pretrained', {'size': T_CAP, 'color': MUTED})]])
    status_tag(s, x + bw - 1.04, DY + 0.11, trained=not frozen)
    stages = [('conv1', '7×7, 64'), ('layer1', '64 ch'), ('layer2', '128 ch'),
              ('layer3', '256 ch'), ('layer4', '512 ch'), ('avg pool', '512-d')]
    sw, gap = 0.76, 0.06
    sx = x + 0.14
    for n, d in stages:
        st = card_text(s, sx, DY + 0.45, sw, 0.75, n, [d], fill=WHITE, border=RULE)
        st.text_frame.margin_left = st.text_frame.margin_right = Inches(0.02)
        sx += sw + gap
    x += bw
    arrow(s, x, MID, x + AW); x += AW
    # Linear head — always trained
    hw = 1.3
    card(s, x, DY, hw, DH, fill=ACCENT_TINT, border=ACCENT, width=1.25)
    textbox(s, x + 0.05, DY + 0.3, hw - 0.1, 0.6,
            [[('Linear head', {'bold': True, 'color': INK})], [('FC 512 → 2', {'size': T_CAP, 'color': MUTED})]],
            align=PP_ALIGN.CENTER)
    textbox(s, x + 0.05, DY + DH - 0.33, hw - 0.1, 0.22, 'TRAINED', size=T_CAP, color=ACCENT, bold=True,
            align=PP_ALIGN.CENTER)
    x += hw
    arrow(s, x, MID, x + AW); x += AW
    output_block(s, x)


def pixel_diagram(s, steps, model):
    x = input_block(s, L)
    out_w, model_w = 1.3, 2.45
    sw = (R - x - out_w - model_w - AW * (len(steps) + 2)) / len(steps)
    for t, d in steps:
        arrow(s, x, MID, x + AW); x += AW
        card_text(s, x, DY, sw, DH, t, d)
        x += sw
    arrow(s, x, MID, x + AW); x += AW
    title, lines = model
    card_text(s, x, DY, model_w, DH, title, lines, fill=ACCENT_TINT, border=ACCENT, width=1.25)
    x += model_w
    arrow(s, x, MID, x + AW); x += AW
    output_block(s, x)


# ---------- bottom 3-column grid ----------
GT = 4.25                    # grid top
GB = 6.75                    # grid bottom
GAP = 0.5
CW = (R - L - 2 * GAP) / 3   # column width
COLX = [L + i * (CW + GAP) for i in range(3)]


def results_grid(s, acc, correct, p, r, f1, cm, impl):
    for i in (1, 2):
        vline(s, COLX[i] - GAP / 2, GT + 0.05, GB)

    # 1 — Implementation
    x = COLX[0]
    section(s, x, GT, CW, 'Implementation')
    paras = [[(k, {'bold': True, 'color': INK}), ('   ' + v, {})] for k, v in impl]
    tb = textbox(s, x, GT + 0.45, CW, GB - GT - 0.45, paras)
    for para in tb.text_frame.paragraphs:
        para.space_after = Pt(5)

    # 2 — Test results
    x = COLX[1]
    section(s, x, GT, CW, 'Test results')
    textbox(s, x, GT + 0.42, CW, 0.55, acc, size=T_TITLE, color=INK, bold=True, mono=True)
    textbox(s, x, GT + 0.97, CW, 0.25, f'accuracy · {correct} / 750 correct', size=T_CAP, color=MUTED)
    tbl = plain_table(s, 3, 2, x, GT + 1.35, CW, 1.05)
    tbl.columns[0].width = Inches(CW - 1.2)
    tbl.columns[1].width = Inches(1.2)
    for i, (name, val) in enumerate([('Macro precision', p), ('Macro recall', r), ('Macro F1', f1)]):
        tbl.rows[i].height = Inches(0.35)
        fill_cell(tbl.cell(i, 0), name, color=TEXT)
        fill_cell(tbl.cell(i, 1), val, color=INK, mono=True, align=PP_ALIGN.RIGHT)
        for j in (0, 1):
            tbl.cell(i, j).margin_left = 0 if j == 0 else Inches(0.08)
            tbl.cell(i, j).margin_right = 0 if j == 1 else Inches(0.08)
            cell_borders(tbl.cell(i, j), top=('D3D9E0', 0.75) if i == 0 else None, bottom=('D3D9E0', 0.75))

    # 3 — Confusion matrix (row-normalized single-hue heatmap)
    x = COLX[2]
    section(s, x, GT, CW, 'Confusion matrix')
    tbl = plain_table(s, 3, 3, x, GT + 0.45, CW, 1.6)
    first = CW - 2 * 1.1
    tbl.columns[0].width = Inches(first)
    tbl.columns[1].width = Inches(1.1)
    tbl.columns[2].width = Inches(1.1)
    tbl.rows[0].height = Inches(0.4)
    fill_cell(tbl.cell(0, 0), 'actual ↓  predicted →', size=T_CAP, color=MUTED)
    for j, n in enumerate(('Cotton', 'Palmer'), start=1):
        fill_cell(tbl.cell(0, j), n, color=INK, bold=True, align=PP_ALIGN.CENTER)
    for i, n in enumerate(('Cotton', 'Palmer'), start=1):
        tbl.rows[i].height = Inches(0.6)
        fill_cell(tbl.cell(i, 0), n, color=INK, bold=True)
        row = cm[i - 1]
        for j in (1, 2):
            t = row[j - 1] / sum(row)               # row-normalized share
            hexfill = lerp_hex('F2F5F8', '4F6D8A', t)
            fill_cell(tbl.cell(i, j), str(row[j - 1]), fill=rgb(hexfill),
                      size=T_SUB, bold=True, mono=True, align=PP_ALIGN.CENTER,
                      color=WHITE if t > 0.5 else INK)
    for i in range(3):
        for j in range(3):
            c = tbl.cell(i, j)
            if i > 0 and j > 0:
                # white gutters between heatmap cells
                tcPr = c._tc.get_or_add_tcPr()
                cell_borders(c)
                for ln in tcPr.findall(qn('a:lnL')) + tcPr.findall(qn('a:lnR')) + \
                        tcPr.findall(qn('a:lnT')) + tcPr.findall(qn('a:lnB')):
                    for ch in list(ln):
                        ln.remove(ch)
                    ln.set('w', str(int(2 * 12700)))
                    sf = etree.SubElement(ln, qn('a:solidFill'))
                    etree.SubElement(sf, qn('a:srgbClr')).set('val', 'FFFFFF')
            else:
                cell_borders(c)
    textbox(s, x, GT + 2.12, CW, 0.25, 'shading = row-normalized share',
            size=T_CAP, color=MUTED)


def pipeline_label(s):
    section(s, L, DY - 0.45, 8, 'Model structure & pipeline')


# ---------- Slide 1: ResNet18 fine-tuning ----------
s = new_slide('ResNet18 — End-to-End Fine-Tuning', 'Experiment 1  ·  deep learning  ·  deep_learning.py')
pipeline_label(s)
resnet_diagram(s, frozen=False)
results_grid(s, '99.73%', 748, '99.78%', '99.67%', '99.72%', [[298, 2], [0, 450]], [
    ('Weights', 'ImageNet init; all updated'),
    ('Optimizer', 'AdamW, lr 3e-4, batch 32'),
    ('Loss', 'cross-entropy'),
    ('Training', '30 epochs, seed 42'),
    ('Selection', 'best val. macro F1 → epoch 3'),
])

# ---------- Slide 2: ResNet18 linear probe ----------
s = new_slide('ResNet18 — Linear Probing', 'Experiment 2  ·  deep learning  ·  linear_probe.py')
pipeline_label(s)
resnet_diagram(s, frozen=True)
results_grid(s, '99.47%', 746, '99.50%', '99.39%', '99.44%', [[297, 3], [1, 449]], [
    ('Weights', 'backbone frozen, incl. BN stats'),
    ('Trainable', 'FC 512 → 2 (1,026 params)'),
    ('Optimizer', 'AdamW, lr 3e-4, batch 32'),
    ('Training', '30 epochs, seed 42'),
    ('Selection', 'best val. macro F1 → epoch 28'),
])

# ---------- Slide 3: KNN ----------
s = new_slide('K-Nearest Neighbors — Raw Pixels', 'Experiment 3  ·  traditional baseline  ·  knn.py')
pipeline_label(s)
pixel_diagram(s, [
    ('Resize', ['pad to square', '→ 64×64 RGB']),
    ('Flatten', ['12,288-d', 'pixel vector']),
    ('L2 normalize', ['unit-length', 'feature vector']),
], ('KNN classifier', ['cosine distance, brute force', 'majority vote, K = 1']))
results_grid(s, '92.00%', 690, '91.44%', '92.83%', '91.83%', [[291, 9], [51, 399]], [
    ('Features', 'raw pixels, nothing learned'),
    ('Fit', 'stores 2,785 training vectors'),
    ('K grid', '1, 3, 5, 7, 9, 11, 15'),
    ('Selection', 'best val. macro F1 → K = 1'),
    ('Val. macro F1', '0.8780'),
])

# ---------- Slide 4: Logistic regression ----------
s = new_slide('Logistic Regression — Raw Pixels', 'Experiment 4  ·  traditional baseline  ·  logistic_regression.py')
pipeline_label(s)
pixel_diagram(s, [
    ('Resize', ['pad to square', '→ 64×64 RGB']),
    ('Flatten', ['12,288-d', 'pixel vector']),
    ('Standardize', ['zero mean, unit var.', 'fit on train only']),
], ('Logistic regression', ['p = σ(wᵀx + b), L2 penalty', 'C = 1e-5']))
results_grid(s, '96.93%', 727, '96.55%', '97.17%', '96.83%', [[295, 5], [18, 432]], [
    ('Pipeline', 'StandardScaler → LogReg'),
    ('Solver', 'lbfgs, max_iter 5000'),
    ('C grid', '1e-6 … 1 (7 values, ×10)'),
    ('Selection', 'best val. macro F1 → C = 1e-5'),
    ('Val. macro F1', '0.9752'),
])

# ---------- Slide 5: Summary ----------
s = new_slide('Test Results Summary', 'All four models  ·  same 750-image test split (300 cotton, 450 palmer)')
models = ['KNN\n(pixels)', 'Logistic reg.\n(pixels)', 'ResNet18\n(fine-tuned)', 'ResNet18\n(linear probe)']
BEST = 3  # table column index of ResNet18 (fine-tuned)
rows = [
    ('Validation accuracy', ['87.88%', '97.60%', '100.00%', '99.60%']),
    ('Test accuracy', ['92.00%', '96.93%', '99.73%', '99.47%']),
    ('Macro precision', ['91.44%', '96.55%', '99.78%', '99.50%']),
    ('Macro recall', ['92.83%', '97.17%', '99.67%', '99.39%']),
    ('Macro F1-score', ['91.83%', '96.83%', '99.72%', '99.44%']),
    ('Correct / 750', ['690', '727', '748', '746']),
    ('Incorrect', ['60', '23', '2', '4']),
]
section(s, L, 2.05, 7, 'All metrics')
tx, ty = L, 2.5
tw = 7.3
tbl = plain_table(s, len(rows) + 1, 5, tx, ty, tw, 4.0)
tbl.columns[0].width = Inches(1.9)
for j in range(1, 5):
    tbl.columns[j].width = Inches((tw - 1.9) / 4)
tbl.rows[0].height = Inches(0.62)
for j in range(5):
    best = j == BEST
    head = 'Metric' if j == 0 else models[j - 1]
    fill_cell(tbl.cell(0, j), head.split('\n'), fill=ACCENT_TINT if best else CARD, color=INK, bold=True,
              align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER)
    cell_borders(tbl.cell(0, j), bottom=('3E4C59', 1.25))
for i, (name, vals) in enumerate(rows, start=1):
    tbl.rows[i].height = Inches(0.44)
    fill_cell(tbl.cell(i, 0), name, color=TEXT)
    for j in range(1, 5):
        best = j == BEST
        fill_cell(tbl.cell(i, j), vals[j - 1], fill=ACCENT_TINT if best else None,
                  color=INK if best else TEXT, bold=best, mono=True, align=PP_ALIGN.CENTER)
    for j in range(5):
        cell_borders(tbl.cell(i, j), bottom=('D3D9E0', 0.75) if i < len(rows) else ('3E4C59', 1.25))

# Single-metric chart: test errors (out of 750), horizontal bars from zero
cx, cw = 8.45, R - 8.45
section(s, cx, 2.05, cw, 'Test errors (of 750)')
cd = CategoryChartData()
cats = ['KNN (pixels)', 'Logistic reg. (pixels)', 'ResNet18 (fine-tuned)', 'ResNet18 (linear probe)']
errs = (60, 23, 2, 4)
cd.categories = cats
cd.add_series('Incorrect predictions', errs)
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(cx), Inches(2.45), Inches(cw), Inches(3.9), cd)
ch = gf.chart
ch.has_title = False
ch.has_legend = False
ch.font.size = Pt(T_CAP)
ch.font.color.rgb = TEXT
ca = ch.category_axis
ca.reverse_order = True            # same top-to-bottom order as the table columns
ca.tick_labels.font.size = Pt(T_CAP)
ca.tick_labels.font.color.rgb = TEXT
ca.format.line.color.rgb = RULE
from pptx.enum.chart import XL_TICK_MARK
ca.major_tick_mark = XL_TICK_MARK.NONE
va = ch.value_axis
va.minimum_scale = 0
va.maximum_scale = 70
va.major_unit = 10
va.has_major_gridlines = True
va.major_gridlines.format.line.color.rgb = rgb('EBEEF2')
va.format.line.fill.background()
va.tick_labels.font.size = Pt(T_CAP)
va.tick_labels.font.color.rgb = MUTED
va.visible = False
plot = ch.plots[0]
plot.gap_width = 110
plot.has_data_labels = True
dl = plot.data_labels
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size = Pt(T_BODY)
dl.font.name = MONO
dl.font.color.rgb = INK
ser = plot.series[0]
ser.format.fill.solid()
ser.format.fill.fore_color.rgb = STEEL
pt = ser.points[2]
pt.format.fill.solid()
pt.format.fill.fore_color.rgb = ACCENT
textbox(s, cx, 6.42, cw, 0.25, 'Bars start at zero; lower is better.', size=T_CAP, color=MUTED)

prs.save(OUT)
print('saved', OUT)
