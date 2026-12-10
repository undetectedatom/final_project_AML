"""Build v2 of the model-results slides on the GCOE template.

Rules: two font sizes only (28 pt titles / headline numbers, 18 pt everything else),
black text (white only on dark fills), template used only for header/background/logo,
neutral muted palette for diagrams, every diagram drawn as editable PowerPoint shapes.
"""
import tempfile
from pathlib import Path

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_MARK
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

PROJ = Path(__file__).resolve().parent.parent
TEMPLATE = PROJ / 'PPT/GCOE-PowerPoint Template_2023.pptx'
OUT = PROJ / 'PPT/model_results_slides_v2.pptx'
TMP = Path(tempfile.mkdtemp())


def rgb(h):
    return RGBColor.from_string(h)


# ---- palette (neutral, muted) ----
BLACK = rgb('000000')
WHITE = rgb('FFFFFF')
CARD = rgb('F1F3F5')          # neutral card fill
BORDER = rgb('B4BCC5')        # 1 pt card border
ARROW = rgb('6B7680')
TRAIN_FILL = rgb('DDEAE6')    # muted sage tint = trained
TRAIN_LINE = rgb('4F7F77')
FROZEN_LINE = rgb('7F8A94')   # dashed = frozen
HEAT_LO, HEAT_HI = 'EEF2F6', '3E5C78'   # single-hue slate heatmap
HILITE = rgb('E4ECF3')        # summary: highlighted column tint
BAR = rgb('9DB0C3')
BAR_HI = rgb('3E5C78')

# ---- type scale: two sizes only ----
BIG, BODY = 28, 18

# ---- grid ----
L, R = 0.73, 12.6


def square_thumb(src, dst, size=300):
    im = Image.open(src).convert('RGB')
    side = max(im.size)
    canvas = Image.new('RGB', (side, side), (0, 0, 0))
    canvas.paste(im, ((side - im.width) // 2, (side - im.height) // 2))
    canvas.resize((size, size)).save(dst)
    return dst


DS = PROJ / 'processed_dataset/train'
COTTON_IMG = square_thumb(sorted((DS / 'cotton').glob('*.png'))[0], TMP / 'cotton.png')
PALMER_IMG = square_thumb(sorted((DS / 'palmer').glob('*.png'))[0], TMP / 'palmer.png')

prs = Presentation(TEMPLATE)
for sldId in list(prs.slides._sldIdLst):
    prs.part.drop_rel(sldId.rId)
    prs.slides._sldIdLst.remove(sldId)
LAYOUT = prs.slide_layouts[10]  # "2 Column White"


# ---------------- text ----------------
def set_text(tf, paras, size=BODY, color=BLACK, bold=False, align=None, space_after=0):
    """paras: str | list of paragraphs; a paragraph is str | list of (text, opts)."""
    if isinstance(paras, str):
        paras = [paras]
    tf.clear()
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if align is not None:
            p.alignment = align
        if space_after:
            p.space_after = Pt(space_after)
        if isinstance(para, str):
            para = [(para, {})]
        for text, o in para:
            r = p.add_run()
            r.text = text
            r.font.size = Pt(o.get('size', size))
            r.font.color.rgb = o.get('color', color)
            r.font.bold = o.get('bold', bold)
            r._r.get_or_add_rPr().set('spc', '0')
    return tf


def textbox(s, x, y, w, h, paras, size=BODY, color=BLACK, bold=False, align=PP_ALIGN.LEFT,
            anchor=MSO_ANCHOR.TOP, space_after=0):
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    set_text(tf, paras, size, color, bold, align, space_after)
    return tb


def card(s, x, y, w, h, paras=None, fill=CARD, line=BORDER, width=1.0, dash=False, bold_first=True):
    sh = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.adjustments[0] = min(0.08, 0.08 * 1.0 / max(h, 0.01) * 1.0) if h < 1 else 0.06
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    sh.line.color.rgb = line
    sh.line.width = Pt(width)
    if dash:
        sh.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    sh.shadow.inherit = False
    tf = sh.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.04)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    if paras:
        if isinstance(paras, str):
            paras = [paras]
        paras = [[(p, {'bold': bold_first and i == 0})] if isinstance(p, str) else p
                 for i, p in enumerate(paras)]
        set_text(tf, paras, align=PP_ALIGN.CENTER)
    else:
        tf.text = ''
    return sh


def arrow(s, x1, y, x2):
    c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y), Inches(x2), Inches(y))
    c.line.color.rgb = ARROW
    c.line.width = Pt(1.5)
    tail = etree.SubElement(c.line._get_or_add_ln(), qn('a:tailEnd'))
    tail.set('type', 'triangle')
    return c


def vline(s, x, y1, y2):
    c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y1), Inches(x), Inches(y2))
    c.line.color.rgb = BORDER
    c.line.width = Pt(1)


def heading(s, x, y, w, text):
    return textbox(s, x, y, w, 0.35, text, bold=True)


def new_slide(title, subtitle):
    s = prs.slides.add_slide(LAYOUT)
    for ph in list(s.placeholders):
        idx = ph.placeholder_format.idx
        if idx == 10:
            ph.left, ph.top, ph.width, ph.height = Inches(L), Inches(0.62), Inches(11.4), Inches(0.55)
            ph.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            ph.text_frame.word_wrap = True
            set_text(ph.text_frame, title, BIG, BLACK, True)
        elif idx == 11:
            ph.left, ph.top, ph.width, ph.height = Inches(L), Inches(1.27), Inches(11.0), Inches(0.4)
            set_text(ph.text_frame, subtitle, BODY, BLACK)
        else:  # drop footer and unused body placeholders
            ph._element.getparent().remove(ph._element)
    return s


# ---------------- tables ----------------
def borders(cell, bottom=None, top=None, all_white=None):
    tcPr = cell._tc.get_or_add_tcPr()
    for t in ('a:lnL', 'a:lnR', 'a:lnT', 'a:lnB'):
        for old in tcPr.findall(qn(t)):
            tcPr.remove(old)
    spec = {'a:lnL': all_white, 'a:lnR': all_white, 'a:lnT': top or all_white, 'a:lnB': bottom or all_white}
    for i, (t, val) in enumerate(spec.items()):
        ln = etree.Element(qn(t))
        if val is None:
            ln.set('w', '0')
            etree.SubElement(ln, qn('a:noFill'))
        else:
            ln.set('w', str(int(val[1] * 12700)))
            etree.SubElement(etree.SubElement(ln, qn('a:solidFill')), qn('a:srgbClr')).set('val', val[0])
        tcPr.insert(i, ln)


def table(s, rows, cols, x, y, widths, heights):
    gf = s.shapes.add_table(rows, cols, Inches(x), Inches(y), Inches(sum(widths)), Inches(sum(heights)))
    t = gf.table
    t._tbl.tblPr.set('firstRow', '0')
    t._tbl.tblPr.set('bandRow', '0')
    for j, w in enumerate(widths):
        t.columns[j].width = Inches(w)
    for i, h in enumerate(heights):
        t.rows[i].height = Inches(h)
    return t


def cell(c, text, fill=None, align=PP_ALIGN.CENTER, **kw):
    if fill is None:
        c.fill.background()
    else:
        c.fill.solid()
        c.fill.fore_color.rgb = fill
    c.vertical_anchor = MSO_ANCHOR.MIDDLE
    c.margin_left = c.margin_right = Inches(0.04)
    c.margin_top = c.margin_bottom = Inches(0.02)
    set_text(c.text_frame, text, align=align, **kw)


def lerp(a, b, t):
    a = [int(a[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(b[i:i + 2], 16) for i in (0, 2, 4)]
    return ''.join(f'{round(p + (q - p) * t):02X}' for p, q in zip(a, b))


# ---------------- diagram ----------------
DY, DH = 2.1, 1.55
MID = DY + DH / 2
AW = 0.32


def input_card(s, x, w=1.45):
    card(s, x, DY, w, DH)
    img = 0.58
    gap = (w - 2 * img) / 3
    s.shapes.add_picture(str(COTTON_IMG), Inches(x + gap), Inches(DY + 0.2), Inches(img), Inches(img))
    s.shapes.add_picture(str(PALMER_IMG), Inches(x + 2 * gap + img), Inches(DY + 0.2), Inches(img), Inches(img))
    textbox(s, x, DY + 0.95, w, 0.4, 'Input', bold=True, align=PP_ALIGN.CENTER)
    return x + w


def output_card(s, x):
    card(s, x, DY, R - x, DH, ['Output', 'cotton', 'palmer'])


def resnet_diagram(s, frozen):
    x = input_card(s, L)
    arrow(s, x, MID, x + AW); x += AW
    card(s, x, DY, 1.7, DH, ['Preprocess', '224 × 224', 'flip, rotate']); x += 1.7
    arrow(s, x, MID, x + AW); x += AW
    head_w, out_w = 1.35, 1.3
    bw = R - x - AW - head_w - AW - out_w
    if frozen:
        card(s, x, DY, bw, DH, fill=CARD, line=FROZEN_LINE, width=1.5, dash=True)
    else:
        card(s, x, DY, bw, DH, fill=TRAIN_FILL, line=TRAIN_LINE, width=1.5)
    textbox(s, x + 0.15, DY + 0.12, bw - 0.3, 0.35,
            [[('ResNet18 backbone', {'bold': True}), ('  (frozen)' if frozen else '  (trained)', {})]])
    tiles = ['conv', '64', '128', '256', '512', 'pool']
    pad, gap = 0.12, 0.06
    tw = (bw - 2 * pad - gap * (len(tiles) - 1)) / len(tiles)
    tx = x + pad
    for t in tiles:
        tile = card(s, tx, DY + 0.62, tw, 0.75, t, fill=WHITE, line=BORDER, bold_first=False)
        tile.text_frame.margin_left = tile.text_frame.margin_right = 0
        tx += tw + gap
    x += bw
    arrow(s, x, MID, x + AW); x += AW
    card(s, x, DY, head_w, DH, ['FC head', '512 → 2', '(trained)'], fill=TRAIN_FILL, line=TRAIN_LINE, width=1.5)
    x += head_w
    arrow(s, x, MID, x + AW); x += AW
    output_card(s, x)


def pixel_diagram(s, steps, model):
    x = input_card(s, L)
    model_w, out_w = 2.5, 1.3
    sw = (R - x - model_w - out_w - AW * (len(steps) + 2)) / len(steps)
    for st in steps:
        arrow(s, x, MID, x + AW); x += AW
        card(s, x, DY, sw, DH, st); x += sw
    arrow(s, x, MID, x + AW); x += AW
    card(s, x, DY, model_w, DH, model, fill=TRAIN_FILL, line=TRAIN_LINE, width=1.5); x += model_w
    arrow(s, x, MID, x + AW); x += AW
    output_card(s, x)


# ---------------- bottom grid ----------------
GT, GB = 4.15, 6.95
GAP = 0.5
CWS = [3.82, 3.55, R - L - 2 * GAP - 3.82 - 3.55]   # implementation | test results | confusion
COLX = [L, L + CWS[0] + GAP, L + CWS[0] + CWS[1] + 2 * GAP]


def results_grid(s, impl, acc, correct, p, r, f1, cm):
    for i in (1, 2):
        vline(s, COLX[i] - GAP / 2, GT, GB)
    # Implementation
    # Implementation: same key/value table layout on every model slide
    CW = CWS[0]
    heading(s, COLX[0], GT, CW, 'Implementation')
    kw = 1.65
    t = table(s, len(impl), 2, COLX[0], GT + 0.5, [kw, CW - kw], [0.42] * len(impl))
    for i, (k, v) in enumerate(impl):
        cell(t.cell(i, 0), k, align=PP_ALIGN.LEFT)
        cell(t.cell(i, 1), v, align=PP_ALIGN.LEFT)
        t.cell(i, 0).margin_left = 0
        for j in (0, 1):
            borders(t.cell(i, j), top=('B4BCC5', 1) if i == 0 else None, bottom=('B4BCC5', 1))
    # Test results
    x, CW = COLX[1], CWS[1]
    heading(s, x, GT, CW, 'Test results')
    textbox(s, x, GT + 0.45, CW, 0.5, [[(acc, {'size': BIG, 'bold': True}), (f'  accuracy', {})]],
            anchor=MSO_ANCHOR.BOTTOM)
    textbox(s, x, GT + 1.0, CW, 0.35, f'{correct} of 750 correct')
    t = table(s, 3, 2, x, GT + 1.5, [CW - 1.15, 1.15], [0.42] * 3)
    for i, (name, val) in enumerate([('Macro precision', p), ('Macro recall', r), ('Macro F1', f1)]):
        cell(t.cell(i, 0), name, align=PP_ALIGN.LEFT)
        cell(t.cell(i, 1), val, align=PP_ALIGN.RIGHT)
        t.cell(i, 0).margin_left = 0
        t.cell(i, 1).margin_right = 0
        for j in (0, 1):
            borders(t.cell(i, j), top=('B4BCC5', 1) if i == 0 else None, bottom=('B4BCC5', 1))
    # Confusion matrix
    x, CW = COLX[2], CWS[2]
    heading(s, x, GT, CW, 'Confusion matrix')
    first = CW - 2 * 1.22
    t = table(s, 3, 3, x, GT + 0.5, [first, 1.22, 1.22], [0.45, 0.6, 0.6])
    cell(t.cell(0, 0), '', align=PP_ALIGN.LEFT)
    t.cell(0, 0).margin_left = 0
    borders(t.cell(0, 0))
    for j, n in enumerate(('Cotton', 'Palmer'), 1):
        cell(t.cell(0, j), n, bold=True)
        borders(t.cell(0, j))
    for i, n in enumerate(('Cotton', 'Palmer'), 1):
        cell(t.cell(i, 0), n, bold=True, align=PP_ALIGN.LEFT)
        t.cell(i, 0).margin_left = 0
        borders(t.cell(i, 0))
        row = cm[i - 1]
        for j in (1, 2):
            share = row[j - 1] / sum(row)
            cell(t.cell(i, j), str(row[j - 1]), fill=rgb(lerp(HEAT_LO, HEAT_HI, share)),
                 bold=True, color=WHITE if share > 0.5 else BLACK)
            borders(t.cell(i, j), all_white=('FFFFFF', 3))
    textbox(s, x, GT + 2.25, CW, 0.7, ['Rows: true class', 'Columns: predicted'])


# ================= slides =================
# ---- dataset ----
s = new_slide('Dataset: 4,286 cotton and Palmer weed crops',
              'Individual plant crops (PNG, variable size) · identical splits for all four models')
# examples: 3 crops per class from different source images
heading(s, L, 1.95, 5, 'Examples')
IMG, IGAP, LABW = 1.15, 0.1, 1.1
for r, cls in enumerate(('cotton', 'palmer')):
    files = sorted((DS / cls).glob('*.png'))
    y = 2.45 + r * (IMG + 0.2)
    textbox(s, L, y, LABW, IMG, cls.capitalize(), bold=True, anchor=MSO_ANCHOR.MIDDLE)
    for k, idx in enumerate((0, len(files) // 3, 2 * len(files) // 3)):
        img = square_thumb(files[idx], TMP / f'{cls}_{k}.png')
        s.shapes.add_picture(str(img), Inches(L + LABW + k * (IMG + IGAP)), Inches(y), Inches(IMG), Inches(IMG))
EX_R = L + LABW + 3 * IMG + 2 * IGAP

# checks, under the examples
heading(s, L, 5.3, EX_R - L, 'Checks')
textbox(s, L, 5.8, EX_R - L, 1.2, ['No image in two splits', '(SHA-256 duplicate check)'])

# right side: two pie charts, then the split table
TX = EX_R + 0.6
PW = (R - TX - 0.4) / 2
PIE_COLORS = [('3E5C78', WHITE), ('A9C4BD', BLACK), ('D3DAE2', BLACK)]  # (fill, label color)


def pie(s, x, title, cats, vals, first_angle=0):
    heading(s, x, 1.95, PW, title)
    cd = CategoryChartData()
    cd.categories = cats
    cd.add_series(title, vals)
    ch = s.shapes.add_chart(XL_CHART_TYPE.PIE, Inches(x), Inches(2.35), Inches(PW), Inches(2.85), cd).chart
    ch.has_title = False
    ch.has_legend = False
    ch.font.size = Pt(BODY)
    # let the pie fill the chart frame
    plotArea = ch._chartSpace.find(qn('c:chart')).find(qn('c:plotArea'))
    layout = plotArea.find(qn('c:layout'))
    if layout is None:
        layout = etree.SubElement(plotArea, qn('c:layout'))
        plotArea.remove(layout)
        plotArea.insert(0, layout)
    ml = etree.SubElement(layout, qn('c:manualLayout'))
    for tag_, val in (('c:layoutTarget', 'inner'), ('c:xMode', 'edge'), ('c:yMode', 'edge'),
                      ('c:x', '0.02'), ('c:y', '0.02'), ('c:w', '0.96'), ('c:h', '0.96')):
        etree.SubElement(ml, qn(tag_)).set('val', val)
    pc = plotArea.find(qn('c:pieChart'))
    fsa = pc.find(qn('c:firstSliceAng'))
    if fsa is None:
        fsa = etree.SubElement(pc, qn('c:firstSliceAng'))
    fsa.set('val', str(first_angle))
    total = sum(vals)
    for i, pt in enumerate(ch.plots[0].series[0].points):
        fill, fg = PIE_COLORS[i]
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = rgb(fill)
        pt.format.line.color.rgb = WHITE
        pt.format.line.width = Pt(2)
        dl = pt.data_label
        dl.position = XL_LABEL_POSITION.INSIDE_END if vals[i] / total < 0.3 else XL_LABEL_POSITION.CENTER
        tf = dl.text_frame
        set_text(tf, [cats[i], f'{vals[i] / total:.1%}'], BODY, fg, False, PP_ALIGN.CENTER)


pie(s, TX, 'Class balance', ['Cotton', 'Palmer'], (1727, 2559))
pie(s, TX + PW + 0.4, 'Split sizes', ['Train', 'Val.', 'Test'], (2785, 751, 750), first_angle=153)

swidths = [1.35, 1.75, 1.05, 1.05, 1.0]
scale = (R - TX) / sum(swidths)
swidths = [w * scale for w in swidths]
srows = [('Split', 'Used for', 'Cotton', 'Palmer', 'Total'),
         ('Train', 'fitting', '1,127', '1,658', '2,785'),
         ('Val.', 'selection', '300', '451', '751'),
         ('Test', 'final results', '300', '450', '750'),
         ('All', '', '1,727', '2,559', '4,286')]
t = table(s, 5, 5, TX, 5.35, swidths, [0.37] * 5)
for i, row in enumerate(srows):
    for j, v in enumerate(row):
        cell(t.cell(i, j), v, bold=(i == 0 or i == 4), align=PP_ALIGN.LEFT if j < 2 else PP_ALIGN.RIGHT)
        if i in (0, 3):
            borders(t.cell(i, j), bottom=('000000', 1.25))
        else:
            borders(t.cell(i, j), bottom=('B4BCC5', 0.75) if i < 4 else None)
    t.cell(i, 0).margin_left = 0
    t.cell(i, 4).margin_right = 0

s = new_slide('Fine-tuned ResNet18',
              'Experiment 1 · ResNet18, end-to-end fine-tuning (deep_learning.py)')
resnet_diagram(s, frozen=False)
results_grid(s, [('Trained', 'all layers'), ('Params', '11.2M'), ('Optimizer', 'AdamW, lr 3e-4'),
                 ('Epochs', '30, batch 32'), ('Selected', 'epoch 3')],
             '99.73%', 748, '99.78%', '99.67%', '99.72%', [[298, 2], [0, 450]])

s = new_slide('Linear-probe ResNet18',
              'Experiment 2 · ResNet18, frozen backbone + trained linear head (linear_probe.py)')
resnet_diagram(s, frozen=True)
results_grid(s, [('Trained', 'FC head only'), ('Params', '1,026'), ('Optimizer', 'AdamW, lr 3e-4'),
                 ('Epochs', '30, batch 32'), ('Selected', 'epoch 28')],
             '99.47%', 746, '99.50%', '99.39%', '99.44%', [[297, 3], [1, 449]])

s = new_slide('Raw-pixel KNN',
              'Experiment 3 · K-nearest neighbors on raw pixels (knn.py)')
pixel_diagram(s, [['Resize', '64 × 64'], ['Flatten', '12,288-d'], ['Normalize', 'L2 norm']],
              ['KNN', 'cosine distance', 'K = 1'])
results_grid(s, [('Trained', 'nothing'), ('Features', '12,288 pixels'), ('Distance', 'cosine'),
                 ('Searched', 'K = 1 … 15'), ('Selected', 'K = 1')],
             '92.00%', 690, '91.44%', '92.83%', '91.83%', [[291, 9], [51, 399]])

s = new_slide('Raw-pixel logistic regression',
              'Experiment 4 · logistic regression on raw pixels (logistic_regression.py)')
pixel_diagram(s, [['Resize', '64 × 64'], ['Flatten', '12,288-d'], ['Z-score', 'train stats']],
              ['Logistic reg.', 'L2 penalty', 'C = 1e-5'])
results_grid(s, [('Trained', 'w, b (lbfgs)'), ('Features', '12,288 pixels'), ('Penalty', 'L2'),
                 ('Searched', 'C = 1e-6 … 1'), ('Selected', 'C = 1e-5')],
             '96.93%', 727, '96.55%', '97.17%', '96.83%', [[295, 5], [18, 432]])

# ---- summary ----
s = new_slide('Test results of all four models (750 images)',
              'FT = fine-tuned · LP = linear probe · KNN and log. reg. use raw pixels')
names = ['KNN', 'Log. reg.', 'ResNet FT', 'ResNet LP']
BEST = 3  # column index of ResNet FT
rows = [('Validation accuracy', ['87.88%', '97.60%', '100.00%', '99.60%']),
        ('Test accuracy', ['92.00%', '96.93%', '99.73%', '99.47%']),
        ('Macro precision', ['91.44%', '96.55%', '99.78%', '99.50%']),
        ('Macro recall', ['92.83%', '97.17%', '99.67%', '99.39%']),
        ('Macro F1', ['91.83%', '96.83%', '99.72%', '99.44%']),
        ('Correct', ['690', '727', '748', '746']),
        ('Incorrect', ['60', '23', '2', '4'])]
widths = [2.6] + [1.42] * 4
heading(s, L, 1.95, 7, 'All metrics')
t = table(s, len(rows) + 1, 5, L, 2.45, widths, [0.5] * (len(rows) + 1))
for j in range(5):
    cell(t.cell(0, j), 'Metric' if j == 0 else names[j - 1], bold=True,
         fill=HILITE if j == BEST else None, align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER)
    borders(t.cell(0, j), bottom=('000000', 1.25))
for i, (name, vals) in enumerate(rows, 1):
    cell(t.cell(i, 0), name, align=PP_ALIGN.LEFT)
    for j in range(1, 5):
        cell(t.cell(i, j), vals[j - 1], bold=j == BEST, fill=HILITE if j == BEST else None)
    last = i == len(rows)
    for j in range(5):
        borders(t.cell(i, j), bottom=('000000', 1.25) if last else ('B4BCC5', 0.75))
for i in range(len(rows) + 1):
    t.cell(i, 0).margin_left = 0

cx = L + sum(widths) + 0.5
cw = R - cx
heading(s, cx, 1.95, cw, 'Test errors (of 750)')
cd = CategoryChartData()
cd.categories = names
cd.add_series('Incorrect', (60, 23, 2, 4))
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(cx), Inches(2.45), Inches(cw), Inches(4.0), cd).chart
ch.has_title = False
ch.has_legend = False
ch.font.size = Pt(BODY)
ch.font.color.rgb = BLACK
ca = ch.category_axis
ca.reverse_order = True
ca.major_tick_mark = XL_TICK_MARK.NONE
ca.format.line.color.rgb = BORDER
ca.tick_labels.font.size = Pt(BODY)
ca.tick_labels.font.color.rgb = BLACK
va = ch.value_axis
va.minimum_scale, va.maximum_scale = 0, 75
va.has_major_gridlines = False
va.visible = False
plot = ch.plots[0]
plot.gap_width = 70
plot.has_data_labels = True
dl = plot.data_labels
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size = Pt(BODY)
dl.font.color.rgb = BLACK
ser = plot.series[0]
ser.format.fill.solid()
ser.format.fill.fore_color.rgb = BAR
ser.points[2].format.fill.solid()
ser.points[2].format.fill.fore_color.rgb = BAR_HI

prs.save(OUT)
print('saved', OUT)
