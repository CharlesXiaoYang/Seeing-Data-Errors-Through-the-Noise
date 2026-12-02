"""Build the midterm presentation from results/prelim.json."""
import json
import os

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "..", "Midterm_Presentation.pptx")
DATA = json.load(open(os.path.join(HERE, "results", "prelim.json")))
RES = DATA["results"]

# ---------- palette: amber = enforce the constraint, teal = soften it, gray = ignore it ----------
INK = "16212B"
TEXT = "1F2933"
MUTED = "5B6670"
CARD = "F3F5F7"
LINE = "D9DEE3"
WHITE = "FFFFFF"
BASE = "8A94A0"
BASE_LIGHT = "B9C1C9"
POSTH = "F2B45A"
POSTS = "0F766E"
PRE = "C2410C"
AUDIT = "6B21A8"
AMBER_TINT = "FDEBD3"
TEAL_TINT = "D3EEEA"
GRAY_TINT = "E4E8EC"
RED_TINT = "FBE0DC"
ON_DARK = "C9D2DA"
ACCENT_DARK = "F59E0B"

HEAD = "Cambria"
BODY = "Calibri"
METHOD_COLOR = {"baseline": BASE, "post_hard": POSTH, "post_soft": POSTS, "pre": PRE, "pre_audit": AUDIT}
METHOD_NAME = {"baseline": "Baseline", "post_hard": "Post-hard", "post_soft": "Post-soft",
               "pre": "Pre", "pre_audit": "Pre + Audit"}

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]


def rgb(h):
    return RGBColor.from_string(h)


# ---------- data helpers ----------

def get(exp="grid", **kw):
    for r in RES:
        if r["exp"] == exp and all(r[k] == v for k, v in kw.items()):
            return r
    raise KeyError(kw)


PS = sorted({r["p"] for r in RES if r["exp"] == "grid"})
EPS = sorted({r["eps"] for r in RES if r["exp"] == "grid"})
P_LABELS = [f"{int(round(p * 100))}%" for p in PS]


def curve(metric, method, **kw):
    return [get(p=p, **kw)[metric][method] for p in PS]


def decision(tv):
    enforce = min(tv["pre"], tv["post_hard"])
    opts = {"Enforce": enforce, "Soft": tv["post_soft"], "Ignore": tv["baseline"]}
    best = min(opts, key=opts.get)
    star = best == "Enforce" and tv["pre"] < 0.9 * tv["post_hard"]
    return best, star


# ---------- drawing helpers ----------

def new_slide(dark=False):
    s = prs.slides.add_slide(BLANK)
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = rgb(INK if dark else WHITE)
    return s


def _runs(p, content, size, color, bold=False, italic=False, font=BODY):
    if isinstance(content, str):
        content = [(content, {})]
    for text, opt in content:
        r = p.add_run()
        r.text = text
        f = r.font
        f.name = opt.get("font", font)
        f.size = Pt(opt.get("size", size))
        f.bold = opt.get("bold", bold)
        f.italic = opt.get("italic", italic)
        f.color.rgb = rgb(opt.get("color", color))


def _bullet(p, indent=0.22):
    pPr = p._p.get_or_add_pPr()
    pPr.set("marL", str(int(Inches(indent))))
    pPr.set("indent", str(-int(Inches(indent))))
    bu = etree.SubElement(pPr, qn("a:buChar"))
    bu.set("char", "•")


def text(slide, x, y, w, h, paras, size=16, color=TEXT, bold=False, italic=False, font=BODY,
         align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, space_after=6, bullets=False, margin=0.0,
         line_spacing=None, name=None):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = anchor
    for side in ("left", "right", "top", "bottom"):
        setattr(tf, f"margin_{side}", Inches(margin))
    if not isinstance(paras, list):
        paras = [paras]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space_after)
        if line_spacing:
            p.line_spacing = line_spacing
        _runs(p, para, size, color, bold, italic, font)
        if bullets:
            _bullet(p)
    return tb


def box(slide, x, y, w, h, fill, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08, line=None, name=None):
    shp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        shp.name = name
    shp.fill.solid()
    shp.fill.fore_color.rgb = rgb(fill)
    if line:
        shp.line.color.rgb = rgb(line)
        shp.line.width = Pt(1)
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        shp.adjustments[0] = radius
    shp.text_frame.text = ""
    return shp


def shape_text(shp, paras, size=14, color=WHITE, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
               margin=0.06):
    tf = shp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    for side in ("left", "right", "top", "bottom"):
        setattr(tf, f"margin_{side}", Inches(margin))
    if not isinstance(paras, list):
        paras = [paras]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        _runs(p, para, size, color, bold)


def chip(slide, x, y, w, h, label, fill, color=WHITE, size=14):
    shp = box(slide, x, y, w, h, fill, radius=0.5, name=f"chip {label}")
    shape_text(shp, label, size=size, color=color)
    return shp


def badge(slide, x, y, d, label, fill, color=WHITE, size=16):
    shp = box(slide, x, y, d, d, fill, shape=MSO_SHAPE.OVAL, name=f"badge {label}")
    shape_text(shp, label, size=size, color=color, margin=0)
    return shp


def title(slide, t, dark=False):
    text(slide, 0.6, 0.42, 12.1, 0.85, t, size=34, bold=True, font=HEAD,
         color=WHITE if dark else TEXT, anchor=MSO_ANCHOR.MIDDLE, name="Title")


def notes(slide, t):
    slide.notes_slide.notes_text_frame.text = t


def card(slide, x, y, w, h, heading, body, fill=CARD, head_color=TEXT, size=15, head_size=18, pad=0.22):
    box(slide, x, y, w, h, fill, name=f"card {heading}")
    text(slide, x + pad, y + pad * 0.9, w - 2 * pad, 0.45, heading, size=head_size, bold=True, color=head_color)
    text(slide, x + pad, y + pad * 0.9 + 0.5, w - 2 * pad, h - pad * 1.8 - 0.5, body, size=size, color=TEXT)


def table(slide, x, y, w, col_w, rows, row_h=0.5, size=14, header_fill=INK, header_color=WHITE,
          fills=None, bold_cols=(), align_center_cols=()):
    nr, nc = len(rows), len(rows[0])
    gt = slide.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(w), Inches(row_h * nr))
    tbl = gt.table
    tbl.first_row = True
    tbl.horz_banding = False
    for j, cw in enumerate(col_w):
        tbl.columns[j].width = Inches(cw)
    for i in range(nr):
        tbl.rows[i].height = Inches(row_h)
        for j in range(nc):
            c = tbl.cell(i, j)
            c.margin_left = c.margin_right = Inches(0.08)
            c.margin_top = c.margin_bottom = Inches(0.03)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            c.fill.solid()
            if i == 0:
                c.fill.fore_color.rgb = rgb(header_fill)
            else:
                f = fills[i][j] if fills and fills[i][j] else (WHITE if i % 2 else CARD)
                c.fill.fore_color.rgb = rgb(f)
            tf = c.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if j in align_center_cols else PP_ALIGN.LEFT
            val = rows[i][j]
            _runs(p, val, size, header_color if i == 0 else TEXT, bold=(i == 0 or j in bold_cols))
    return tbl


def style_chart(ch, y_title, legend=True, y_fmt="0.00"):
    ch.font.name = BODY
    ch.font.size = Pt(12)
    ch.font.color.rgb = rgb(MUTED)
    ch.has_title = False
    if legend:
        ch.has_legend = True
        ch.legend.position = XL_LEGEND_POSITION.BOTTOM
        ch.legend.include_in_layout = False
        ch.legend.font.size = Pt(12)
        ch.legend.font.color.rgb = rgb(TEXT)
    else:
        ch.has_legend = False
    va = ch.value_axis
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = rgb("E6E9ED")
    va.format.line.fill.background()
    va.minimum_scale = 0
    va.tick_labels.number_format = y_fmt
    va.tick_labels.number_format_is_linked = False
    va.tick_labels.font.size = Pt(12)
    va.has_title = True
    va.axis_title.text_frame.text = y_title
    r = va.axis_title.text_frame.paragraphs[0].runs[0]
    r.font.size = Pt(12)
    r.font.bold = False
    r.font.color.rgb = rgb(MUTED)
    ca = ch.category_axis
    ca.format.line.color.rgb = rgb(LINE)
    ca.tick_labels.font.size = Pt(12)
    ca.has_major_gridlines = False


def line_chart(slide, x, y, w, h, categories, series, y_title, x_title=None, legend=True, y_fmt="0.00",
               name=None):
    cd = CategoryChartData()
    cd.categories = categories
    for s in series:
        cd.add_series(s["name"], s["values"])
    gf = slide.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(x), Inches(y), Inches(w), Inches(h), cd)
    if name:
        gf.name = name
    ch = gf.chart
    style_chart(ch, y_title, legend, y_fmt)
    if x_title:
        ca = ch.category_axis
        ca.has_title = True
        ca.axis_title.text_frame.text = x_title
        r = ca.axis_title.text_frame.paragraphs[0].runs[0]
        r.font.size = Pt(12)
        r.font.bold = False
        r.font.color.rgb = rgb(MUTED)
    for ser, s in zip(ch.plots[0].series, series):
        ser.smooth = False
        ln = ser.format.line
        ln.color.rgb = rgb(s["color"])
        ln.width = Pt(s.get("width", 2.5))
        if s.get("dash"):
            ln.dash_style = MSO_LINE_DASH_STYLE.DASH
        ser.marker.style = XL_MARKER_STYLE.CIRCLE
        ser.marker.size = 7
        ser.marker.format.fill.solid()
        ser.marker.format.fill.fore_color.rgb = rgb(s["color"])
        ser.marker.format.line.color.rgb = rgb(s["color"])
    return ch


def method_series(metric, methods, **kw):
    return [{"name": METHOD_NAME[m], "values": curve(metric, m, **kw), "color": METHOD_COLOR[m]} for m in methods]


# =====================================================================
# 1. Title
# =====================================================================
s = new_slide(dark=True)
text(s, 0.8, 1.2, 11.5, 0.5, "CAS 764  ·  Midterm Project Status Report", size=18, color=ACCENT_DARK, bold=True)
text(s, 0.8, 1.85, 12.0, 1.1, "Constraints Before or After the Noise?", size=44, bold=True, font=HEAD,
     color=WHITE, name="Title")
text(s, 0.8, 3.15, 11.0, 1.0,
     "Using integrity constraints in locally differentially private data collection over dirty data",
     size=24, color=ON_DARK)
text(s, 0.8, 4.45, 6, 0.5, "Yang Xiao", size=20, color=WHITE, bold=True)
cx = 0.8
for label, fill, color, w in [("Ignore Σ", BASE, WHITE, 1.55), ("Enforce Σ", PRE, WHITE, 1.75),
                              ("Soften Σ", POSTS, WHITE, 1.6), ("Audit dirtiness", AUDIT, WHITE, 2.2)]:
    chip(s, cx, 5.85, w, 0.5, label, fill, color, size=15)
    cx += w + 0.25
notes(s, "Hi everyone. My project asks a data-management question about private data collection: "
         "when the data comes with integrity constraints such as functional dependencies, should the constraint "
         "be used before the privacy noise is added, after it, or not at all, given that real data is dirty "
         "and violates those constraints. The four chips at the bottom are the four options I compare: ignore, "
         "enforce, soften, and audit.")

# =====================================================================
# 2. Motivation
# =====================================================================
s = new_slide()
title(s, "Private data collection meets dirty data")
bw, gap, bx, by, bh = 2.3, 0.9, 0.7, 2.05, 1.25
steps = [("Users", "each holds a tuple\n(zip, city)"), ("Perturb locally", "ε-LDP randomizer\non the device"),
         ("Collector", "sees only noisy\nreports"), ("Statistics", "COUNT · GROUP BY\n· data quality")]
for i, (h_, b_) in enumerate(steps):
    x = bx + i * (bw + gap)
    shp = box(s, x, by, bw, bh, CARD, name=f"pipeline {h_}")
    shape_text(shp, [[(h_, {"bold": True, "size": 17, "color": TEXT})],
                     [(b_, {"bold": False, "size": 13, "color": MUTED})]], margin=0.1)
    if i < 3:
        ax = x + bw + 0.12
        arr = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(ax), Inches(by + bh / 2 - 0.17),
                                 Inches(gap - 0.24), Inches(0.34))
        arr.fill.solid()
        arr.fill.fore_color.rgb = rgb(BASE_LIGHT)
        arr.line.fill.background()
        arr.shadow.inherit = False
chip(s, bx + bw + 0.02, 1.5, gap - 0.04, 0.42, "Σ ?", PRE, size=14)
chip(s, bx + 3 * bw + 2 * gap + 0.02, 1.5, gap - 0.04, 0.42, "Σ ?", POSTS, size=14)
text(s, 0.7, 3.38, 11.9, 0.4,
     [[("Σ ", {"bold": True}), ("= a functional dependency such as zip → city. It can be applied ", {}),
       ("before the noise", {"bold": True, "color": PRE}), (" (user side) or ", {}),
       ("after the noise", {"bold": True, "color": POSTS}), (" (collector side).", {})]],
     size=15, color=MUTED)
cw = 3.8
for i, (h_, b_) in enumerate([
    ("LDP is deployed", "Google (RAPPOR), Apple and Microsoft collect telemetry this way. The collector is "
                        "untrusted and never sees raw values."),
    ("Data has constraints", "Schemas carry functional dependencies: zip → city, "
                             "education → education-num, product → category."),
    ("Data is dirty", "Typos, stale lookup tables and entry errors violate those constraints "
                      "in some fraction of the rows."),
]):
    card(s, 0.6 + i * (cw + 0.35), 3.95, cw, 1.95, h_, b_, size=15)
shp = box(s, 0.6, 6.15, 12.1, 0.62, AMBER_TINT, name="pivot callout")
shape_text(shp, [[("Since the proposal: ", {"bold": True, "color": PRE}),
                  ("moved from where to add noise when training models to where to use integrity constraints "
                   "when collecting data.", {"bold": False, "color": TEXT})]],
           size=15, align=PP_ALIGN.LEFT, margin=0.2)
notes(s, "Local differential privacy is the standard for collecting data from people who do not trust the "
         "collector: each device randomizes its own record, so the server only ever sees noisy reports. "
         "At the same time, real tables carry integrity constraints like zip determines city, and real tables "
         "are dirty, so these constraints are violated. The pipeline shows the two places a constraint could be "
         "used: on the device before the noise, or at the collector after it. "
         "Following the feedback on my proposal, I moved the project from model training to this data-collection "
         "question; the 'where do we spend effort' framing carries over.")

# =====================================================================
# 3. Technical problem
# =====================================================================
s = new_slide()
title(s, "Where should integrity constraints enter LDP?")
blocks = [
    ("Given", PRE, "n users, each holding a tuple over schema R; a public set of functional dependencies Σ "
                   "(e.g. X → Y); a privacy budget ε."),
    ("Unknown", MUTED, "The data violates Σ at some rate p, with an unknown error structure."),
    ("Goal", POSTS, "Under ε-LDP, estimate the joint distribution P(X, Y), which answers every COUNT / GROUP BY "
                    "over X and Y, and estimate the violation rate p."),
    ("Question", TEXT, "Use Σ before the perturbation, after it, both, or not at all? "
                       "Which choice wins, and when?"),
]
yy = 1.6
for lab, col, body in blocks:
    text(s, 0.6, yy, 1.5, 0.4, lab, size=17, bold=True, color=col)
    text(s, 2.15, yy, 5.45, 1.2, body, size=16)
    yy += 1.27
text(s, 8.1, 1.6, 4.6, 0.4, "Toy example  ·  Σ: FSA → city", size=15, bold=True, color=MUTED)
rows = [["FSA", "City", "Issue"],
        ["L8S", "Hamilton", ""],
        ["L8S", "Hamilton", ""],
        ["M5V", "Toronto", ""],
        ["L8S", "Toronto", "stale lookup"],
        ["M5V", "Toront", "typo"]]
fills = [None, [None] * 3, [None] * 3, [None] * 3, [RED_TINT] * 3, [RED_TINT] * 3]
table(s, 8.1, 2.1, 4.6, [1.0, 1.6, 2.0], rows, row_h=0.5, size=15, fills=fills)
text(s, 8.1, 5.25, 4.6, 1.3, "Rows in red violate Σ. The collector never sees this table, only randomized "
                             "reports of each row, so it cannot point at the bad rows.",
     size=14, color=MUTED, italic=True)
notes(s, "Formally: n users, each with a tuple; a public set of functional dependencies; a privacy budget epsilon. "
         "What we do not know is how dirty the data is. The goal is the joint distribution of X and Y, because "
         "that single object answers every counting and group-by query over those attributes, plus the "
         "violation rate as a data-quality measure. The question is where Sigma should be used. "
         "The toy table uses Canadian postal prefixes: two rows violate FSA to city, one from a stale lookup, "
         "one from a typo. Under LDP the collector only sees randomized reports of these rows.")

# =====================================================================
# 4. Why hard
# =====================================================================
s = new_slide()
title(s, "Why is this hard?")
challenges = [
    ("The collector is blind", "It never sees a raw tuple, so it cannot detect or repair individual violations. "
                               "Constraint-based cleaning such as HoloClean assumes access to the raw data."),
    ("Noise grows with the domain", "GRR per-cell variance ∝ (e^ε + k − 2) / (e^ε − 1)². A tuple over X × Y has "
                                    "kx·ky cells, and Σ says most of them should be empty."),
    ("Constraints are only mostly true", "Enforcing Σ at the source erases real violations for good and hides "
                                         "how dirty the data is. Enforcing it later helps only if violations "
                                         "stand out from the noise."),
    ("No single winner", "The bias–variance balance shifts with ε, n, domain sizes, dirtiness p and error "
                         "structure, and p itself has to be estimated privately."),
]
for i, (h_, b_) in enumerate(challenges):
    x = 0.6 + (i % 2) * 6.25
    y = 1.6 + (i // 2) * 2.62
    box(s, x, y, 5.9, 2.4, CARD, name=f"challenge {i + 1}")
    badge(s, x + 0.25, y + 0.25, 0.55, str(i + 1), PRE if i == 2 else INK)
    text(s, x + 0.98, y + 0.27, 4.7, 0.5, h_, size=20, bold=True, anchor=MSO_ANCHOR.MIDDLE)
    text(s, x + 0.98, y + 0.9, 4.7, 1.4, b_, size=16)
notes(s, "Four challenges. One: the collector is blind, so classic cleaning, which looks at rows, does not apply. "
         "Two: LDP noise grows with the size of the domain, and a multi-attribute tuple has a huge domain, most of "
         "which the constraint rules out, so constraints look like free accuracy. Three, the catch: constraints "
         "are only mostly true. If you enforce them on the device, real violations are gone forever and you can no "
         "longer tell how dirty the data is. If you enforce them later, you can only keep violations that are "
         "bigger than the noise. Four: so there is no single winner; it depends on epsilon, n, domain size, "
         "dirtiness and error structure, and dirtiness is itself unknown.")

# =====================================================================
# 5. Related work
# =====================================================================
s = new_slide()
title(s, "Related work and the gap")
rows = [
    ["Area", "Representative work", "What is missing for this problem"],
    ["LDP frequency and multi-dimensional estimation", "RAPPOR [1], Wang et al. [2], CALM [3], HIO [4], "
                                                       "Arcolezi et al. [5]", "Assume every cell of the domain "
                                                                              "is possible; no constraints"],
    ["Consistency post-processing and workload adaptivity", "Hay et al. [6], Wang et al. [7], McKenna et al. [8]",
     "Generic consistency (non-negative, sums to one), not integrity constraints"],
    ["Differential privacy meets data quality", "PrivateClean [9], Kamino [10], DP inconsistency measures [11]",
     "Central model: a trusted curator sees the raw data"],
    ["Constraint-based data cleaning", "HoloClean [12], BART error generation [13]", "No privacy"],
]
table(s, 0.6, 1.6, 12.1, [3.6, 4.4, 4.1], rows, row_h=0.86, size=15, bold_cols=(0,))
shp = box(s, 0.6, 6.15, 12.1, 0.62, TEAL_TINT, name="gap callout")
shape_text(shp, [[("Gap: ", {"bold": True, "color": POSTS}),
                  ("no systematic study of where to use integrity constraints under LDP when the data "
                   "violates them.", {"bold": False, "color": TEXT})]], size=16, align=PP_ALIGN.LEFT, margin=0.2)
notes(s, "Four bodies of work. LDP estimation, including multi-dimensional methods like CALM and HIO, treats every "
         "combination of values as possible. LDP post-processing enforces generic consistency, non-negativity and "
         "summing to one, but not schema constraints. The work that does combine privacy with data quality, "
         "PrivateClean and Kamino, is in the central model where a trusted curator holds the raw data. "
         "And data-cleaning systems like HoloClean have no privacy. So the gap is the intersection: integrity "
         "constraints under local DP with dirty data.")

# =====================================================================
# 6. Design space
# =====================================================================
s = new_slide()
title(s, "Design space: how to use the constraint Σ")
cols = [(0.6, 3.3, "Σ unused"), (4.05, 4.25, "After the noise  ·  collector side"),
        (8.45, 4.25, "Before the noise  ·  user side")]
for x, w, lab in cols:
    text(s, x, 1.55, w, 0.4, lab, size=15, bold=True, color=MUTED)
methods = [
    (0.6, 2.05, 3.3, 2.35, "baseline", "Perturb (x, y) jointly. Collector applies generic consistency "
                                       "(projection onto the simplex, Norm-Sub)."),
    (4.05, 2.05, 4.25, 2.0, "post_hard", "Same reports as Baseline. Project onto the cells allowed by Σ: "
                                         "every violating cell is set to zero."),
    (4.05, 4.25, 4.25, 2.0, "post_soft", "Same reports. Keep a violating cell only if its estimate exceeds 3σ, "
                                         "i.e. the violation is statistically visible."),
    (8.45, 2.05, 4.25, 2.0, "pre", "Encode x only; y = f(x). The domain shrinks from kx·ky to kx cells. "
                                   "Violations are erased on the device."),
    (8.45, 4.25, 4.25, 2.0, "pre_audit", "10% of users send one randomized-response bit: \"does my tuple "
                                         "violate Σ?\" The rest run Pre."),
]
for x, y, w, h, m, body in methods:
    box(s, x, y, w, h, CARD, name=f"method {m}")
    chip(s, x + 0.2, y + 0.2, 1.75 if m != "pre_audit" else 1.95, 0.42, METHOD_NAME[m], METHOD_COLOR[m], size=14)
    text(s, x + 0.22, y + 0.78, w - 0.44, h - 0.9, body, size=15)
box(s, 0.6, 4.6, 3.3, 1.65, GRAY_TINT, name="note same eps")
text(s, 0.82, 4.75, 2.9, 1.4, "All five methods satisfy ε-LDP at the same ε. Post-hard and Post-soft reuse "
                              "Baseline's reports, so their gains cost no privacy.", size=14, color=TEXT,
     italic=True)
text(s, 0.6, 6.45, 12.1, 0.4, "Colors used throughout: gray = ignore Σ, amber/red = enforce Σ, teal = soften Σ, "
                              "purple = audit.", size=13, color=MUTED)
notes(s, "Here is the design space. Baseline ignores the constraint: perturb the pair jointly and apply the "
         "standard Norm-Sub consistency step. On the collector side, Post-hard takes the very same reports and "
         "projects onto cells allowed by Sigma; Post-soft keeps a violating cell only if it is three standard "
         "deviations above zero. Because both are post-processing, they cost no privacy. On the user side, Pre "
         "encodes only x, so the domain shrinks by a factor of ky, but violations are erased on the device. "
         "Pre plus Audit is my addition: ten percent of users answer one randomized-response bit, 'does my tuple "
         "violate Sigma', so the collector can still measure dirtiness.")

# =====================================================================
# 7. Why these techniques
# =====================================================================
s = new_slide()
title(s, "Why these techniques?")
rows7 = [
    ("ε-LDP", PRE, "The collector is untrusted; this is the model used by deployed systems [1]."),
    ("GRR / OUE oracles", INK, "Unbiased with closed-form variance, which powers the 3σ test. Each is optimal in "
                               "its regime; pick GRR when k < 3e^ε + 2 [2]."),
    ("Functional deps", INK, "The most common integrity constraint in data cleaning. Schema-level, so plausibly "
                             "public at no privacy cost."),
    ("Simplex projection", POSTS, "Norm-Sub is the strongest LDP consistency step [7]. Restricting it to "
                                  "the cells allowed by Σ is the natural extension, and free by post-processing."),
    ("Randomized response", AUDIT, "A binary domain gives the lowest LDP variance, so measuring dirtiness costs "
                                   "only a small slice of users."),
    ("NumPy simulator", BASE, "Aggregated-count simulation is exact for GRR/OUE and runs 10⁶ users in under a "
                              "second per trial on a laptop."),
]
for i, (lab, col, body) in enumerate(rows7):
    y = 1.6 + i * 0.84
    chip(s, 0.6, y + 0.08, 3.0, 0.5, lab, col, size=15)
    text(s, 3.9, y, 8.8, 0.72, body, size=16, anchor=MSO_ANCHOR.MIDDLE)
notes(s, "Why these choices. Local DP because the collector is untrusted. GRR and OUE because they are unbiased, "
         "have closed-form variance, which I need for the three-sigma test, and between them they are optimal "
         "across domain sizes. Functional dependencies because they are the workhorse of data cleaning and live in "
         "the schema, so using them costs no privacy. Simplex projection because it is the best known LDP "
         "consistency step, and restricting it to allowed cells is a natural generalization. Randomized response "
         "for the audit because a single bit is the cheapest thing to collect under LDP. And a NumPy simulator "
         "because aggregated-count simulation is exact and fast.")

# =====================================================================
# 8. Contributions
# =====================================================================
s = new_slide()
title(s, "Expected contributions and benefits")
contribs = [
    ("A data-quality view of LDP", "Frame constraint placement as a bias–variance trade-off governed by "
                                   "dirtiness and error structure, not only by ε."),
    ("Constraint-aware mechanisms", "Free collector-side projection (hard and soft) and Pre + Audit, which "
                                    "measures dirtiness with 10% of users. Next: adaptive placement."),
    ("An empirical decision map", "When to enforce, soften or ignore Σ across ε, n, p and error type, "
                                  "validated on real data."),
]
for i, (h_, b_) in enumerate(contribs):
    x = 0.6 + i * 4.15
    box(s, x, 1.6, 3.8, 2.75, CARD, name=f"contribution {i + 1}")
    badge(s, x + 0.25, 1.82, 0.55, str(i + 1), INK)
    text(s, x + 0.25, 2.5, 3.3, 0.45, h_, size=18, bold=True)
    text(s, x + 0.25, 3.0, 3.3, 1.3, b_, size=15)
for i, (h_, col, tint, b_) in enumerate([
    ("Scientific benefit", POSTS, TEAL_TINT,
     "Connects integrity constraints and error models from data cleaning with LDP estimation, and shows when "
     "user-side domain reduction is redundant."),
    ("Practical benefit", PRE, AMBER_TINT,
     "A decision rule for collectors of telemetry, census and survey data, plus privacy-preserving data-quality "
     "auditing."),
]):
    x = 0.6 + i * 6.25
    box(s, x, 4.65, 5.9, 1.85, tint, name=h_)
    text(s, x + 0.25, 4.85, 5.4, 0.45, h_, size=18, bold=True, color=col)
    text(s, x + 0.25, 5.35, 5.4, 1.3, b_, size=15)
notes(s, "Three expected contributions. First, a data-quality view: the right placement depends on how dirty the "
         "data is and what kind of errors it has, not just on epsilon. Second, mechanisms: the free collector-side "
         "projections and the Pre plus Audit protocol, and as the next step an adaptive scheme that audits first and "
         "then picks the placement. Third, an empirical decision map. Scientifically, this ties data-cleaning concepts "
         "to LDP estimation; practically, it gives collectors a rule of thumb and a way to audit data quality "
         "without seeing the data.")

# =====================================================================
# 9. Datasets
# =====================================================================
s = new_slide()
title(s, "Datasets")
ds = [
    ("Synthetic", "In preliminary results", POSTS,
     [("What: ", "FD X → Y with kx = 50, ky = 10 (500 cells); Zipf(1.1) on X; up to 10⁶ users."),
      ("Dirt: ", "violation rate p from 0 to 30%; random or systematic errors."),
      ("Why: ", "full control and ground truth; scales to large n.")]),
    ("UCI Adult", "Next", BASE,
     [("What: ", "48,842 census records, real skew."),
      ("Constraints: ", "exact FD education → education-num; candidate near-FDs such as relationship → sex."),
      ("Why: ", "real distributions and naturally occurring violations; can be resampled to larger n.")]),
    ("Tax", "Next", BASE,
     [("What: ", "synthetic tax-record benchmark from the cleaning literature [14]; generator scales to 10⁶ rows."),
      ("Constraints: ", "zip → city, zip → state and more."),
      ("Why: ", "standard benchmark with several FDs; errors injected with BART [13].")]),
]
STATS = {"Synthetic": ("10⁶", "users, 500-cell domain"), "UCI Adult": ("48,842", "real census records"),
         "Tax": ("10⁶", "rows from the generator")}
for i, (name, status, col, lines) in enumerate(ds):
    x = 0.6 + i * 4.15
    box(s, x, 1.6, 3.8, 5.1, CARD, name=f"dataset {name}")
    big, small = STATS[name]
    text(s, x + 0.25, 5.45, 3.3, 0.7, big, size=34, bold=True, font=HEAD, color=col if col != BASE else TEXT)
    text(s, x + 0.25, 6.12, 3.3, 0.4, small, size=13, color=MUTED)
    text(s, x + 0.25, 1.8, 3.3, 0.5, name, size=22, bold=True, font=HEAD)
    chip(s, x + 0.25, 2.4, 2.4 if status != "Next" else 0.9, 0.38, status, col, size=13)
    text(s, x + 0.25, 3.0, 3.3, 3.6, [[(a, {"bold": True}), (b, {})] for a, b in lines], size=15, space_after=10)
notes(s, "Three datasets. The synthetic generator is the workhorse: one functional dependency with 50 values of X "
         "and 10 of Y, a skewed distribution, up to a million users, and two error models. Random errors are like "
         "typos; systematic errors always produce the same wrong value, like a stale lookup table. "
         "Next I will move to UCI Adult, which has an exact FD between education and education-num and near-FDs with "
         "natural violations, and the Tax benchmark from the cleaning literature, where I can inject errors with BART. "
         "This covers synthetic versus real and large scale.")

# =====================================================================
# 10. Setup and metrics
# =====================================================================
s = new_slide()
title(s, "Experimental setup and metrics")
rows10 = [["Parameter", "Values"],
          ["Domain", "kx = 50, ky = 10 (500 cells), Zipf(1.1) on X"],
          ["Users n", "10⁴, 10⁵, 10⁶"],
          ["Privacy ε", "0.5, 1, 2, 4"],
          ["Dirtiness p", "0, 1, 2, 5, 10, 15, 20, 30%"],
          ["Error type", "random / systematic (fixed wrong y per x)"],
          ["Repetitions", "100 (n ≤ 10⁵), 30 (n = 10⁶)"],
          ["Post-soft, audit", "z = 3; 10% of users audit"],
          ["System", "Python 3.12 + NumPy, laptop"]]
table(s, 0.6, 1.6, 6.3, [1.9, 4.4], rows10, row_h=0.54, size=14, bold_cols=(0,))
box(s, 7.2, 1.6, 5.5, 2.15, TEAL_TINT, name="metric TV")
text(s, 7.45, 1.75, 5.0, 0.45, "TV distance to the true joint distribution", size=17, bold=True, color=POSTS)
text(s, 7.45, 2.25, 5.0, 1.45, "Equals the worst-case error of any counting query over (X, Y) as a fraction of n, "
                               "so one number covers every COUNT / GROUP BY.", size=15)
box(s, 7.2, 3.95, 5.5, 1.45, GRAY_TINT, name="metric violation")
text(s, 7.45, 4.1, 5.0, 0.45, "Violation-rate error |p̂ − p|", size=17, bold=True, color=AUDIT)
text(s, 7.45, 4.6, 5.0, 0.75, "Can the collector still tell how dirty its data is?", size=15)
box(s, 7.2, 5.6, 5.5, 1.24, CARD, name="metric planned")
text(s, 7.45, 5.72, 5.0, 1.05, [[("Planned: ", {"bold": True}),
                                 ("range and marginal query error, error against the clean distribution, "
                                  "bits per user, runtime.", {})]], size=15)
notes(s, "The setup: the grid on the left, 192 configurations, with 100 repetitions per point at up to 100 thousand "
         "users and 30 at a million. Two metrics. Total variation distance between estimated and true joint "
         "distributions; I chose it because it equals the worst-case error over all counting queries, so it is a "
         "query-agnostic utility measure. And the error in the estimated violation rate, which asks whether the "
         "collector can still measure data quality. Query-workload error and error with respect to the clean data "
         "come next.")

# =====================================================================
# 11. List of experiments
# =====================================================================
s = new_slide()
title(s, "List of experiments")
exps = [
    ("E1", "How does dirtiness p change the best placement? Random vs. systematic errors", True),
    ("E2", "How do the privacy regime (ε) and population size (n) move the frontier?", True),
    ("E3", "When does user-side domain reduction beat collector-side projection?", True),
    ("E4", "Can the collector still measure dirtiness under LDP?", True),
    ("E5", "Larger domains; multiple and chained FDs", False),
    ("E6", "Errors in the determinant X; error against the clean distribution", False),
    ("E7", "Real data: Adult and Tax with BART-injected errors", False),
    ("E8", "Adaptive placement: audit first, then choose the method", False),
]
rows11 = [["ID", "Question", "Status"]] + [[e, q, "Preliminary results" if d else "Planned"] for e, q, d in exps]
fills11 = [None] + [[None, None, TEAL_TINT if d else GRAY_TINT] for _, _, d in exps]
table(s, 0.6, 1.6, 12.1, [0.8, 8.9, 2.4], rows11, row_h=0.56, size=15, fills=fills11, bold_cols=(0,))
notes(s, "Eight experiments. The first four already have preliminary results, which I will show next: the effect "
         "of dirtiness, the effect of epsilon and n, when user-side domain reduction helps, and whether dirtiness can "
         "be measured. The remaining four are for the final report: bigger domains and multiple FDs, errors in the "
         "left-hand side of the FD with the clean distribution as the target, real data, and an adaptive protocol.")

# =====================================================================
# 12. Result 1: random errors
# =====================================================================
s = new_slide()
title(s, "Random errors: signal strength decides")
four = ["baseline", "post_hard", "post_soft", "pre"]
weak = dict(err="random", eps=1, n=10**5)
strong = dict(err="random", eps=4, n=10**6)
text(s, 0.6, 1.5, 5.9, 0.4, "Weak signal  ·  ε = 1, n = 10⁵", size=16, bold=True)
text(s, 6.85, 1.5, 5.9, 0.4, "Strong signal  ·  ε = 4, n = 10⁶", size=16, bold=True)
line_chart(s, 0.5, 1.9, 6.1, 4.0, P_LABELS, method_series("tv_mean", four, **weak),
           "TV distance (lower is better)", "dirtiness p", name="chart weak")
line_chart(s, 6.75, 1.9, 6.1, 4.0, P_LABELS, method_series("tv_mean", four, **strong),
           "TV distance (lower is better)", "dirtiness p", name="chart strong")
w30 = get(p=0.3, **weak)["tv_mean"]
cross = next(p for p in PS if decision(get(p=p, **strong)["tv_mean"])[0] == "Ignore")
text(s, 0.6, 6.05, 5.9, 0.9, f"Noise dominates: enforcing Σ still wins at p = 30% "
                             f"(TV {min(w30['post_hard'], w30['post_soft']):.2f} vs. Baseline "
                             f"{w30['baseline']:.2f}). Pre ≈ Post-hard.", size=15, color=MUTED)
text(s, 6.85, 6.05, 5.9, 0.9, f"Bias dominates: enforcing Σ costs about p in TV, so ignoring Σ wins from "
                              f"p ≥ {int(cross * 100)}%. (Post-hard lies under Pre.)", size=15, color=MUTED)
notes(s, "First result, random errors. On the left, weak signal: epsilon one, 100 thousand users. Noise dominates, "
         "so throwing away impossible cells is worth more than keeping the violations; enforcing the constraint wins "
         "even at 30 percent dirtiness. Notice that Pre and Post-hard lie on top of each other; I will explain why in "
         "a moment. On the right, strong signal: epsilon four, a million users. Now the noise is small and the bias "
         "of enforcing, which is roughly p, dominates, so ignoring the constraint wins once p reaches a few percent. "
         "Same constraint, same data quality, opposite answers.")

# =====================================================================
# 13. Result 2: systematic errors
# =====================================================================
s = new_slide()
title(s, "Systematic errors: Post-soft keeps what matters")
sysc = dict(err="systematic", eps=2, n=10**5)
text(s, 0.6, 1.5, 7.4, 0.4, "Systematic errors  ·  ε = 2, n = 10⁵", size=16, bold=True)
line_chart(s, 0.5, 1.9, 7.6, 4.9, P_LABELS, method_series("tv_mean", four, **sysc),
           "TV distance (lower is better)", "dirtiness p", name="chart systematic")
t20 = get(p=0.2, **sysc)["tv_mean"]
gain_pre = 1 - t20["post_soft"] / t20["pre"]
gain_base = 1 - t20["post_soft"] / t20["baseline"]
for i, (val, lab) in enumerate([(gain_pre, "lower error than Pre at p = 20%"),
                                (gain_base, "lower error than Baseline at p = 20%")]):
    y = 1.75 + i * 1.65
    text(s, 8.5, y, 4.2, 0.9, f"−{val * 100:.0f}%", size=54, bold=True, color=POSTS, font=HEAD)
    text(s, 8.5, y + 0.95, 4.2, 0.5, lab, size=15, color=MUTED)
box(s, 8.5, 5.15, 4.2, 1.3, TEAL_TINT, name="why systematic")
text(s, 8.7, 5.25, 3.8, 1.15, "Systematic errors pile up in a few cells, so they pass the 3σ test. Random errors "
                              "are spread thin and stay buried in the noise.", size=15)
notes(s, "Second result: systematic errors, the kind a stale lookup table produces. Here every dirty record of a given "
         "x gets the same wrong y, so the violations concentrate in a few cells. Those cells rise above three sigma, "
         "Post-soft keeps them, and it beats both enforcing and ignoring by a wide margin. With random errors the "
         "same violation mass is spread across hundreds of cells and never clears the threshold. So the error "
         "structure, a data-quality property, changes which placement is best.")

# =====================================================================
# 14. Result 3: decision map
# =====================================================================
s = new_slide()
title(s, "Decision map: enforce, soften or ignore Σ")
cat_fill = {"Enforce": AMBER_TINT, "Soft": TEAL_TINT, "Ignore": GRAY_TINT}
for k, err in enumerate(["random", "systematic"]):
    x = 0.6 + k * 6.25
    text(s, x, 1.5, 5.9, 0.4, f"{err.capitalize()} errors  ·  n = 10⁵", size=16, bold=True)
    rows14 = [["ε  \\  p"] + P_LABELS]
    fills14 = [None]
    for e in EPS:
        row, frow = [f"{e:g}"], [CARD]
        for p in PS:
            best, star = decision(get(p=p, eps=e, err=err, n=10**5)["tv_mean"])
            row.append(best + ("*" if star else ""))
            frow.append(cat_fill[best])
        rows14.append(row)
        fills14.append(frow)
    tbl = table(s, x, 1.95, 5.9, [0.7] + [0.65] * 8, rows14, row_h=0.62, size=11, fills=fills14, bold_cols=(0,),
                align_center_cols=tuple(range(9)))
    for row in tbl.rows:
        for c in row.cells:
            c.margin_left = c.margin_right = Inches(0.02)
for cx, lab, fill, desc, dw in [(0.6, "Enforce", AMBER_TINT, "best of Pre / Post-hard", 2.4),
                                (4.3, "Soft", TEAL_TINT, "Post-soft", 1.3),
                                (7.0, "Ignore", GRAY_TINT, "Baseline", 1.3)]:
    chip(s, cx, 5.25, 1.2, 0.4, lab, fill, color=TEXT, size=13)
    text(s, cx + 1.3, 5.25, dw, 0.4, desc, size=14, color=MUTED, anchor=MSO_ANCHOR.MIDDLE)
text(s, 9.6, 5.25, 3.1, 0.4, "*  Pre beats Post-hard by > 10%", size=14, color=MUTED, anchor=MSO_ANCHOR.MIDDLE)
box(s, 0.6, 5.95, 12.1, 0.85, CARD, name="map takeaway")
text(s, 0.85, 6.03, 11.6, 0.7, [[("More signal (ε, n) or more dirt (p) → trust Σ less. ", {"bold": True}),
                                 ("At n = 10⁶ the frontier moves toward lower p. Systematic errors favour softening; "
                                  "random errors at high signal favour ignoring Σ.", {})]], size=15,
     anchor=MSO_ANCHOR.MIDDLE)
notes(s, "Putting it together as a decision map at 100 thousand users. Each cell is the best family for that epsilon "
         "and dirtiness. Amber means enforce, teal soften, gray ignore. The frontier runs diagonally: the more signal "
         "you have, or the dirtier the data, the less you should trust the constraint. For systematic errors the "
         "answer flips to Post-soft already at modest dirtiness; for random errors at high epsilon it flips to "
         "ignoring the constraint. The star marks where user-side Pre is clearly better than Post-hard, which "
         "only happens at epsilon four.")

# =====================================================================
# 15. Result 4: domain reduction and auditing
# =====================================================================
s = new_slide()
title(s, "When Pre pays off, and measuring dirtiness")
sweep = sorted([r for r in RES if r["exp"] == "eps_sweep"], key=lambda r: r["eps"])
ratios = [r["tv_mean"]["post_hard"] / r["tv_mean"]["pre"] for r in sweep]
text(s, 0.6, 1.5, 5.9, 0.4, "Post-hard error ÷ Pre error  ·  clean data, n = 10⁵", size=16, bold=True)
cd = CategoryChartData()
cd.categories = [f"{r['eps']:g}" for r in sweep]
cd.add_series("ratio", ratios)
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.5), Inches(1.9), Inches(6.1), Inches(3.7), cd)
gf.name = "chart ratio"
ch = gf.chart
style_chart(ch, "error ratio", legend=False, y_fmt="0.0")
ch.category_axis.has_title = True
ch.category_axis.axis_title.text_frame.text = "privacy budget ε"
rr = ch.category_axis.axis_title.text_frame.paragraphs[0].runs[0]
rr.font.size = Pt(12)
rr.font.bold = False
rr.font.color.rgb = rgb(MUTED)
plot = ch.plots[0]
plot.gap_width = 60
plot.has_data_labels = True
dl = plot.data_labels
dl.number_format = '0.0"×"'
dl.number_format_is_linked = False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size = Pt(11)
dl.font.color.rgb = rgb(TEXT)
for i, r in enumerate(ratios):
    pt = plot.series[0].points[i]
    pt.format.fill.solid()
    pt.format.fill.fore_color.rgb = rgb(PRE if r > 1.1 else BASE_LIGHT)
text(s, 0.6, 5.75, 5.9, 1.1, f"For ε < 2.8 the user-side oracle is OUE, whose per-cell noise does not depend on the "
                             f"domain, so projection matches Pre for free. Pre pays off only in the GRR regime "
                             f"(up to {max(ratios):.1f}×).", size=14, color=MUTED)
aud = dict(err="random", eps=1, n=10**5)
text(s, 6.85, 1.5, 5.9, 0.4, "Violation-rate error |p̂ − p|  ·  ε = 1, n = 10⁵", size=16, bold=True)
aud_series = [
    {"name": "Baseline", "values": curve("viol_err_mean", "baseline", **aud), "color": BASE},
    {"name": "Baseline (raw sum)", "values": curve("viol_err_mean", "baseline_raw", **aud), "color": BASE_LIGHT,
     "dash": True},
    {"name": "Post-soft", "values": curve("viol_err_mean", "post_soft", **aud), "color": POSTS},
    {"name": "Pre / Post-hard", "values": curve("viol_err_mean", "pre", **aud), "color": PRE},
    {"name": "Pre + Audit", "values": curve("viol_err_mean", "pre_audit", **aud), "color": AUDIT},
]
line_chart(s, 6.75, 1.9, 6.1, 3.7, P_LABELS, aud_series, "absolute error", "true dirtiness p", name="chart audit")
raw = curve("viol_err_mean", "baseline_raw", **aud)
au = curve("viol_err_mean", "pre_audit", **aud)
fac = sum(raw) / sum(au)
text(s, 6.85, 5.75, 5.9, 1.1, f"Enforcing Σ reports p̂ = 0 whatever the truth. One audit bit from 10% of users is "
                              f"about {fac:.0f}× more accurate than summing the joint reports, at a small TV cost.",
     size=14, color=MUTED)
notes(s, "Two smaller findings. Left: on clean data, how much better is it to shrink the domain on the device than "
         "to project at the collector? For epsilon below about 2.8 the answer is nothing: the ratio is one. That is "
         "because the optimal oracle there is OUE, whose per-cell noise does not depend on domain size, so all the "
         "extra noise lives in cells the collector can simply zero out. Only in the GRR regime does Pre win, by up "
         "to about two times. Right: can the collector tell how dirty the data is? Pre and Post-hard always say zero. "
         "Summing the noisy joint cells is unbiased but very noisy. One randomized-response bit from ten percent of "
         "users gets within about one percentage point.")

# =====================================================================
# 16. Limitations and next steps
# =====================================================================
s = new_slide()
title(s, "Limitations and next steps")
box(s, 0.6, 1.6, 5.9, 4.9, CARD, name="limitations")
text(s, 0.85, 1.8, 5.4, 0.45, "Limitations", size=20, bold=True, color=PRE)
text(s, 0.85, 2.4, 5.4, 4.3, [
    "Σ is assumed public and correct at the schema level; learning it from the data would cost budget.",
    "Only FDs over categorical attributes so far; denial constraints and numeric data are open.",
    "Error models are simplified substitutions in Y; real errors are messier.",
    "Pre trusts client software to apply Σ honestly; poisoning is out of scope.",
    "Utility only: no attack or re-identification analysis.",
], size=16, bullets=True, space_after=10)
box(s, 6.85, 1.6, 5.9, 4.9, TEAL_TINT, name="next steps")
text(s, 7.1, 1.8, 5.4, 0.45, "Next steps toward the final report", size=20, bold=True, color=POSTS)
text(s, 7.1, 2.4, 5.4, 4.3, [
    "E5–E6: larger domains, multiple and chained FDs, errors in X, error against the clean distribution.",
    "E7: Adult (natural near-FD violations) and Tax with BART-injected errors.",
    "E8: adaptive placement that uses the audit estimate p̂ to pick a method per FD.",
    "Analyse the bias–variance frontier: predict the crossover from ε, n, k and p̂.",
], size=16, bullets=True, space_after=10)
notes(s, "Limitations. I assume the constraints are public schema knowledge; if they had to be discovered from the "
         "data, that would cost privacy budget. So far only functional dependencies over categorical attributes. "
         "The error models are simple. Pre requires trusting the client to apply the constraint, and I do not "
         "study attacks. Next steps: the remaining experiments, real data, and the adaptive protocol that audits "
         "first and then chooses, ideally with an analytical prediction of where the crossover happens.")

# =====================================================================
# 17. Summary
# =====================================================================
s = new_slide(dark=True)
title(s, "Summary", dark=True)
clean = get(p=0.0, eps=1, n=10**5, err="random")["tv_mean"]
takeaways = [
    f"Constraint-aware post-processing is free and roughly halves error on clean data "
    f"(TV {clean['post_hard']:.2f} vs. {clean['baseline']:.2f} at ε = 1, n = 10⁵).",
    "Where to use Σ depends on data quality: enforce when the data is clean or the signal is weak, soften for "
    "systematic errors, ignore Σ when the data is dirty and the signal is strong.",
    "Measure before you trust: a 1-bit audit on 10% of users estimates dirtiness far more accurately than the "
    "joint reports can.",
]
for i, t in enumerate(takeaways):
    y = 1.75 + i * 1.45
    badge(s, 0.8, y, 0.6, str(i + 1), ACCENT_DARK, color=INK, size=18)
    text(s, 1.65, y - 0.05, 10.8, 1.2, t, size=20, color=WHITE)
text(s, 0.8, 6.3, 11.5, 0.6, "Thank you. Questions?", size=24, bold=True, color=ACCENT_DARK, font=HEAD)
notes(s, "To summarize. One: using the constraint at the collector is free and halves the error on clean data. "
         "Two: where to use it is a data-quality question: enforce when data is clean or noise dominates, soften "
         "when errors are systematic, ignore it when data is dirty and the signal is strong. Three: measure "
         "dirtiness before trusting the constraint; one audit bit from a tenth of the users is enough. Thank you, "
         "happy to take questions.")

# =====================================================================
# 18. References
# =====================================================================
s = new_slide()
title(s, "References")
refs = [
    "[1] Ú. Erlingsson, V. Pihur, A. Korolova. RAPPOR: Randomized aggregatable privacy-preserving ordinal "
    "response. CCS 2014.",
    "[2] T. Wang, J. Blocki, N. Li, S. Jha. Locally differentially private protocols for frequency estimation. "
    "USENIX Security 2017.",
    "[3] Z. Zhang, T. Wang, N. Li, S. He, J. Chen. CALM: Consistent adaptive local marginal for marginal release "
    "under LDP. CCS 2018.",
    "[4] T. Wang, B. Ding, J. Zhou, C. Hong, Z. Huang, N. Li, S. Jha. Answering multi-dimensional analytical "
    "queries under local differential privacy. SIGMOD 2019.",
    "[5] H. H. Arcolezi, S. Gambs, J.-F. Couchot, C. Palamidessi. On the risks of collecting multidimensional "
    "data under local differential privacy. PVLDB 16, 2023.",
    "[6] M. Hay, V. Rastogi, G. Miklau, D. Suciu. Boosting the accuracy of differentially private histograms "
    "through consistency. PVLDB 3, 2010.",
    "[7] T. Wang, M. Lopuhaä-Zwakenberg, Z. Li, B. Škorić, N. Li. Locally differentially private frequency "
    "estimation with consistency. NDSS 2020.",
    "[8] R. McKenna, R. K. Maity, A. Mazumdar, G. Miklau. A workload-adaptive mechanism for linear queries under "
    "local differential privacy. PVLDB 13, 2020.",
    "[9] S. Krishnan, J. Wang, M. J. Franklin, K. Goldberg, T. Kraska. PrivateClean: Data cleaning and "
    "differential privacy. SIGMOD 2016.",
    "[10] C. Ge, S. Mohapatra, X. He, I. F. Ilyas. Kamino: Constraint-aware differentially private data "
    "synthesis. PVLDB 14, 2021.",
    "[11] Computing inconsistency measures under differential privacy. arXiv:2502.11009, 2025.",
    "[12] T. Rekatsinas, X. Chu, I. F. Ilyas, C. Ré. HoloClean: Holistic data repairs with probabilistic "
    "inference. PVLDB 10, 2017.",
    "[13] P. C. Arocena, B. Glavic, G. Mecca, R. J. Miller, P. Papotti, D. Santoro. Messing up with BART: Error "
    "generation for evaluating data-cleaning algorithms. PVLDB 9, 2015.",
    "[14] X. Chu, I. F. Ilyas, P. Papotti. Holistic data cleaning: Putting violations into context. ICDE 2013.",
]
text(s, 0.6, 1.5, 5.95, 5.6, refs[:7], size=13, space_after=8, color=TEXT)
text(s, 6.8, 1.5, 5.95, 5.6, refs[7:], size=13, space_after=8, color=TEXT)
notes(s, "References for the related work and datasets.")

prs.save(OUT)
print("saved", os.path.abspath(OUT), "slides:", len(prs.slides))
