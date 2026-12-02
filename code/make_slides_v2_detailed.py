"""Build the midterm presentation on the McMaster committee-meeting template from results/prelim.json."""
import copy
import json
import os

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, "..", "..", "committee_meeting_slides_v7.pptx")
OUT = os.path.join(HERE, "..", "Midterm_Presentation.pptx")
RES = json.load(open(os.path.join(HERE, "results", "prelim.json")))["results"]

# ---------- template palette ----------
MAROON = "79003C"
BLUE = "0D5D78"
INK = "222222"
GRAY = "495965"
MAROON_TINT = "F3E9EE"
BLUE_TINT = "E7F0F3"
GRAY_BOX = "F2F2F4"
GRAY_TINT = "E9EBEE"
WHITE = "FFFFFF"
RED_TINT = "F8DCDC"
# method colors: gray = ignore, maroon family = enforce, blue = soften, gold = audit
BASE = "8C96A0"
BASE_LIGHT = "BCC3CA"
POSTH = "C77396"
POSTS = BLUE
PRE = MAROON
AUDIT = "B07800"
METHOD_COLOR = {"baseline": BASE, "post_hard": POSTH, "post_soft": POSTS, "pre": PRE, "pre_audit": AUDIT}
METHOD_NAME = {"baseline": "Baseline", "post_hard": "Post-hard", "post_soft": "Post-soft",
               "pre": "Pre", "pre_audit": "Pre + Audit"}

prs = Presentation(TEMPLATE)


def rgb(h):
    return RGBColor.from_string(h)


# ---------- keep the template's title (1) and thank-you (13) slides, drop the rest ----------
sld_ids = prs.slides._sldIdLst
TITLE_SLIDE, THANKS_SLIDE = prs.slides[0], prs.slides[12]
for i, sid in enumerate(list(sld_ids)):
    if i not in (0, 12):
        prs.part.drop_rel(sid.rId)
        sld_ids.remove(sid)
# new slides are named slide{count+1}.xml, so the kept thank-you slide must not hold a high number
THANKS_SLIDE.part.partname = PackURI("/ppt/slides/slide2.xml")
CONTENT_LAYOUT = next(l for l in prs.slide_masters[3].slide_layouts if l.name == "Layout 6 - Header w/ Open Middle")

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


# ---------- drawing helpers (inches are in the template's 22.22 x 12.5 frame) ----------

def new_slide(title, subtitle):
    s = prs.slides.add_slide(CONTENT_LAYOUT)
    s.shapes.title.text = title
    s.placeholders[1].text = subtitle
    for ph in CONTENT_LAYOUT.placeholders:
        if ph.placeholder_format.type == PP_PLACEHOLDER.SLIDE_NUMBER:
            s.shapes._spTree.insert_element_before(copy.deepcopy(ph._element), "p:extLst")
    return s


def _runs(p, content, size, color, bold=False, italic=False):
    if isinstance(content, str):
        content = [(content, {})]
    for t, opt in content:
        r = p.add_run()
        r.text = t
        f = r.font
        f.size = Pt(opt.get("size", size))
        f.bold = opt.get("bold", bold)
        f.italic = opt.get("italic", italic)
        f.color.rgb = rgb(opt.get("color", color))


def _bullet(p, color, indent=0.38):
    pPr = p._p.get_or_add_pPr()
    pPr.set("marL", str(int(Inches(indent))))
    pPr.set("indent", str(-int(Inches(indent))))
    clr = etree.SubElement(pPr, qn("a:buClr"))
    etree.SubElement(clr, qn("a:srgbClr")).set("val", color)
    etree.SubElement(pPr, qn("a:buChar")).set("char", "•")


def text(slide, x, y, w, h, paras, size=21, color=INK, bold=False, italic=False, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, space_after=8, bullets=None, name=None):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = anchor
    for side in ("left", "right", "top", "bottom"):
        setattr(tf, f"margin_{side}", 0)
    if not isinstance(paras, list):
        paras = [paras]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space_after)
        _runs(p, para, size, color, bold, italic)
        if bullets:
            _bullet(p, bullets)
    return tb


def box(slide, x, y, w, h, fill=None, line=None, line_w=2.0, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06,
        name=None):
    shp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        shp.name = name
    if fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(fill)
    else:
        shp.fill.background()
    if line:
        shp.line.color.rgb = rgb(line)
        shp.line.width = Pt(line_w)
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        shp.adjustments[0] = radius
    return shp


def shape_text(shp, paras, size=20, color=WHITE, bold=True, align=PP_ALIGN.CENTER, margin=0.08):
    tf = shp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for side in ("left", "right", "top", "bottom"):
        setattr(tf, f"margin_{side}", Inches(margin))
    if not isinstance(paras, list):
        paras = [paras]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        _runs(p, para, size, color, bold)


def chip(slide, x, y, w, h, label, fill, color=WHITE, size=20):
    shp = box(slide, x, y, w, h, fill, radius=0.5, name=f"chip {label}")
    shape_text(shp, label, size=size, color=color)
    return shp


def badge(slide, x, y, d, label, fill, size=30):
    shp = box(slide, x, y, d, d, fill, shape=MSO_SHAPE.OVAL, name=f"badge {label}")
    shape_text(shp, label, size=size, margin=0)
    return shp


def notes(slide, t):
    slide.notes_slide.notes_text_frame.text = t


def table(slide, x, y, col_w, rows, row_h, size=19, fills=None, bold_cols=(), center_cols=(), margin=0.1):
    nr, nc = len(rows), len(rows[0])
    gt = slide.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(sum(col_w)), Inches(row_h * nr))
    tbl = gt.table
    tbl.first_row = True
    tbl.horz_banding = False
    for j, cw in enumerate(col_w):
        tbl.columns[j].width = Inches(cw)
    for i in range(nr):
        tbl.rows[i].height = Inches(row_h)
        for j in range(nc):
            c = tbl.cell(i, j)
            c.margin_left = c.margin_right = Inches(margin)
            c.margin_top = c.margin_bottom = Inches(0.04)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            c.fill.solid()
            if i == 0:
                c.fill.fore_color.rgb = rgb(MAROON)
            else:
                f = fills[i][j] if fills and fills[i][j] else (WHITE if i % 2 else GRAY_BOX)
                c.fill.fore_color.rgb = rgb(f)
            p = c.text_frame.paragraphs[0]
            c.text_frame.word_wrap = True
            p.alignment = PP_ALIGN.CENTER if j in center_cols else PP_ALIGN.LEFT
            _runs(p, rows[i][j], size, WHITE if i == 0 else INK, bold=(i == 0 or j in bold_cols))
    return tbl


def _axis_title(axis, t):
    axis.has_title = True
    axis.axis_title.text_frame.text = t
    r = axis.axis_title.text_frame.paragraphs[0].runs[0]
    r.font.size = Pt(18)
    r.font.bold = False
    r.font.name = "Arial"
    r.font.color.rgb = rgb(GRAY)


def style_chart(ch, y_title, x_title, legend=True, y_fmt="0.00"):
    ch.font.name = "Arial"
    ch.font.size = Pt(18)
    ch.font.color.rgb = rgb(GRAY)
    ch.has_title = False
    ch.has_legend = legend
    if legend:
        ch.legend.position = XL_LEGEND_POSITION.BOTTOM
        ch.legend.include_in_layout = False
        ch.legend.font.size = Pt(18)
        ch.legend.font.color.rgb = rgb(INK)
    va = ch.value_axis
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = rgb("E3E6EA")
    va.format.line.fill.background()
    va.minimum_scale = 0
    va.tick_labels.number_format = y_fmt
    va.tick_labels.number_format_is_linked = False
    va.tick_labels.font.size = Pt(17)
    _axis_title(va, y_title)
    ca = ch.category_axis
    ca.format.line.color.rgb = rgb("C9CED4")
    ca.tick_labels.font.size = Pt(17)
    ca.has_major_gridlines = False
    _axis_title(ca, x_title)


def line_chart(slide, x, y, w, h, categories, series, y_title, x_title, name):
    cd = CategoryChartData()
    cd.categories = categories
    for s_ in series:
        cd.add_series(s_["name"], s_["values"])
    gf = slide.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(x), Inches(y), Inches(w), Inches(h), cd)
    gf.name = name
    ch = gf.chart
    style_chart(ch, y_title, x_title)
    for ser, s_ in zip(ch.plots[0].series, series):
        ser.smooth = False
        ln = ser.format.line
        ln.color.rgb = rgb(s_["color"])
        ln.width = Pt(3.5)
        if s_.get("dash"):
            ln.dash_style = MSO_LINE_DASH_STYLE.DASH
        ser.marker.style = XL_MARKER_STYLE.CIRCLE
        ser.marker.size = 10
        ser.marker.format.fill.solid()
        ser.marker.format.fill.fore_color.rgb = rgb(s_["color"])
        ser.marker.format.line.color.rgb = rgb(s_["color"])
    return ch


def method_series(metric, methods, **kw):
    return [{"name": METHOD_NAME[m], "values": curve(metric, m, **kw), "color": METHOD_COLOR[m]} for m in methods]


# =====================================================================
# 1. Title (template slide, text replaced)
# =====================================================================
s = TITLE_SLIDE
s.shapes.title.text = "Constraints Before or After the Noise?"
tb = next(sh for sh in s.shapes if sh.name == "TextBox 6")
paras = tb.text_frame.paragraphs
paras[0].runs[0].text = "Integrity Constraints in Locally Private Data Collection over Dirty Data"
paras[1].runs[0].text = "Yang Xiao"
r = paras[2].runs
r[0].text, r[1].text, r[2].text, r[3].text = "Course: ", "CAS 764", "      Report: ", "Midterm project status"
for extra in r[4:]:
    extra.text = ""
paras[3].runs[0].text = "Dept. of Computing & Software, McMaster University  ·  October 22, 2026"
for extra in paras[3].runs[1:]:
    extra.text = ""
notes(s, "Good morning, everyone. My name is Yang Xiao, and this is my midterm update for my CAS 764 project. "
         "The project is about private data collection. The question in the title is simple. If we know a rule "
         "that the data should follow, should we use that rule before the privacy noise is added, or after it? "
         "I will explain the problem and my approach, and then show some first results.")

# =====================================================================
# 2. Motivation
# =====================================================================
s = new_slide("Motivation", "Users randomize their own records, but real records break the rules we know about")
bw, gap, bx, by, bh = 4.2, 1.2, 0.9, 3.6, 1.9
steps = [("Users", "each holds a record (zip, city)"), ("Perturb locally", "ε-LDP randomizer on the device"),
         ("Collector", "sees only noisy reports"), ("Statistics", "queries and data quality")]
for i, (h_, b_) in enumerate(steps):
    x = bx + i * (bw + gap)
    shp = box(s, x, by, bw, bh, GRAY_BOX, name=f"pipeline {h_}")
    shape_text(shp, [[(h_, {"bold": True, "size": 24, "color": INK})],
                     [(b_, {"bold": False, "size": 19, "color": GRAY})]], margin=0.15)
    if i < 3:
        box(s, x + bw + 0.18, by + bh / 2 - 0.27, gap - 0.36, 0.54, BASE_LIGHT, shape=MSO_SHAPE.RIGHT_ARROW)
chip(s, bx + bw + 0.05, 2.85, gap - 0.1, 0.6, "Σ ?", MAROON, size=22)
chip(s, bx + 3 * bw + 2 * gap + 0.05, 2.85, gap - 0.1, 0.6, "Σ ?", BLUE, size=22)
text(s, 0.9, 5.75, 20.4, 0.5,
     [[("Σ", {"bold": True}), (" = a functional dependency such as zip → city. It can be used ", {}),
       ("before the noise", {"bold": True, "color": MAROON}), (" (user side) or ", {}),
       ("after the noise", {"bold": True, "color": BLUE}), (" (collector side).", {})]], size=20, color=GRAY)
cw = (20.4 - 2 * 0.5) / 3
for i, (h_, b_, tint, col) in enumerate([
    ("LDP is deployed", "Google (RAPPOR), Apple and Microsoft collect data this way. The collector is untrusted "
                        "and never sees raw values.", MAROON_TINT, MAROON),
    ("Data has constraints", "Schemas carry functional dependencies: zip → city, education → education-num.",
     BLUE_TINT, BLUE),
    ("Data is dirty", "Typos, stale lookup tables and entry errors break those constraints in some of the rows.",
     MAROON_TINT, MAROON),
]):
    x = 0.9 + i * (cw + 0.5)
    box(s, x, 6.5, cw, 2.75, tint, name=f"card {h_}")
    text(s, x + 0.4, 6.8, cw - 0.8, 0.5, h_, size=25, bold=True, color=col)
    text(s, x + 0.4, 7.5, cw - 0.8, 1.7, b_, size=20)
box(s, 0.9, 9.55, 20.4, 0.95, GRAY_BOX, name="pivot note")
text(s, 1.3, 9.55, 19.6, 0.95, [[("Since the proposal: ", {"bold": True, "color": MAROON}),
                                 ("moved from where to add noise in model training to where to use integrity "
                                  "constraints in data collection.", {})]], size=20, anchor=MSO_ANCHOR.MIDDLE)
notes(s, "Let me start with the setting. Local differential privacy, or LDP, is how companies like Google, Apple "
         "and Microsoft collect data today. Each device adds random noise to its own record before sending it, so "
         "the server never sees the true value.\n\n"
         "But real data comes with rules. For example, a postal code decides the city. In databases this is called a "
         "functional dependency, and I will write it as Sigma. And real data is dirty: typos and old lookup tables "
         "break these rules.\n\n"
         "The pipeline at the top shows two places where we could use the rule: on the device, before the noise, or "
         "at the server, after the noise. Which one is better is the question of my project.\n\n"
         "Also, after the feedback on my proposal, I moved the project away from model training. It is now fully "
         "about data collection and data quality.")

# =====================================================================
# 3. Problem
# =====================================================================
s = new_slide("The problem", "Where should integrity constraints enter an LDP pipeline, and when does each choice win?")
blocks = [
    ("Given", MAROON, "n users, each holding a record over schema R; a public set of functional dependencies Σ "
                      "(e.g. X → Y); a privacy budget ε."),
    ("Unknown", GRAY, "A fraction p of the records violate Σ, with an unknown error structure."),
    ("Goal", BLUE, "Under ε-LDP, estimate the joint distribution P(X, Y), which answers every COUNT / GROUP BY "
                   "over X and Y, and estimate the violation rate p."),
    ("Question", INK, "Use Σ before the perturbation, after it, both, or not at all? Which choice wins, and when?"),
]
yy = 3.05
for lab, col, body in blocks:
    text(s, 1.2, yy, 2.4, 0.5, lab, size=23, bold=True, color=col)
    text(s, 3.7, yy, 8.9, 1.7, body, size=23)
    yy += 1.85
text(s, 13.6, 3.05, 7.7, 0.5, "Toy example  ·  Σ: FSA → city", size=20, bold=True, color=GRAY)
rows = [["FSA", "City", "Issue"], ["L8S", "Hamilton", ""], ["L8S", "Hamilton", ""], ["M5V", "Toronto", ""],
        ["L8S", "Toronto", "stale lookup"], ["M5V", "Toront", "typo"]]
fills = [None, [None] * 3, [None] * 3, [None] * 3, [RED_TINT] * 3, [RED_TINT] * 3]
table(s, 13.6, 3.7, [1.7, 2.9, 3.1], rows, row_h=0.7, size=21, fills=fills)
text(s, 13.6, 8.1, 7.7, 2.2, "Rows in red violate Σ. The collector never sees this table, only randomized reports "
                             "of each row, so it cannot point at the bad rows.", size=19, color=GRAY, italic=True)
notes(s, "Here is the problem more formally. We have n users, each holding one record, a public set of functional "
         "dependencies, Sigma, and a privacy budget, epsilon.\n\n"
         "What we do not know is how dirty the data is. A fraction p of the records break the rule, and we do not "
         "know what kind of errors they are.\n\n"
         "The goal is to estimate the joint distribution of X and Y, because it answers every count and group-by "
         "query on these attributes. We also want to estimate p itself, as a measure of data quality.\n\n"
         "The small table on the right shows the idea. Two rows break the rule: one comes from an old lookup table, "
         "and one is a typo. But under LDP, the server never sees this table. It only sees noisy reports.")

# =====================================================================
# 4. Why hard
# =====================================================================
s = new_slide("Why is this hard?", "The collector is blind, and the constraints are only mostly true")
challenges = [
    ("The collector is blind", "It never sees a raw record, so it cannot detect or repair violations one by one. "
                               "Constraint-based cleaning such as HoloClean needs the raw data."),
    ("Noise grows with the domain", "GRR per-cell variance ∝ (e^ε + k − 2) / (e^ε − 1)². A pair X × Y has kx·ky "
                                    "cells, and Σ says most of them should be empty."),
    ("Constraints are only mostly true", "Enforcing Σ on the device erases real violations for good and hides how "
                                         "dirty the data is. Enforcing it later helps only if violations stand out "
                                         "from the noise."),
    ("No single winner", "The balance between bias and variance shifts with ε, n, domain size, dirtiness p and "
                         "error type, and p itself must be estimated privately."),
]
for i, (h_, b_) in enumerate(challenges):
    x = 0.9 + (i % 2) * 10.65
    y = 3.1 + (i // 2) * 4.05
    col = MAROON if i < 2 else BLUE
    box(s, x, y, 10.15, 3.55, WHITE, line=col, name=f"challenge {i + 1}")
    badge(s, x + 0.5, y + 0.55, 0.95, str(i + 1), col)
    text(s, x + 1.75, y + 0.45, 7.95, 0.6, h_, size=25, bold=True, color=col)
    text(s, x + 1.75, y + 1.15, 7.95, 2.2, b_, size=22)
notes(s, "Why is this hard? There are four reasons.\n\n"
         "First, the server is blind. It never sees a real record, so it cannot find or fix bad rows one by one, "
         "the way normal cleaning tools like HoloClean do.\n\n"
         "Second, LDP noise grows with the size of the domain. A pair of attributes has many possible combinations, "
         "and the rule says most of them should be empty. So the rule looks like free accuracy.\n\n"
         "Third, and this is the key point: the rule is only mostly true. If we force it on the device, real "
         "violations are gone forever, and we can no longer tell how dirty the data is. If we use it at the server, "
         "we can only keep violations that are bigger than the noise.\n\n"
         "Fourth, because of this, there is no single winner. The answer depends on epsilon, the number of users, "
         "the domain size, and how dirty the data is.")

# =====================================================================
# 5. Related work
# =====================================================================
s = new_slide("Related work", "Four lines of work, and the gap between them")
rows = [
    ["Area", "Representative work", "What is missing for this problem"],
    ["LDP frequency and multi-dimensional estimation", "RAPPOR [1], Wang et al. [2], CALM [3], HIO [4], "
                                                       "Arcolezi et al. [5]",
     "Every cell of the domain is treated as possible; no constraints"],
    ["Consistency post-processing and workload adaptivity", "Hay et al. [6], Wang et al. [7], McKenna et al. [8]",
     "Generic consistency (non-negative, sums to one), not integrity constraints"],
    ["Differential privacy meets data quality", "PrivateClean [9], Kamino [10], DP inconsistency measures [11]",
     "Central model: a trusted curator sees the raw data"],
    ["Constraint-based data cleaning", "HoloClean [12], BART error generation [13]", "No privacy"],
]
table(s, 0.9, 3.0, [5.8, 7.4, 7.2], rows, row_h=1.2, size=20, bold_cols=(0,))
box(s, 0.9, 9.4, 20.4, 1.05, MAROON_TINT, name="gap")
text(s, 1.3, 9.4, 19.6, 1.05, [[("Gap: ", {"bold": True, "color": MAROON}),
                                ("no systematic study of where to use integrity constraints under local DP when the "
                                 "data violates them.", {})]], size=22, anchor=MSO_ANCHOR.MIDDLE)
notes(s, "Now, related work. I group it into four areas.\n\n"
         "The first is LDP estimation, like RAPPOR, CALM and HIO. These methods treat every combination of values as "
         "possible, so they do not use constraints at all.\n\n"
         "The second is post-processing for LDP, like Norm-Sub. These methods make the output consistent, for example "
         "no negative counts, but they do not use schema rules.\n\n"
         "The third area combines privacy with data quality, like PrivateClean and Kamino. But they work in the "
         "central model, where a trusted server can see the raw data.\n\n"
         "And the fourth area is data cleaning, like HoloClean, which has no privacy at all.\n\n"
         "So the gap is right in the middle: using integrity constraints under local privacy, when the data is dirty.")

# =====================================================================
# 6. Design space
# =====================================================================
s = new_slide("Approach: the design space", "Five ways to use, or not use, the constraint Σ")
for x, w, lab in [(0.9, 5.4, "Σ unused"), (6.75, 7.05, "After the noise  ·  collector side"),
                  (14.25, 7.05, "Before the noise  ·  user side")]:
    text(s, x, 2.85, w, 0.5, lab, size=21, bold=True, color=GRAY)
methods = [
    (0.9, 3.5, 5.4, 3.35, "baseline", "Perturb (x, y) jointly. The collector applies only the generic "
                                      "Norm‑Sub clean-up."),
    (6.75, 3.5, 7.05, 3.35, "post_hard", "Same reports as Baseline. Project onto the cells allowed by Σ: every "
                                         "violating cell is set to zero."),
    (6.75, 7.15, 7.05, 3.35, "post_soft", "Same reports. Keep a violating cell only if its estimate exceeds 3σ, "
                                          "i.e. the violation is statistically visible."),
    (14.25, 3.5, 7.05, 3.35, "pre", "Encode x only; y = f(x). The domain shrinks from kx·ky to kx cells, but "
                                    "violations are erased on the device."),
    (14.25, 7.15, 7.05, 3.35, "pre_audit", "10% of users send one randomized-response bit: \"does my record "
                                           "violate Σ?\" The rest run Pre."),
]
for x, y, w, h, m, body in methods:
    box(s, x, y, w, h, GRAY_BOX, name=f"method {m}")
    chip(s, x + 0.35, y + 0.35, 2.9 if m != "pre_audit" else 3.2, 0.65, METHOD_NAME[m], METHOD_COLOR[m], size=21)
    text(s, x + 0.4, y + 1.3, w - 0.8, h - 1.4, body, size=21)
box(s, 0.9, 7.15, 5.4, 3.35, GRAY_TINT, name="note")
text(s, 1.3, 7.45, 4.6, 2.9, [[("All five satisfy ε-LDP at the same ε. Post-hard and Post-soft reuse Baseline's "
                                "reports, so their gains cost no privacy.", {"italic": True})],
                              [("Colors: gray = ignore, maroon = enforce, blue = soften, gold = audit.",
                                {"color": GRAY})]], size=19, space_after=12)
notes(s, "Here are the five methods I compare. The colors stay the same for the rest of the talk.\n\n"
         "In gray, the Baseline ignores the rule. Users add noise to the full pair, x and y, and the server applies "
         "a standard clean-up step called Norm-Sub.\n\n"
         "In the middle, two methods use the rule at the server, after the noise. Post-hard takes the same noisy "
         "reports and sets every cell that breaks the rule to zero. Post-soft is more careful. It keeps a "
         "rule-breaking cell if its value is clearly above the noise, more than three standard deviations. Both are "
         "post-processing, so they cost no extra privacy.\n\n"
         "On the right, two methods use the rule on the device. In Pre, the user only sends x, because y follows "
         "from the rule. The domain becomes much smaller, but violations are erased before they leave the "
         "device.\n\n"
         "Pre plus Audit is my own addition. Ten percent of the users answer one yes-or-no question: does my record "
         "break the rule? So the server can still measure how dirty the data is.")

# =====================================================================
# 7. Why these techniques
# =====================================================================
s = new_slide("Why these techniques?", "Each choice is standard, analyzable, and fits the data-quality question")
rows7 = [
    ("ε-LDP", MAROON, "The collector is untrusted; this is the model used by deployed systems [1]."),
    ("GRR / OUE oracles", INK, "Unbiased, with a closed-form variance that powers the 3σ test. Each is optimal for its own "
                               "range of domain sizes [2]."),
    ("Functional dependencies", INK, "The most common integrity constraint in data cleaning. Schema-level, so "
                                     "plausibly public at no privacy cost."),
    ("Simplex projection", BLUE, "Norm-Sub is the strongest LDP consistency step [7]; restricting it to the cells "
                                 "allowed by Σ is the natural extension, and free by post-processing."),
    ("Randomized response", AUDIT, "A binary domain has the lowest LDP variance, so measuring dirtiness costs only a "
                                   "small slice of users."),
    ("NumPy simulator", BASE, "Aggregated-count simulation is exact for GRR/OUE and runs 10⁶ users in under a second "
                              "per trial."),
]
for i, (lab, col, body) in enumerate(rows7):
    y = 3.0 + i * 1.25
    chip(s, 0.9, y + 0.17, 5.2, 0.78, lab, col, size=21)
    text(s, 6.6, y, 14.7, 1.12, body, size=22, anchor=MSO_ANCHOR.MIDDLE)
notes(s, "Why these techniques?\n\n"
         "Local DP, because the server is not trusted, just like in real systems.\n\n"
         "GRR and OUE, because they are the standard frequency oracles. They are unbiased, they have a closed-form "
         "variance that I need for the three-sigma test, and each one is the best choice for a certain domain "
         "size.\n\n"
         "Functional dependencies, because they are the most common rule in data cleaning. They are part of the "
         "schema, so using them costs no privacy.\n\n"
         "Simplex projection, because it is the best known clean-up step for LDP.\n\n"
         "Randomized response for the audit, because one bit is the cheapest thing to collect.\n\n"
         "And a NumPy simulator, because it is exact for these oracles and fast.")

# =====================================================================
# 8. Contributions
# =====================================================================
s = new_slide("Expected contributions", "A data-quality view of local privacy")
cw = (20.4 - 2 * 0.5) / 3
contribs = [
    ("A data-quality view of LDP", "Constraint placement is a bias–variance trade-off governed by dirtiness and "
                                   "error type, not only by ε."),
    ("Constraint-aware mechanisms", "Free collector-side projection (hard and soft) and Pre + Audit, which measures "
                                    "dirtiness with 10% of users. Next: adaptive placement."),
    ("An empirical decision map", "When to enforce, soften or ignore Σ across ε, n, p and error type, validated "
                                  "on real data."),
]
for i, (h_, b_) in enumerate(contribs):
    x = 0.9 + i * (cw + 0.5)
    box(s, x, 3.0, cw, 4.05, WHITE, line=MAROON, name=f"contribution {i + 1}")
    badge(s, x + 0.45, 3.4, 0.95, str(i + 1), MAROON)
    text(s, x + 0.45, 4.6, cw - 0.9, 0.6, h_, size=24, bold=True, color=MAROON)
    text(s, x + 0.45, 5.3, cw - 0.9, 1.7, b_, size=20)
for i, (h_, col, tint, b_) in enumerate([
    ("Scientific benefit", MAROON, MAROON_TINT,
     "Connects integrity constraints and error models from data cleaning with LDP estimation, and shows when "
     "user-side domain reduction is redundant."),
    ("Practical benefit", BLUE, BLUE_TINT,
     "A decision rule for collectors of telemetry, census and survey data, plus privacy-preserving data-quality "
     "auditing."),
]):
    x = 0.9 + i * 10.45
    box(s, x, 7.5, 9.95, 3.0, tint, name=h_)
    text(s, x + 0.45, 7.85, 9.05, 0.6, h_, size=25, bold=True, color=col)
    text(s, x + 0.45, 8.55, 9.05, 1.85, b_, size=21)
notes(s, "I expect three contributions.\n\n"
         "First, a data-quality view of LDP. Where to use the rule is a trade-off between bias and variance, and it "
         "depends on how dirty the data is and on the type of errors, not only on epsilon.\n\n"
         "Second, the mechanisms: the free server-side methods, Post-hard and Post-soft, and the Pre plus Audit "
         "protocol. The next step is an adaptive method that audits first and then picks where to use the rule.\n\n"
         "Third, a decision map that tells a data collector when to enforce, soften, or ignore the rule.\n\n"
         "The scientific benefit is that it connects ideas from data cleaning with LDP estimation. The practical "
         "benefit is a simple rule for people who collect telemetry, census or survey data, plus a way to check data "
         "quality without seeing the data.")

# =====================================================================
# 9. Datasets
# =====================================================================
s = new_slide("Datasets", "Synthetic data for control and scale, real data for realism")
ds = [
    ("Synthetic", "In preliminary results", BLUE, MAROON, "10⁶", "users, 500-cell domain",
     [("What: ", "FD X → Y with kx = 50, ky = 10; Zipf(1.1) on X."),
      ("Dirt: ", "violation rate p from 0 to 30%; random or systematic errors."),
      ("Why: ", "full control and ground truth; scales to large n.")]),
    ("UCI Adult", "Next", BASE, INK, "48,842", "real census records",
     [("Constraints: ", "exact FD education → education-num; candidate near-FDs such as relationship → sex."),
      ("Why: ", "real distributions and naturally occurring violations.")]),
    ("Tax", "Next", BASE, INK, "10⁶", "rows from the generator",
     [("What: ", "tax-record benchmark from the cleaning literature [14]."),
      ("Constraints: ", "zip → city, zip → state and more."),
      ("Why: ", "several FDs; errors injected with BART [13].")]),
]
for i, (name, status, ccol, scol, big, small, lines) in enumerate(ds):
    x = 0.9 + i * (cw + 0.5)
    box(s, x, 3.0, cw, 7.5, GRAY_BOX, name=f"dataset {name}")
    text(s, x + 0.45, 3.35, cw - 0.9, 0.7, name, size=30, bold=True)
    chip(s, x + 0.45, 4.2, 3.6 if status != "Next" else 1.4, 0.58, status, ccol, size=18)
    text(s, x + 0.45, 5.1, cw - 0.9, 3.3, [[(a, {"bold": True}), (b, {})] for a, b in lines], size=20,
         space_after=10)
    text(s, x + 0.45, 8.45, cw - 0.9, 1.1, big, size=60, bold=True, color=scol)
    text(s, x + 0.45, 9.6, cw - 0.9, 0.5, small, size=19, color=GRAY)
notes(s, "I use three datasets.\n\n"
         "The main one right now is synthetic. It has one functional dependency, with fifty values of X and ten values "
         "of Y, so five hundred cells, a skewed distribution, and up to one million users. I control how dirty it is, "
         "from zero to thirty percent, and the type of errors. Random errors are like typos. Systematic errors always "
         "give the same wrong value, like an old lookup table.\n\n"
         "Next, I will use UCI Adult. This is real census data with about forty-nine thousand records. It has an "
         "exact rule, education determines education-num, and some rules that are almost true.\n\n"
         "And then Tax, a standard benchmark from the data cleaning literature. It can scale to a million rows, and I "
         "can add errors to it with a tool called BART.")

# =====================================================================
# 10. Setup and metrics
# =====================================================================
s = new_slide("Experimental setup and metrics", "Parameters, and two metrics that answer the two questions")
rows10 = [["Parameter", "Values"],
          ["Domain", "kx = 50, ky = 10 (500 cells), Zipf(1.1)"],
          ["Users n", "10⁴, 10⁵, 10⁶"],
          ["Privacy ε", "0.5, 1, 2, 4"],
          ["Dirtiness p", "0, 1, 2, 5, 10, 15, 20, 30%"],
          ["Error type", "random / systematic"],
          ["Repetitions", "100 (n ≤ 10⁵), 30 (n = 10⁶)"],
          ["Post-soft, audit", "z = 3; 10% of users audit"],
          ["System", "Python 3.12 + NumPy, laptop"]]
table(s, 0.9, 3.0, [3.6, 6.6], rows10, row_h=0.82, size=20, bold_cols=(0,))
box(s, 11.6, 3.0, 9.7, 3.1, BLUE_TINT, name="metric TV")
text(s, 12.0, 3.3, 8.9, 0.6, "TV distance to the true distribution", size=25, bold=True, color=BLUE)
text(s, 12.0, 4.05, 8.9, 1.95, "Equals the worst-case error of any counting query over (X, Y), as a fraction of n. "
                               "One number covers every COUNT / GROUP BY.", size=21)
box(s, 11.6, 6.35, 9.7, 2.0, MAROON_TINT, name="metric violation")
text(s, 12.0, 6.6, 8.9, 0.6, "Violation-rate error", size=25, bold=True, color=MAROON)
text(s, 12.0, 7.35, 8.9, 0.9, "|estimated p − true p|: can the collector still tell how dirty its data is?", size=21)
box(s, 11.6, 8.6, 9.7, 1.8, GRAY_BOX, name="metric planned")
text(s, 12.0, 8.85, 8.9, 1.4, [[("Planned: ", {"bold": True}),
                                ("range and marginal query error, error against the clean distribution, bits per "
                                 "user, runtime.", {})]], size=21)
notes(s, "Here is the setup. I vary the number of users from ten thousand to one million, epsilon from zero point "
         "five to four, and the dirtiness from zero to thirty percent. Each point is the average of one hundred "
         "runs, or thirty runs at one million users.\n\n"
         "I use two metrics. The first is the total variation distance between the estimated and the true "
         "distribution. It equals the worst-case error of any counting query on these attributes, so one number "
         "covers every COUNT and GROUP BY.\n\n"
         "The second metric is the error in the estimated violation rate. It asks: can the server still tell how "
         "dirty the data is?")

# =====================================================================
# 11. List of experiments
# =====================================================================
s = new_slide("List of experiments", "Four with preliminary results, four planned for the final report")
exps = [
    ("E1", "How does dirtiness p change the best placement? Random vs. systematic errors", True),
    ("E2", "How do the privacy regime (ε) and the number of users (n) move the frontier?", True),
    ("E3", "When does user-side domain reduction beat collector-side projection?", True),
    ("E4", "Can the collector still measure dirtiness under LDP?", True),
    ("E5", "Larger domains; multiple and chained FDs", False),
    ("E6", "Errors in the determinant X; error against the clean distribution", False),
    ("E7", "Real data: Adult, and Tax with BART-injected errors", False),
    ("E8", "Adaptive placement: audit first, then choose the method", False),
]
rows11 = [["ID", "Question", "Status"]] + [[e, q, "Preliminary results" if d else "Planned"] for e, q, d in exps]
fills11 = [None] + [[None, None, BLUE_TINT if d else GRAY_TINT] for _, _, d in exps]
table(s, 0.9, 3.0, [1.4, 15.0, 4.0], rows11, row_h=0.82, size=21, fills=fills11, bold_cols=(0,))
notes(s, "This is the full list of experiments. The first four already have preliminary results, and I will show "
         "them next. They look at the effect of dirtiness, the effect of epsilon and the number of users, when the "
         "device-side method really helps, and whether we can measure dirtiness.\n\n"
         "The last four are planned for the final report: bigger domains and several rules, errors on the left side "
         "of the rule, real data, and the adaptive method.")

# =====================================================================
# 12. Result 1
# =====================================================================
four = ["baseline", "post_hard", "post_soft", "pre"]
weak = dict(err="random", eps=1, n=10**5)
strong = dict(err="random", eps=4, n=10**6)
cross = next(p for p in PS if decision(get(p=p, **strong)["tv_mean"])[0] == "Ignore")
w30 = get(p=0.3, **weak)["tv_mean"]
s = new_slide("Result 1 · Random errors", f"Weak signal: enforce Σ. Strong signal: ignore Σ once the data is "
                                          f"{int(cross * 100)}% dirty")
text(s, 0.9, 2.85, 10.0, 0.5, "Weak signal  ·  ε = 1, n = 10⁵", size=22, bold=True)
text(s, 11.5, 2.85, 10.0, 0.5, "Strong signal  ·  ε = 4, n = 10⁶", size=22, bold=True)
line_chart(s, 0.7, 3.4, 10.3, 6.0, P_LABELS, method_series("tv_mean", four, **weak),
           "TV distance (lower is better)", "dirtiness p", "chart weak")
line_chart(s, 11.3, 3.4, 10.3, 6.0, P_LABELS, method_series("tv_mean", four, **strong),
           "TV distance (lower is better)", "dirtiness p", "chart strong")
text(s, 0.9, 9.55, 10.0, 1.1, f"Noise dominates: enforcing Σ still wins at p = 30% (TV "
                              f"{min(w30['post_hard'], w30['post_soft']):.2f} vs. Baseline {w30['baseline']:.2f}). "
                              f"Pre ≈ Post-hard.", size=19, color=GRAY)
text(s, 11.5, 9.55, 10.0, 1.1, f"Bias dominates: enforcing Σ costs about p in TV, so ignoring Σ wins from "
                               f"p ≥ {int(cross * 100)}%. Post-hard lies under Pre.", size=19, color=GRAY)
notes(s, "Here is the first result, with random errors. The x-axis is how dirty the data is. The y-axis is the error, "
         "so lower is better.\n\n"
         "On the left, the signal is weak: epsilon is one, and there are one hundred thousand users. Here the noise is "
         "the main problem. Removing the impossible cells helps a lot, so using the rule wins, even when thirty "
         "percent of the data is dirty. Notice that Pre and Post-hard are almost the same line. I will come back to "
         "this.\n\n"
         "On the right, the signal is strong: epsilon is four, and there are one million users. Now the noise is "
         "small, and the bias from forcing the rule becomes the main problem. Forcing the rule costs about p in error. "
         f"So once the data is {int(cross * 100)} percent dirty, ignoring the rule, the gray line, is the best.\n\n"
         "Same rule, different setting, opposite answer.")

# =====================================================================
# 13. Result 2
# =====================================================================
sysc = dict(err="systematic", eps=2, n=10**5)
t20 = get(p=0.2, **sysc)["tv_mean"]
gain_pre = 1 - t20["post_soft"] / t20["pre"]
gain_base = 1 - t20["post_soft"] / t20["baseline"]
s = new_slide("Result 2 · Systematic errors", "Errors that pile up in a few cells survive the 3σ test, so Post-soft "
                                              "wins")
text(s, 0.9, 2.85, 12.5, 0.5, "Systematic errors  ·  ε = 2, n = 10⁵", size=22, bold=True)
line_chart(s, 0.7, 3.4, 13.0, 7.1, P_LABELS, method_series("tv_mean", four, **sysc),
           "TV distance (lower is better)", "dirtiness p", "chart systematic")
for i, (val, lab) in enumerate([(gain_pre, "lower error than Pre at p = 20%"),
                                (gain_base, "lower error than Baseline at p = 20%")]):
    y = 3.1 + i * 2.35
    text(s, 14.5, y, 6.8, 1.4, f"−{val * 100:.0f}%", size=84, bold=True, color=BLUE)
    text(s, 14.5, y + 1.45, 6.8, 0.6, lab, size=21, color=GRAY)
box(s, 14.5, 8.0, 6.8, 2.45, BLUE_TINT, name="why systematic")
text(s, 14.9, 8.0, 6.0, 2.45, "Systematic errors pile up in a few cells, so they pass the 3σ test. Random errors "
                              "are spread thin and stay buried in the noise.", size=20, anchor=MSO_ANCHOR.MIDDLE)
notes(s, "Now systematic errors, the kind an old lookup table creates. Here, every bad record for a given x has the "
         "same wrong y. So the violations pile up in a few cells.\n\n"
         "These cells rise above the three-sigma threshold, Post-soft keeps them, and it beats the other methods by a "
         f"wide margin. At twenty percent dirtiness, its error is {gain_pre * 100:.0f} percent lower than Pre, and "
         f"{gain_base * 100:.0f} percent lower than the Baseline.\n\n"
         "With random errors, the same amount of dirt is spread over hundreds of cells and stays hidden in the noise. "
         "So the type of error, which is a data-quality property, changes the best method.")

# =====================================================================
# 14. Result 3
# =====================================================================
s = new_slide("Result 3 · Decision map", "More signal or more dirt means trusting Σ less")
cat_fill = {"Enforce": MAROON_TINT, "Soft": BLUE_TINT, "Ignore": GRAY_TINT}
for k, err in enumerate(["random", "systematic"]):
    x = 0.9 + k * 10.4
    text(s, x, 2.85, 10.0, 0.5, f"{err.capitalize()} errors  ·  n = 10⁵", size=22, bold=True)
    rows14 = [["ε \\ p"] + P_LABELS]
    fills14 = [None]
    for e in EPS:
        row, frow = [f"{e:g}"], [GRAY_BOX]
        for p in PS:
            best, star = decision(get(p=p, eps=e, err=err, n=10**5)["tv_mean"])
            row.append(best + ("*" if star else ""))
            frow.append(cat_fill[best])
        rows14.append(row)
        fills14.append(frow)
    table(s, x, 3.45, [1.2] + [1.1] * 8, rows14, row_h=0.85, size=16, fills=fills14, bold_cols=(0,),
          center_cols=tuple(range(9)), margin=0.02)
for cx, lab, fill, desc, dw in [(0.9, "Enforce", MAROON_TINT, "best of Pre / Post-hard", 4.0),
                                (7.3, "Soft", BLUE_TINT, "Post-soft", 2.0),
                                (11.6, "Ignore", GRAY_TINT, "Baseline", 2.0)]:
    chip(s, cx, 7.95, 2.0, 0.6, lab, fill, color=INK, size=19)
    text(s, cx + 2.2, 7.95, dw, 0.6, desc, size=19, color=GRAY, anchor=MSO_ANCHOR.MIDDLE)
text(s, 16.0, 7.95, 5.3, 0.6, "*  Pre beats Post-hard by > 10%", size=19, color=GRAY, anchor=MSO_ANCHOR.MIDDLE)
box(s, 0.9, 8.9, 20.4, 1.55, GRAY_BOX, name="map takeaway")
text(s, 1.3, 8.9, 19.6, 1.55, [[("More signal (ε, n) or more dirt (p) → trust Σ less. ", {"bold": True}),
                                ("At n = 10⁶ the frontier moves to lower p. Systematic errors favour softening; random "
                                 "errors at high signal favour ignoring Σ.", {})]], size=20, anchor=MSO_ANCHOR.MIDDLE)
notes(s, "This slide puts everything together as a decision map, at one hundred thousand users. Each cell shows the "
         "best choice for one epsilon and one level of dirtiness. Pink means enforce the rule, blue means soften it, "
         "and gray means ignore it.\n\n"
         "The border runs along the diagonal. The more signal you have, or the dirtier the data is, the less you "
         "should trust the rule. With systematic errors, softening wins early. With random errors and a high "
         "epsilon, ignoring the rule wins.\n\n"
         "The star marks the cells where Pre is clearly better than Post-hard. This only happens at epsilon four, "
         "and the next slide explains why.")

# =====================================================================
# 15. Result 4
# =====================================================================
sweep = sorted([r for r in RES if r["exp"] == "eps_sweep"], key=lambda r: r["eps"])
ratios = [r["tv_mean"]["post_hard"] / r["tv_mean"]["pre"] for r in sweep]
aud = dict(err="random", eps=1, n=10**5)
fac = sum(curve("viol_err_mean", "baseline_raw", **aud)) / sum(curve("viol_err_mean", "pre_audit", **aud))
s = new_slide("Result 4 · When Pre pays off, and auditing",
              "Domain reduction helps only under GRR; one audit bit restores data-quality visibility")
text(s, 0.9, 2.85, 10.0, 0.5, "Post-hard error ÷ Pre error  ·  clean data, n = 10⁵", size=22, bold=True)
cd = CategoryChartData()
cd.categories = [f"{r['eps']:g}" for r in sweep]
cd.add_series("ratio", ratios)
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.7), Inches(3.4), Inches(10.3), Inches(5.6), cd)
gf.name = "chart ratio"
ch = gf.chart
style_chart(ch, "error ratio", "privacy budget ε", legend=False, y_fmt="0.0")
plot = ch.plots[0]
plot.gap_width = 60
plot.has_data_labels = True
dl = plot.data_labels
dl.number_format = '0.0"×"'
dl.number_format_is_linked = False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size = Pt(16)
dl.font.color.rgb = rgb(INK)
for i, r_ in enumerate(ratios):
    pt = plot.series[0].points[i]
    pt.format.fill.solid()
    pt.format.fill.fore_color.rgb = rgb(MAROON if r_ > 1.1 else BASE_LIGHT)
text(s, 0.9, 9.15, 10.0, 1.4, f"For ε < 2.8 the user-side oracle is OUE, whose per-cell noise does not depend on the "
                              f"domain, so projection matches Pre for free. Pre pays off only under GRR (up to "
                              f"{max(ratios):.1f}×).", size=19, color=GRAY)
text(s, 11.5, 2.85, 10.0, 0.5, "Error of the estimated violation rate  ·  ε = 1, n = 10⁵", size=22, bold=True)
aud_series = [
    {"name": "Baseline", "values": curve("viol_err_mean", "baseline", **aud), "color": BASE},
    {"name": "Raw sum", "values": curve("viol_err_mean", "baseline_raw", **aud), "color": BASE_LIGHT,
     "dash": True},
    {"name": "Post-soft", "values": curve("viol_err_mean", "post_soft", **aud), "color": POSTS},
    {"name": "Pre / Post-hard", "values": curve("viol_err_mean", "pre", **aud), "color": PRE},
    {"name": "Pre + Audit", "values": curve("viol_err_mean", "pre_audit", **aud), "color": AUDIT},
]
line_chart(s, 11.3, 3.4, 10.3, 5.6, P_LABELS, aud_series, "absolute error", "true dirtiness p", "chart audit")
text(s, 11.5, 9.15, 10.0, 1.4, f"Enforcing Σ always estimates p = 0, whatever the truth. One audit bit from 10% of users is "
                               f"about {fac:.0f}× more accurate than summing the joint reports, at a small TV cost.",
     size=19, color=GRAY)
notes(s, "Two smaller findings.\n\n"
         "On the left: on clean data, how much does it help to shrink the domain on the device, compared with just "
         "zeroing cells at the server? Below epsilon of about two point eight, the ratio is one, so there is no gain. "
         "The reason is that the best oracle there is OUE, and its noise per cell does not depend on the domain "
         "size. So the extra noise sits in cells that the server can simply set to zero. Only with GRR, at high "
         f"epsilon, does Pre win, by up to {max(ratios):.1f} times.\n\n"
         "On the right: can the server tell how dirty the data is? Pre and Post-hard always say zero. Adding up the "
         "noisy cells is right on average, but very noisy. One audit bit from ten percent of the users is about "
         f"{fac:.0f} times more accurate, and it costs very little.")

# =====================================================================
# 16. Limitations and next steps
# =====================================================================
s = new_slide("Limitations and next steps", "What the current study does not cover, and the plan to the final report")
for x, tint, col, head, items in [
    (0.9, MAROON_TINT, MAROON, "Limitations", [
        "Σ is assumed public and correct at the schema level; learning it from the data would cost budget.",
        "Only FDs over categorical attributes so far; denial constraints and numeric data are open.",
        "Error models are simplified substitutions in Y; real errors are messier.",
        "Pre trusts client software to apply Σ honestly; poisoning is out of scope.",
        "Utility only: no attack or re-identification analysis."]),
    (11.4, BLUE_TINT, BLUE, "Next steps toward the final report", [
        "E5–E6: larger domains, multiple and chained FDs, errors in X, error against the clean distribution.",
        "E7: Adult (natural near-FD violations) and Tax with BART-injected errors.",
        "E8: adaptive placement that uses the audit estimate of p to pick a method per FD.",
        "Analyse the bias–variance frontier: predict the crossover from ε, n, k and the estimated p."]),
]:
    box(s, x, 2.9, 9.9, 7.6, tint, name=head)
    text(s, x + 0.5, 3.3, 8.9, 0.6, head, size=25, bold=True, color=col)
    text(s, x + 0.5, 4.15, 8.9, 6.1, items, size=21, bullets=col, space_after=14)
notes(s, "Now the limitations. I assume the rules are public and known from the schema. If we had to learn them from "
         "the data, that would cost privacy. So far I only handle functional dependencies on categorical attributes. "
         "My error models are simple. Pre also trusts the user's software to apply the rule honestly, and I do not "
         "study attacks.\n\n"
         "For the final report, I will run the remaining experiments, test on Adult and Tax, and build the adaptive "
         "method that audits first and then chooses. Ideally, I also want a simple formula that predicts where the "
         "crossover happens.")

# =====================================================================
# 17. Summary
# =====================================================================
clean = get(p=0.0, eps=1, n=10**5, err="random")["tv_mean"]
s = new_slide("Summary", "The midterm in three lines")
lines = [
    ("Free gain: ", f"using Σ at the collector halves the error on clean data (TV {clean['post_hard']:.2f} vs. "
                    f"{clean['baseline']:.2f})."),
    ("Data quality decides: ", "enforce Σ when data is clean or the signal is weak, soften it for systematic "
                               "errors, ignore it when data is dirty and the signal is strong."),
    ("Measure before you trust: ", "one audit bit from 10% of users shows how dirty the data is."),
]
text(s, 1.6, 3.8, 19.0, 6.6, [[("—  ", {"bold": True, "color": MAROON}), (a, {"bold": True, "color": MAROON}),
                               (b, {})] for a, b in lines], size=32, space_after=36)
notes(s, "To sum up, three points.\n\n"
         "One: using the rule at the server is free, and it cuts the error by about half on clean data.\n\n"
         "Two: where to use the rule depends on data quality. Enforce it when the data is clean or the signal is weak. "
         "Soften it when errors are systematic. And ignore it when the data is dirty and the signal is strong.\n\n"
         "Three: measure before you trust. One audit bit from ten percent of the users is enough to see how dirty "
         "the data is.")

# =====================================================================
# 18. Thank you (template slide) and 19. backup references
# =====================================================================
notes(THANKS_SLIDE, "Thank you for listening. I am happy to take any questions.")
s = new_slide("Backup · References", "Works cited in this talk")
refs = [
    "[1] Ú. Erlingsson, V. Pihur, A. Korolova. RAPPOR: Randomized aggregatable privacy-preserving ordinal response. "
    "CCS 2014.",
    "[2] T. Wang, J. Blocki, N. Li, S. Jha. Locally differentially private protocols for frequency estimation. "
    "USENIX Security 2017.",
    "[3] Z. Zhang, T. Wang, N. Li, S. He, J. Chen. CALM: Consistent adaptive local marginal for marginal release "
    "under LDP. CCS 2018.",
    "[4] T. Wang, B. Ding, J. Zhou, C. Hong, Z. Huang, N. Li, S. Jha. Answering multi-dimensional analytical queries "
    "under local differential privacy. SIGMOD 2019.",
    "[5] H. H. Arcolezi, S. Gambs, J.-F. Couchot, C. Palamidessi. On the risks of collecting multidimensional data "
    "under local differential privacy. PVLDB 16, 2023.",
    "[6] M. Hay, V. Rastogi, G. Miklau, D. Suciu. Boosting the accuracy of differentially private histograms "
    "through consistency. PVLDB 3, 2010.",
    "[7] T. Wang, M. Lopuhaä-Zwakenberg, Z. Li, B. Škorić, N. Li. Locally differentially private frequency "
    "estimation with consistency. NDSS 2020.",
    "[8] R. McKenna, R. K. Maity, A. Mazumdar, G. Miklau. A workload-adaptive mechanism for linear queries under "
    "local differential privacy. PVLDB 13, 2020.",
    "[9] S. Krishnan, J. Wang, M. J. Franklin, K. Goldberg, T. Kraska. PrivateClean: Data cleaning and differential "
    "privacy. SIGMOD 2016.",
    "[10] C. Ge, S. Mohapatra, X. He, I. F. Ilyas. Kamino: Constraint-aware differentially private data synthesis. "
    "PVLDB 14, 2021.",
    "[11] Computing inconsistency measures under differential privacy. arXiv:2502.11009, 2025.",
    "[12] T. Rekatsinas, X. Chu, I. F. Ilyas, C. Ré. HoloClean: Holistic data repairs with probabilistic inference. "
    "PVLDB 10, 2017.",
    "[13] P. C. Arocena, B. Glavic, G. Mecca, R. J. Miller, P. Papotti, D. Santoro. Messing up with BART: Error "
    "generation for evaluating data-cleaning algorithms. PVLDB 9, 2015.",
    "[14] X. Chu, I. F. Ilyas, P. Papotti. Holistic data cleaning: Putting violations into context. ICDE 2013.",
]
text(s, 0.9, 2.9, 9.9, 7.7, refs[:7], size=17, space_after=10)
text(s, 11.4, 2.9, 9.9, 7.7, refs[7:], size=17, space_after=10)
notes(s, "Backup slide with the references. Show it only if someone asks about related work.")

# move the thank-you slide to just before the backup slide
thanks_id = next(sid for sid in sld_ids if prs.part.related_part(sid.rId) is THANKS_SLIDE.part)
sld_ids.remove(thanks_id)
sld_ids.insert(len(sld_ids) - 1, thanks_id)

prs.save(OUT)
words = sum(len(sl.notes_slide.notes_text_frame.text.split()) for sl in prs.slides if sl.has_notes_slide)
print("saved", os.path.abspath(OUT), "slides:", len(prs.slides), "script words:", words)
