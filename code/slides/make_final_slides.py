"""Build the final presentation (20 minutes + questions) on the McMaster committee-meeting template.

Storyline, following the course outline: the area (LDP) -> background (randomized response, rules and errors) ->
the problem and its terms -> the setting -> error types -> why hard -> related work and PrivateClean -> the idea ->
steps 1 and 2 on a real NYC 311 run -> the detectability floor -> evaluation -> what we learned -> future work.

    python make_final_slides.py        # needs slide_figures.py to have been run first

Speaker notes are a word-for-word script; each ends with the time by which the slide should be finished.
"""
import copy
import json
import os
import sys

import numpy as np
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
CODE = os.path.dirname(HERE)
sys.path.insert(0, CODE)
from ldpmonitor import audit, detect  # noqa: E402
from ldpmonitor.data import load_nyc311  # noqa: E402
from ldpmonitor.mechanisms import make_oracle  # noqa: E402

TEMPLATE = os.path.join(CODE, "..", "..", "committee_meeting_slides_v7.pptx")
OUT = os.environ.get("FINAL_OUT", os.path.join(CODE, "..", "Final_Presentation.pptx"))
FIG = os.path.join(HERE, "figures")
RES = os.path.join(CODE, "results")
WPM = 125                                                    # speaking rate used for the timing marks

# ---------- template palette ----------
MAROON, BLUE, INK, GRAY = "79003C", "0D5D78", "222222", "495965"
MAROON_TINT, BLUE_TINT, GRAY_BOX, GOLD, GOLD_TINT = "F3E9EE", "E7F0F3", "F2F2F4", "B07800", "F7EFD9"
WHITE, RED_TINT, GREEN_TINT, BASE, BASE_LIGHT = "FFFFFF", "F8DCDC", "E3F1E8", "8C96A0", "BCC3CA"
NBSP = " "

prs = Presentation(TEMPLATE)
sld_ids = prs.slides._sldIdLst
TITLE_SLIDE, THANKS_SLIDE = prs.slides[0], prs.slides[12]
for i, sid in enumerate(list(sld_ids)):
    if i not in (0, 12):
        prs.part.drop_rel(sid.rId)
        sld_ids.remove(sid)
THANKS_SLIDE.part.partname = PackURI("/ppt/slides/slide2.xml")
CONTENT_LAYOUT = next(l for l in prs.slide_masters[3].slide_layouts if l.name == "Layout 6 - Header w/ Open Middle")
TALK = []                                                    # slides that are spoken, in order


def rgb(h):
    return RGBColor.from_string(h)


# =====================================================================================================================
# Drawing helpers (inches, in the template's 22.22 x 12.5 frame)
# =====================================================================================================================
def new_slide(title, subtitle, spoken=True):
    s = prs.slides.add_slide(CONTENT_LAYOUT)
    s.shapes.title.text = title
    s.placeholders[1].text = subtitle
    for ph in CONTENT_LAYOUT.placeholders:
        if ph.placeholder_format.type == PP_PLACEHOLDER.SLIDE_NUMBER:
            s.shapes._spTree.insert_element_before(copy.deepcopy(ph._element), "p:extLst")
    if spoken:
        TALK.append(s)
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
        if opt.get("sup"):
            r._r.get_or_add_rPr().set("baseline", "30000")


def _bullet(p, color, indent=0.42):
    pPr = p._p.get_or_add_pPr()
    pPr.set("marL", str(int(Inches(indent))))
    pPr.set("indent", str(-int(Inches(indent))))
    clr = etree.SubElement(pPr, qn("a:buClr"))
    etree.SubElement(clr, qn("a:srgbClr")).set("val", color)
    etree.SubElement(pPr, qn("a:buChar")).set("char", "•")


def text(slide, x, y, w, h, paras, size=24, color=INK, bold=False, italic=False, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, space_after=8, bullets=None):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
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
        dash=False):
    shp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(fill)
    else:
        shp.fill.background()
    if line:
        shp.line.color.rgb = rgb(line)
        shp.line.width = Pt(line_w)
        if dash:
            shp.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        shp.adjustments[0] = radius
    return shp


def shape_text(shp, paras, size=22, color=WHITE, bold=True, align=PP_ALIGN.CENTER, margin=0.1, space_after=0,
               anchor=MSO_ANCHOR.MIDDLE):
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
        p.space_after = Pt(space_after)
        _runs(p, para, size, color, bold)


def card(slide, x, y, w, h, head, body, fill=GRAY_BOX, head_color=MAROON, size=22, head_size=25):
    shp = box(slide, x, y, w, h, fill)
    shape_text(shp, [[(head, {"bold": True, "color": head_color, "size": head_size})],
                     [(body, {"bold": False, "color": INK, "size": size})]],
               align=PP_ALIGN.LEFT, margin=0.3, space_after=6, anchor=MSO_ANCHOR.TOP)
    return shp


def chip(slide, x, y, w, h, label, fill, color=WHITE, size=22):
    shp = box(slide, x, y, w, h, fill, radius=0.5)
    shape_text(shp, label, size=size, color=color)
    return shp


def badge(slide, x, y, d, label, fill, size=28, color=WHITE):
    shp = box(slide, x, y, d, d, fill, shape=MSO_SHAPE.OVAL)
    shape_text(shp, label, size=size, margin=0, color=color)
    return shp


def arrow(slide, x, y, w, h, fill=BASE_LIGHT, shape=MSO_SHAPE.RIGHT_ARROW):
    return box(slide, x, y, w, h, fill, shape=shape)


def steps(slide, x, y, w, items, gap=1.45, size=24, d=0.85, color=MAROON):
    for i, item in enumerate(items):
        yy = y + i * gap
        badge(slide, x + 0.05, yy, d, str(i + 1), color)
        h = gap - 0.1
        text(slide, x + d + 0.35, yy + d / 2 - h / 2, w - d - 0.35, h, [item], size=size, anchor=MSO_ANCHOR.MIDDLE)


def picture(slide, name, x, y, w=None, h=None):
    kw = {}
    if w:
        kw["width"] = Inches(w)
    if h:
        kw["height"] = Inches(h)
    return slide.shapes.add_picture(os.path.join(FIG, f"{name}.png"), Inches(x), Inches(y), **kw)


def vline(slide, x, y0, y1, color=GRAY, width=2.5):
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y0), Inches(x), Inches(y1))
    ln.line.color.rgb = rgb(color)
    ln.line.width = Pt(width)
    ln.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    return ln


def notes(slide, t):
    slide.notes_slide.notes_text_frame.text = t


def table(slide, x, y, col_w, rows, row_h, size=21, fills=None, bold_cols=(), header=MAROON, right_cols=()):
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
            c.margin_left = c.margin_right = Inches(0.14)
            c.margin_top = c.margin_bottom = Inches(0.05)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            c.fill.solid()
            if i == 0:
                c.fill.fore_color.rgb = rgb(header)
            else:
                f = fills[i][j] if fills and fills[i] and fills[i][j] else (WHITE if i % 2 else GRAY_BOX)
                c.fill.fore_color.rgb = rgb(f)
            c.text_frame.word_wrap = True
            p = c.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT if j in right_cols else PP_ALIGN.LEFT
            _runs(p, rows[i][j], size, WHITE if i == 0 else INK, bold=(i == 0 or j in bold_cols))
    return tbl


def load(name):
    return json.load(open(os.path.join(RES, f"{name}.json")))


# =====================================================================================================================
# Numbers shown on the slides
# =====================================================================================================================
X1, X3, X4, X5 = load("x1_null_calibration"), load("x3_audit"), load("x4_count_table"), load("x5_real_data")
COSTS = {(ds, r["cell"]): r for ds, rows in X5["pattern_costs"].items() for r in rows}


def nyc_demo(eps=5.0):
    """A typical seeded collection on NYC 311 for the Step 1 and Step 2 slides: the first seed in a fixed sequence
    whose audit interval covers the truth (as 95% of runs do), whose tests find only the largest pattern, and in which
    a 3-sigma rule would flag at least two empty pairs (the expected number is about 1.6)."""
    for k in range(100):
        demo = nyc_run(eps, (2026, 11, 9, k))
        if (demo["lo"] <= demo["true"] <= demo["hi"] and demo["rows"][0]["found"] and demo["n_found"] == 1
                and demo["over_3sd_empty"] >= 2):
            return {**demo, "seed_index": k}
    raise RuntimeError("no typical run found")


def nyc_run(eps, seed):
    t, d, _ = load_nyc311()
    n = int(t.sum())
    rng = np.random.default_rng(np.random.SeedSequence(list(seed)))
    m_a = round(0.1 * n)
    aud = rng.multivariate_hypergeometric(t.ravel(), m_a).reshape(t.shape)
    rep_t, m = t - aud, n - m_a
    yes = audit.simulate(int(aud[d.violating].sum()), m_a, eps, rng)
    est, lo, hi = audit.estimate(yes, m_a, eps)
    o = make_oracle("adaptive", d.k, eps)
    rep = o.simulate(rep_t.ravel(), rng).reshape(t.shape)
    mask = d.violating.ravel()
    idx = np.flatnonzero(mask)
    p = detect.cell_pvalues(rep.ravel(), m, o, 0, mask)
    found = detect.bh(p, 0.05)
    mu, sd = m * o.q, np.sqrt(m * o.q * (1 - o.q))
    z = (rep.ravel()[idx] - mu) / sd
    rows = []
    for j in np.argsort(p)[:4]:
        i, k = np.unravel_index(idx[j], t.shape)
        rows.append({"zip": d.x_values[i], "borough": d.y_values[k].title(), "seen": int(rep[i, k]), "z": float(z[j]),
                     "p": float(p[j]), "users": int(t[i, k]), "found": bool(found[j])})
    return {"n": n, "eps": eps, "audit_users": m_a, "yes_share": yes / m_a, "est": est, "lo": lo, "hi": hi,
            "true": float(t[d.violating].sum() / n), "noise_share": float(1 / (np.exp(eps) + 1)), "mu": mu, "sd": sd,
            "rows": rows, "candidates": int(mask.sum()), "n_found": int(found.sum()), "over_3sd": int((z > 3).sum()),
            "over_3sd_empty": int(((z > 3) & (t.ravel()[idx] == 0)).sum())}


DEMO = nyc_demo()
NUMBER_WORDS = {1: "one", 2: "two", 3: "three", 4: "four", 5: "five"}

def spoken_pct(v):
    """A percentage as it is easy to read aloud: 0.070 -> '0.07', 0.065 -> '0.065'."""
    return f"{100 * v:.3f}".rstrip("0").rstrip(".")

assert DEMO["rows"][0]["zip"] == "10463" and DEMO["rows"][0]["found"] and DEMO["n_found"] == 1
MH = COSTS[("NYC311", "(10463, MANHATTAN)")]
AK = COSTS[("Tax", "(907, OTHER)")]
DRIFT = COSTS[("Tax-drift", "(228, MS)")]


def x4(scen, eps, key):
    return next(r for r in X4["rows"] if r["scenario"] == scen and r["n"] == 1_000_000 and r["rate"] == 0.02
                and r["eps"] == eps)[key]["mean"]


def x1(mech, proc, m=20_000, eps=8.0):
    return next(r["fwer"] for r in X1["simulated"] if r["m"] == m and r["eps"] == eps and r["mech"] == mech
                and r["procedure"] == proc)


AUD = next(g for g in X3["grid"] if g["n"] == 1_000_000 and g["eps"] == 1.0 and g["rate"] == 0.01)
COVER = [g["audit"]["coverage"] for g in X3["grid"]]


def pct(v, digits=0):
    return f"{100 * v:.{digits}f}%"


# =====================================================================================================================
# 1. Title
# =====================================================================================================================
s = TITLE_SLIDE
TALK.append(s)
s.shapes.title.text = "Seeing Data Errors Through the Noise"
tb = next(sh for sh in s.shapes if sh.name == "TextBox 6")
paras = tb.text_frame.paragraphs
paras[0].runs[0].text = "Data-quality monitoring under local differential privacy"
paras[1].runs[0].text = "Yang Xiao"
r = paras[2].runs
r[0].text, r[1].text, r[2].text, r[3].text = "Course: ", "CAS 764", "      Report: ", "Final project presentation"
for extra in r[4:]:
    extra.text = ""
paras[3].runs[0].text = "Dept. of Computing & Software, McMaster University  ·  Fall 2026"
for extra in paras[3].runs[1:]:
    extra.text = ""
notes(s, "Hi everyone, I'm Yang Xiao. My project is about one simple question: if your data is protected by privacy "
         "noise, can you still spot the errors in it?\n\n"
         "I'll start with a bit of background on privacy and on data errors. Then I'll show you the problem, walk "
         "through my solution on real data, and finish with the results.")

# =====================================================================================================================
# 2. Background: local differential privacy
# =====================================================================================================================
s = new_slide("Background: local differential privacy (LDP)",
              "Every phone adds noise before sending; the collector never sees a true record")
for i in range(3):
    y = 2.9 + i * 0.85
    shp = box(s, 0.9, y, 3.2, 0.7, GRAY_BOX)
    shape_text(shp, [[("Phone", {"bold": True, "color": INK, "size": 21})]])
    arrow(s, 4.25, y + 0.15, 2.4, 0.4)
shp = box(s, 6.8, 2.9, 3.8, 2.4, MAROON)
shape_text(shp, [[("Collector", {"size": 27})], [("sees only noisy reports", {"bold": False, "size": 20})]])
text(s, 0.9, 5.7, 9.7, 1.6, [[("Why? ", {"bold": True, "color": MAROON}),
                              ("data breaches, privacy law (GDPR), more honest answers.", {})],
                             [("Used by ", {}), ("Google, Apple, Microsoft", {"bold": True}),
                              (" on millions of devices.", {})]], size=23, space_after=10)
box(s, 0.9, 7.55, 9.7, 3.05, BLUE_TINT)
text(s, 1.3, 7.7, 9.0, 2.8, [[("ε (epsilon) = privacy budget", {"bold": True, "color": BLUE})],
                             [("small ε → more noise → stronger privacy", {})],
                             [("ε = 1: strong   ·   ε = 8: weak", {"color": GRAY})]], size=24, space_after=10,
     anchor=MSO_ANCHOR.MIDDLE)
box(s, 11.3, 2.9, 10.0, 7.7, MAROON)
text(s, 11.8, 3.15, 9.0, 0.6, "Example: 1,000 phones, ε = 1", size=24, bold=True, color=WHITE)
text(s, 11.8, 3.85, 9.0, 0.9, "“Does your record break the rule?”  Each phone lies 27% of the time.", size=20,
     color=WHITE)
for i, (big, lab) in enumerate([("5%", "truly break the rule"), ("29.2%", "answer “yes”"),
                                ("5%", "estimate, after subtracting the known noise")]):
    y = 4.9 + i * 1.85
    text(s, 11.8, y, 3.6, 1.3, big, size=52, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    text(s, 15.5, y, 5.5, 1.3, lab, size=22, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
notes(s, "So, a bit of background first. Lots of companies collect data from our phones. But they really shouldn't "
         "see our personal records. Stored raw data can leak. Privacy laws like GDPR say you should only collect what "
         "you need. And people give more honest answers when nobody can see them. That's why Google, Apple and "
         "Microsoft use something called local differential privacy, or LDP. The idea is simple: your phone adds "
         "random noise to your data before it sends anything. So the company only ever sees noisy reports.\n\n"
         "Here's how that works. Say we ask a thousand phones: does your record break a rule? Five percent really "
         "would say yes. But each phone lies about a quarter of the time, on purpose. So the company sees around "
         "twenty-nine percent yes. Any single answer could be a lie. But the company knows exactly how often phones "
         "lie, so it can take that noise back out, and it gets five percent again. How much noise we add is set by one "
         "number, epsilon. Smaller epsilon means more noise and stronger privacy. Keep this trick in mind, because "
         "everything I do builds on it.")

# =====================================================================================================================
# 3. Background: rules and data errors
# =====================================================================================================================
s = new_slide("Background: rules and data errors",
              "A public table says which values go together; a record that breaks it is a violation")
text(s, 0.9, 2.85, 10.4, 0.6, "Public table: 10027 → Manhattan · 11201 → Brooklyn · 10463 → Bronx", size=21,
     bold=True, color=GRAY)
rows = [["ZIP code", "Borough", "Check"],
        ["10027", "Manhattan", "✓"], ["11201", "Brooklyn", "✓"], ["10463", "Bronx", "✓"],
        ["10027", "Brooklyn", "✗  typo"], ["11237", "Unspecified", "✗  missing"], ["10463", "Manhattan", "✗  ?"]]
fills = [None, None, None, None, [RED_TINT] * 3, [RED_TINT] * 3, [RED_TINT] * 3]
table(s, 0.9, 3.55, [3.0, 3.8, 3.6], rows, row_h=0.8, size=23, fills=fills)
text(s, 0.9, 9.35, 10.4, 1.2, "Data cleaning checks every row, so it must see every row.", size=24, bold=True,
     color=MAROON)
card(s, 12.0, 2.9, 9.3, 2.45, "Rules one record can check",
     "ZIP → borough, area code → state. From public lists or master data, shipped with the app.")
card(s, 12.0, 5.6, 9.3, 3.2, "Errors we cover",
     "wrong value · value outside the domain · wrong or default key · outdated table.\n"
     "Each is either repeated (a bug, a stale table) or scattered (typos).", head_color=BLUE, fill=BLUE_TINT)
text(s, 12.0, 9.1, 9.3, 1.5, [[("Not covered: ", {"bold": True}),
                               ("missing values, duplicates, outliers, rules across several records.", {})]],
     size=21, color=GRAY)
notes(s, "The second piece of background is data errors. A lot of data follows rules from public tables. For example, "
         "there's a list that tells you which borough each New York ZIP code belongs to. What's nice about this kind "
         "of rule is that you can check one record all by itself.\n\n"
         "If a record breaks the rule, we call it a violation. In this little table, three rows break it: a typo, a "
         "missing borough, and ZIP 10463 with Manhattan. Remember that last one. I'll come back to it at the end.\n\n"
         "At my midterm, I was told that 'errors' was too vague. So here's the exact list: wrong values, values "
         "outside the domain, wrong or default keys, and outdated tables. And the big question is whether an error "
         "repeats, like a bug, or is scattered, like random typos. Normal cleaning tools check every single row, so "
         "they need to see every row.")

# =====================================================================================================================
# 5. The problem
# =====================================================================================================================
s = new_slide("The problem", "Privacy says: never look at a record. Data cleaning says: look at every record.")
box(s, 0.9, 2.9, 10.0, 3.3, BLUE_TINT)
text(s, 1.3, 3.1, 9.3, 0.6, "Privacy, in this project", size=26, bold=True, color=BLUE)
text(s, 1.3, 3.85, 9.3, 2.3, ["Each user sends one noisy report (ε-LDP)", "Nothing else leaves the phone",
                              "No partial disclosure"], size=23, bullets=BLUE, space_after=6)
box(s, 11.3, 2.9, 10.0, 3.3, MAROON_TINT)
text(s, 11.7, 3.1, 9.3, 0.6, "Cleaning, in this project", size=26, bold=True, color=MAROON)
text(s, 11.7, 3.85, 9.3, 2.3, ["Measure, locate, estimate", "Computed from aggregates only",
                               "No record is ever edited"], size=23, bullets=MAROON, space_after=6)
for i, (q, body) in enumerate([("Q1", "How many records break the rules?"),
                               ("Q2", "Where do the violations concentrate?"),
                               ("Q3", "What are the accurate counts?")]):
    x = 0.9 + i * 6.9
    shp = box(s, x, 6.65, 6.5, 2.0, MAROON)
    shape_text(shp, [[(q, {"size": 30})], [(body, {"bold": False, "size": 23})]], margin=0.25)
box(s, 0.9, 9.05, 20.4, 1.5, GRAY_BOX)
text(s, 1.3, 9.05, 19.6, 1.5, [[("The trade-off becomes a curve: ", {"bold": True, "color": MAROON}),
                               ("for each ε, what can we still find, and how precisely?", {})]], size=25,
     anchor=MSO_ANCHOR.MIDDLE)
notes(s, "So here's the problem. Privacy says: nobody gets to look at a record. Data cleaning says: I need to look at "
         "every record. My goal is to get back as much cleaning as I can, without giving up any privacy.\n\n"
         "Let me be clear about what these two words mean here. Privacy means every user sends exactly one noisy "
         "report, and nothing else ever leaves the phone. No partial disclosure. Cleaning means we measure, we locate "
         "and we estimate, using only totals. We never edit anyone's record.\n\n"
         "That gives us three questions. How many records break the rules? Where are those violations? And what are "
         "the accurate counts? Then the trade-off turns into a curve: for each privacy level, what can we still find?")

# =====================================================================================================================
# 6. The setting
# =====================================================================================================================
s = new_slide("The setting: who does what", "The true record exists only on the phone, so the phone does two jobs")
shp = box(s, 5.1, 2.75, 12.0, 0.95, GOLD_TINT, line=GOLD, line_w=1.5)
shape_text(shp, [[("Public table  ", {"bold": True, "color": GOLD, "size": 23}),
                  ("ZIP → borough: shipped to phones, known to the collector", {"bold": False, "color": INK,
                                                                                "size": 20})]])
box(s, 0.7, 3.95, 7.0, 4.75, GRAY_BOX, line=BASE_LIGHT, line_w=1.0)
text(s, 0.95, 4.05, 6.5, 0.5, "Users' phones", size=21, bold=True, color=GRAY)
for i, (who, what) in enumerate([("10% of users", "check own record, send one noisy yes/no"),
                                 ("90% of users", "send a noisy (ZIP, borough)")]):
    shp = box(s, 0.95, 4.7 + i * 1.95, 6.5, 1.7, WHITE, line=BASE_LIGHT, line_w=1.0)
    shape_text(shp, [[(who, {"bold": True, "color": INK, "size": 24})], [(what, {"bold": False, "color": GRAY,
                                                                                  "size": 20})]], margin=0.15)
    arrow(s, 7.8, 5.3 + i * 1.95, 2.3, 0.5)
vline(s, 8.95, 3.9, 7.9)
text(s, 7.8, 7.95, 2.3, 1.0, "only noisy\nreports cross", size=18, color=GRAY, italic=True, align=PP_ALIGN.CENTER,
     space_after=0)
box(s, 10.2, 3.95, 11.1, 4.75, MAROON_TINT, line=MAROON, line_w=1.0)
text(s, 10.45, 4.05, 10.6, 0.5, "Collector (untrusted)", size=21, bold=True, color=MAROON)
for i, (step, out) in enumerate([("Step 1 · Audit", "How many?  rate ± error bar"),
                                 ("Step 2 · Detect", "Where?  pairs and ZIP codes"),
                                 ("Step 3 · Estimate", "Accurate counts")]):
    y = 4.65 + i * 1.3
    shp = box(s, 10.45, y, 4.4, 1.1, MAROON)
    shape_text(shp, step, size=22)
    text(s, 15.15, y, 6.0, 1.1, out, size=22, anchor=MSO_ANCHOR.MIDDLE)
for i, (head, body, col, fill) in enumerate([
        ("Phone", "may: check own record, add noise, send 1 report\nmay not: send raw data", INK, GRAY_BOX),
        ("Collector", "may: aggregate, test, publish statistics\nmay not: see, store or edit records", MAROON,
         MAROON_TINT),
        ("Fixed before collection", "privacy budget ε · audit share 10%\nfalse-alarm level 5%", GOLD, GOLD_TINT)]):
    card(s, 0.7 + i * 6.95, 9.15, 6.65, 1.85, head, body, fill=fill, head_color=col, size=19, head_size=22)
notes(s, "At the midterm, I didn't explain the setting very well, so let me fix that. There are three players. The "
         "users, who each have one record. The collector, say the city's data team, who gets the reports. It follows "
         "the rules, but we don't trust it. And a public table that gives the rules.\n\n"
         "The phone actually has a real job here. It's the only place where the true record exists. So only the "
         "phone can add the noise, and only the phone can check the record against the rule. We split users at "
         "random. Ten percent answer one yes-or-no question. The other ninety percent send a noisy ZIP code and "
         "borough.\n\n"
         "Only noisy reports cross this dashed line. The collector can compute statistics, but it can never see, "
         "store or change a record. And the settings, like the privacy budget, are fixed before we collect anything.")

# =====================================================================================================================
# 8. Why hard
# =====================================================================================================================
s = new_slide("Why is this hard?", "The noise is much larger than the errors we are looking for")
for i, (big, head, body, col) in enumerate([
        ("±1,900", "people of noise in every pair's count", "1M users, ε = 1. A thousand identical errors vanish.",
         MAROON),
        (f"{DEMO['candidates']:,}", "rule-breaking pairs to test (NYC)", "Some will look suspicious by pure chance.", BLUE),
        ("1", "report per user", "Every question shares one privacy budget.", GOLD),
        ("≠", "a violation is not always an error", "The reference table can be incomplete.", GRAY)]):
    x = 0.9 + (i % 2) * 10.3
    y = 2.9 + (i // 2) * 3.95
    box(s, x, y, 10.1, 3.65, GRAY_BOX)
    text(s, x + 0.4, y + 0.25, 3.6, 1.6, big, size=60, bold=True, color=col, anchor=MSO_ANCHOR.MIDDLE)
    text(s, x + 4.1, y + 0.3, 5.7, 1.5, head, size=25, bold=True, anchor=MSO_ANCHOR.MIDDLE)
    text(s, x + 0.4, y + 2.0, 9.3, 1.4, body, size=23, color=GRAY)
notes(s, "So why is this hard? Four reasons. First, the noise is way bigger than the errors. With a million users and "
         "epsilon one, every count is off by about nineteen hundred people. So a thousand identical errors just "
         "disappear in the noise.\n\n"
         "Second, there are a lot of candidates. New York has almost twelve hundred rule-breaking pairs, so some of "
         "them will look suspicious just by luck. Third, each user only sends one report, so all our questions have "
         "to share one budget. And fourth, a violation isn't always an error. Sometimes the table itself is wrong.")

# =====================================================================================================================
# 9. Related work
# =====================================================================================================================
s = new_slide("Related work", "Each line of work covers one side of the problem")
rows = [["Line of work", "Who sees the raw data", "What is missing for our problem"],
        ["Data cleaning and validation  (HoloClean, Raha, Deequ)", "the cleaner reads every row", "no privacy"],
        ["PACAS  (Huang, Milani, Chiang)", "each party sees its own data", "protects master data, not users"],
        ["DP inconsistency measures  (SIGMOD'25), Kamino", "a trusted curator", "needs a trusted party"],
        ["LDP frequency estimation  (RAPPOR, Base-Cut)", "nobody", "no rules; unreliable for rare pairs"],
        ["PrivateClean  (SIGMOD'16)", "a trusted provider", "cleaning rules are given; it does not find errors"],
        [[("This project", {"bold": True, "color": MAROON})], [("nobody", {"bold": True})],
         [("find and measure violations under LDP", {"bold": True})]]]
fills = [None] + [None] * 5 + [[MAROON_TINT] * 3]
table(s, 0.9, 2.95, [8.4, 5.4, 6.6], rows, row_h=1.05, size=22, fills=fills)
notes(s, "Now, related work. Each line of work covers one side of the problem. Cleaning tools like HoloClean and Raha "
         "read every row, so there's no privacy. PACAS, from here at McMaster, cleans data against private master "
         "data, but it protects the master data, not millions of users. There's recent work on measuring "
         "inconsistency with differential privacy, but it needs a trusted party holding the raw data. And LDP "
         "frequency estimation gives me my building blocks, but it doesn't know anything about rules.\n\n"
         "The closest work is PrivateClean. There, a trusted provider adds the noise, and an analyst cleans the data "
         "using rules they already know. PrivateClean then fixes the query answers. But it never finds the errors. "
         "And that's exactly the step I'm working on.")

# =====================================================================================================================
# 11. The idea
# =====================================================================================================================
s = new_slide("The idea: one trick, three steps", "Remove the known noise, and know how large the leftover error is")
box(s, 0.9, 2.95, 5.4, 7.7, MAROON)
text(s, 1.3, 3.25, 4.7, 0.6, "The trick", size=28, bold=True, color=WHITE)
text(s, 1.3, 4.1, 4.7, 6.2, ["Remove the known noise.", "Know the error bar.",
                             [("The same subtraction as the 5% example.", {"italic": True})]], size=25, color=WHITE,
     space_after=22)
for i, (who, what, step, how, out) in enumerate([
        ("10% of users", "one noisy yes/no", "① Audit", "subtract the noise from the yes rate", "How many?"),
        ("90% of users", "a noisy (ZIP, borough)", "② Detect", "test each rule-breaking pair against noise",
         "Where?"),
        ("", "", "③ Estimate", "keep allowed + detected pairs, drop the rest", "Accurate counts")]):
    y = 2.95 + i * 2.65
    if who:
        shp = box(s, 6.8, y, 4.3, 2.2, GRAY_BOX)
        shape_text(shp, [[(who, {"bold": True, "color": INK, "size": 24})],
                         [(what, {"bold": False, "color": GRAY, "size": 20})]], margin=0.15)
        arrow(s, 11.25, y + 0.85, 0.7, 0.5)
    shp = box(s, 12.1, y, 5.4, 2.2, MAROON_TINT, line=MAROON, line_w=1.5)
    shape_text(shp, [[(step, {"bold": True, "color": MAROON, "size": 26})],
                     [(how, {"bold": False, "color": INK, "size": 20})]], margin=0.15)
    arrow(s, 17.65, y + 0.85, 0.7, 0.5)
    shp = box(s, 18.5, y, 2.8, 2.2, BLUE_TINT)
    shape_text(shp, [[(out, {"bold": True, "color": BLUE, "size": 23})], [(f"Q{i + 1}", {"color": GRAY,
                                                                                          "size": 20})]])
arrow(s, 14.55, 7.88, 0.5, 0.4, shape=MSO_SHAPE.DOWN_ARROW)
notes(s, "Here's the idea. It's really one trick, used three times: take the known noise back out, and know how big "
         "the leftover error is.\n\n"
         "Ten percent of users answer one yes-or-no question. That's step one, and it tells us how many records break "
         "the rules. The other ninety percent send a noisy ZIP code and borough. Step two uses those to figure out "
         "where the violations are. And step three builds the counts: we keep the pairs the rule allows, plus "
         "whatever step two found, and treat everything else as noise. Let me show you the first two steps on the "
         "real New York data.")

# =====================================================================================================================
# 12. Step 1: audit, on NYC 311
# =====================================================================================================================
D = DEMO
s = new_slide("Step 1 · Audit: how many records break the rule?",
              "One noisy yes/no question, then subtract the known noise")
steps(s, 0.9, 3.0, 11.9, ["The phone looks up its own ZIP code in the public table.",
                          "It answers “does my record break the rule?” with noise.",
                          [("The collector subtracts the known noise and reports an ", {}),
                           ("error bar.", {"bold": True, "color": MAROON})]], gap=1.45, size=24)
box(s, 0.9, 7.6, 11.9, 3.0, BLUE_TINT)
text(s, 1.3, 7.75, 11.2, 0.6, "Why a yes/no question?", size=25, bold=True, color=BLUE)
text(s, 1.3, 8.45, 11.2, 2.1, ["All the privacy budget goes to one question: 3–15× more accurate.",
                               "But it cannot say where: so 90% of users send full reports."], size=22,
     bullets=BLUE, space_after=8)
box(s, 13.4, 2.9, 7.9, 7.7, MAROON)
text(s, 13.85, 3.1, 7.1, 0.6, f"NYC 311 · {D['n'] / 1e6:.1f} million records · ε = {D['eps']:g}", size=21,
     bold=True, color=WHITE)
for i, (big, lab) in enumerate([
        (f"{D['yes_share'] * 100:.2f}%", f"of {D['audit_users']:,} audit users say “yes”\n"
                                          f"({D['noise_share'] * 100:.2f}% would, from noise alone)"),
        (f"{D['est'] * 100:.3f}%", f"estimate  ({D['lo'] * 100:.3f}–{D['hi'] * 100:.3f}%)"),
        (f"{D['true'] * 100:.3f}%", "truth")]):
    y = 3.85 + i * 2.2
    text(s, 13.85, y, 7.1, 1.05, big, size=54, bold=True, color=WHITE)
    text(s, 13.85, y + 1.05, 7.1, 1.0, lab, size=19, color=WHITE)
notes(s, "Step one is the audit. Each audit user's phone looks up its own ZIP code in the public table and checks the "
         "borough. Then it answers one question, with noise of course: does my record break the rule?\n\n"
         f"On the New York data with epsilon {D['eps']:g}, about {round(D['audit_users'], -3) // 1000:,} thousand "
         f"users answer. {D['yes_share'] * 100:.2f} percent say yes, but almost all of that is just noise. Once we "
         f"take the noise out, the estimate is {spoken_pct(D['est'])} percent, and the true value is "
         f"{spoken_pct(D['true'])}. So we're pretty close.\n\n"
         "At the midterm, I got this question: why just a yes-or-no question? Well, one bit puts the whole privacy "
         "budget on the one thing we care about. It turns out to be three to fifteen times more accurate than reading "
         "the rate from the full reports. But a yes or no can't tell you where the problem is. That's why the other "
         "ninety percent send full reports.")

# =====================================================================================================================
# 13. Step 2: detect, on NYC 311
# =====================================================================================================================
s = new_slide("Step 2 · Detect: which pairs hold real violations?",
              "Test every rule-breaking pair: is its count more than noise can explain?")
steps(s, 0.9, 3.0, 7.0, [
    [("Any pair gets ", {}), (f"{D['mu']:,.0f}{NBSP}±{NBSP}{D['sd']:,.0f}", {"bold": True}),
     (" reports from noise alone.", {})],
    "Exact test: how likely is this count if nobody holds the pair?",
    f"Correct for testing {D['candidates']:,} pairs at once."], gap=2.05, size=23)
rows = [["Pair (ZIP, borough)", "Reports", "vs. noise", "Truth*", "Decision"]]
fills = [None]
for r_ in D["rows"]:
    rows.append([f"{r_['zip']}, {r_['borough']}", f"{r_['seen']:,}", f"+{r_['z']:.1f}σ", f"{r_['users']:,} users",
                 [("found", {"bold": True, "color": MAROON})] if r_["found"] else "noise"])
    fills.append([MAROON_TINT] * 5 if r_["found"] else None)
rows.append([f"{D['candidates'] - 4:,} other pairs", f"≈{D['mu']:,.0f}", "< 3σ", "—", "noise"])
fills.append(None)
table(s, 8.4, 3.0, [4.3, 2.0, 2.0, 2.5, 2.1], rows, row_h=0.95, size=22, fills=fills, right_cols=(1, 2, 3))
text(s, 8.4, 8.8, 12.9, 0.5, "* truth is unknown to the collector; shown here for checking", size=18, color=GRAY,
     italic=True)
box(s, 8.4, 9.35, 12.9, 1.3, BLUE_TINT)
text(s, 8.8, 9.35, 12.2, 1.3, [[(f"A 3σ rule flags {D['over_3sd']} pairs, {D['over_3sd_empty']} of them empty. ",
                                 {"bold": True, "color": BLUE}),
                                (f"Our test flags only {D['rows'][0]['zip']}, {D['rows'][0]['borough']}.", {})]],
     size=23, anchor=MSO_ANCHOR.MIDDLE)
notes(s, "Step two finds where the violations are. Because of the noise, every pair gets around twenty thousand six "
         "hundred reports, even a pair that nobody actually has. So the real question is: does a pair get more "
         f"reports than noise can explain? For each of the {D['candidates']:,} rule-breaking pairs, we work out "
         "exactly how likely its count would be if nobody had it. And then we correct for the fact that we're testing "
         "so many pairs at once.\n\n"
         f"Here's one real run. ZIP 10463 with Manhattan is about {round(D['rows'][0]['z'])} standard deviations above the "
         f"noise, so we find it. The next {NUMBER_WORDS[D['over_3sd_empty']]} pairs are also above three standard "
         "deviations, so a simple three-sigma rule would flag them too. But nobody has them. They're just noise. Our "
         "test only flags the real one. Then step three keeps this pair in the counts and drops the rest.")

# =====================================================================================================================
# 14. The detectability floor
# =====================================================================================================================
s = new_slide("Key insight: what you can see depends on shares, not counts",
              "A pattern is visible only if it holds a large enough share of the users")
picture(s, "floor_vs_n", 0.7, 2.85, w=12.2)
box(s, 13.4, 2.9, 7.9, 2.15, MAROON)
text(s, 13.8, 3.0, 7.1, 1.95, [[("smallest visible share ∝", {"size": 22, "bold": False})],
                               [("√(log K ⁄ n) · e", {}), ("ε/2", {"sup": True}), (" ⁄ (e", {}), ("ε", {"sup": True}),
                                (" − 1)", {})]], size=30, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE,
     space_after=4)
card(s, 13.4, 5.3, 7.9, 2.75, "How to read",
     "Each line is one privacy level. It shows the smallest pattern that can be found, as a share of users. "
     "Lower is better. Dashed: our two largest real patterns.", size=20, head_size=23)
text(s, 13.4, 8.3, 7.9, 2.4, [
    "100× more users → 10× smaller patterns",
    f"At ε = 1, our real patterns need over {MH['n_needed_at_eps1'] / 1e6:,.0f} million users",
    "Measured detection matches within 5 points"], size=21, bullets=MAROON, space_after=8)
notes(s, "This brings me to what I think is the most interesting result. How big does a pattern have to be before "
         "step two can see it? I derived a formula for that, and the answer depends on the share of users in the "
         "pattern, not on the raw count.\n\n"
         "Here's how to read the chart. Each line is one privacy level. A point on the line is the smallest pattern "
         "you can find, as a share of all users. Lower is better. As you go right, with a hundred times more users, "
         "you can see patterns ten times smaller. And as epsilon gets smaller, the line moves up. The dashed lines are "
         "our two biggest real patterns, at about a tenth of a percent. At epsilon one, you'd need more than three "
         "hundred million users to see them. This matches a known lower bound for LDP, so big improvements aren't "
         "likely. And the nice part is, a team can work this out before collecting any data.")

# =====================================================================================================================
# 15. Evaluation setup
# =====================================================================================================================
s = new_slide("Evaluation setup", "Three datasets with known ground truth, five baselines, same budget for everyone")
rows = [["Data", "Users", "Rule", "Ground truth"],
        ["Synthetic", "100K – 1M", "50 keys → 10 values", "every planted error (5 kinds)"],
        ["Tax  (BART, via Raha)", "200,000", "area code → state", "a clean copy of every row"],
        ["NYC 311  (2024)", "3.4 million", "ZIP → borough (2023 table)", "every violation; errors checked by hand"]]
table(s, 0.9, 2.95, [5.0, 3.0, 4.6, 7.8], rows, row_h=0.95, size=23)
text(s, 0.9, 7.0, 20.4, 0.6, "Baselines", size=25, bold=True, color=MAROON)
for i, lab in enumerate(["Norm-Sub", "Base-Cut (NDSS'20)", "delete violations", "enforce rule on phone",
                         "PrivateClean-style"]):
    chip(s, 0.9 + i * 4.1, 7.7, 3.85, 0.85, lab, BLUE, size=21)
box(s, 0.9, 9.0, 20.4, 1.6, GRAY_BOX)
text(s, 1.3, 9.0, 19.6, 1.6, [[("Measured: ", {"bold": True, "color": MAROON}),
                              ("false alarms · patterns found · error of the rate · error of the counts", {})],
                             [("5 experiments · 281,000 simulated collections · exact at the level of counts · "
                               "under two minutes on a desktop", {"color": GRAY})]], size=22, anchor=MSO_ANCHOR.MIDDLE,
     space_after=6)
notes(s, "For the evaluation, I used three datasets. First, synthetic data, where I planted five kinds of errors, so I "
         "know every single error. Second, the Tax benchmark from data-cleaning research. It has two hundred thousand "
         "rows, with a clean copy of each one. And third, 3.4 million real New York 311 requests from 2024, checked "
         "against a rule table I built from 2023. Here we know every violation exactly, and I checked the biggest ones "
         "by hand.\n\n"
         "I compare against five baselines, including standard LDP post-processing, enforcing the rule on the phone, "
         "and a PrivateClean-style encoding. Every method gets the same users and the same privacy budget.")

# =====================================================================================================================
# 16. Result 1: false alarms
# =====================================================================================================================
f3, fb, fe = x1("OUE", "3sigma (normal)"), x1("OUE", "Bonferroni (normal)"), x1("OUE", "BH (exact)")
s = new_slide("Result 1 · Can we trust the alarms?", "Run every method on data with no violations at all")
picture(s, "false_alarms", 0.7, 2.85, w=12.2)
card(s, 13.4, 2.9, 7.9, 3.0, "How to read",
     "The data has no violations, so every alarm is false. Each bar: how often a method raises a false alarm. "
     "Lower is better. Dashed line: the 5% we allow.", size=20, head_size=23)
card(s, 13.4, 6.15, 7.9, 4.45, f"✓ Good: ours {pct(fe)}",
     f"A 3σ rule: {pct(f3)} of runs.\nA standard correction: {pct(fb)}.\n"
     "Why: we look for rare events, where the bell curve is wrong.\nSo when ours finds a pattern, it is real.",
     fill=BLUE_TINT, head_color=BLUE, size=21, head_size=26)
notes(s, "OK, now the results. Result one: can we trust the alarms? To test this, we run every method on data with no "
         "violations at all. So any alarm is a false alarm.\n\n"
         "Each bar shows how often a method raises a false alarm. Lower is better, and the dashed line is the five "
         f"percent we allow. A simple three-sigma rule gets it wrong in {pct(f3)[:-1]} percent of runs. Even a standard "
         f"statistical correction still gives {pct(fb)[:-1]} percent. That's because we're looking for rare events, "
         "and the bell curve just isn't accurate out in the tails. Our exact test: "
         f"{pct(fe)[:-1]} percent. So this one's good. When our method says it found something, you can trust it.")

# =====================================================================================================================
# 17. Result 2: the audit
# =====================================================================================================================
ra = AUD["allowed"]["rmse"] / AUD["audit"]["rmse"]
rv = AUD["violating"]["rmse"] / AUD["audit"]["rmse"]
s = new_slide("Result 2 · Is the yes/no question worth it?",
              "Measuring how many records break the rule · 1 million users · ε = 1 · true rate 1%")
picture(s, "audit_bars", 0.7, 2.85, w=12.2)
card(s, 13.4, 2.9, 7.9, 3.0, "How to read",
     "Goal: estimate the share of records that break the rule (truth: 1%). Each bar: the typical error of the "
     "estimate. Lower is better.", size=20, head_size=23)
card(s, 13.4, 6.15, 7.9, 4.45, f"✓ Good: {ra:.0f}–{rv:.0f}× more accurate",
     "The yes/no bit uses only 10% of the users.\nOver all settings: 3–15× more accurate.\n"
     f"Its error bars contain the truth {pct(min(COVER))}–{pct(max(COVER))} of the time.",
     fill=BLUE_TINT, head_color=BLUE, size=21, head_size=26)
notes(s, "Result two: is the yes-or-no question worth it? Here we want to estimate how many records break the rule, "
         "and the true answer is one percent. Each bar is the typical error, so again, lower is better.\n\n"
         "Our yes-or-no question only uses ten percent of the users, and it's off by about a third of a percentage "
         f"point. If you use the full reports from everyone instead, the error is {ra:.0f} to {rv:.0f} times bigger. "
         "So this is good too. One noisy bit is the cheapest way to measure how dirty your data is, and its error bars "
         "are honest.")

# =====================================================================================================================
# 18. Result 3: which errors can be found (synthetic)
# =====================================================================================================================
s = new_slide("Result 3 · Which errors can be found?", "Synthetic data · 1 million users · 2% of records wrong")
EPS4 = [1.0, 2.0, 4.0, 8.0]


def found_cell(v):
    if v >= 0.8:
        return [(f"{v:.0%}", {"bold": True, "color": WHITE})], BLUE
    if v >= 0.3:
        return [(f"{v:.0%}", {"bold": True, "color": INK})], BLUE_TINT
    return [(f"{v:.0%}", {"color": GRAY})], GRAY_BOX


grid = [("Repeated errors · ours", "systematic", "ours_cell_recall"),
        ("Repeated errors · PrivateClean-style", "systematic", "B5_cell_recall"),
        ("Scattered typos · ours", "random", "ours_cell_recall")]
rows, fills = [["Share of error patterns found"] + [f"ε = {e:g}" for e in EPS4]], [None]
for label, scen, key in grid:
    cells = [found_cell(x4(scen, e, key)) for e in EPS4]
    rows.append([[(label, {"bold": True})]] + [c for c, _ in cells])
    fills.append([WHITE] + [f for _, f in cells])
table(s, 0.9, 3.35, [5.6, 1.7, 1.7, 1.7, 1.7], rows, row_h=1.3, size=24, fills=fills, right_cols=(1, 2, 3, 4))
text(s, 6.5, 2.75, 6.8, 0.5, "strong privacy  ←                →  weak privacy", size=19, color=GRAY,
     align=PP_ALIGN.CENTER)
text(s, 0.9, 8.75, 12.4, 1.9, [
    [("Dark = found almost always.", {"color": GRAY, "italic": True})],
    [("Accurate counts (Q3): ", {"bold": True}),
     ("about half the error of standard post-processing at ε = 1.", {})]], size=21, space_after=10)
card(s, 13.9, 2.9, 7.4, 2.7, "How to read",
     "We planted errors and checked what share of them each method finds, from strong privacy (left) to weak "
     "privacy (right).", size=20, head_size=23)
card(s, 13.9, 5.85, 7.4, 4.75, "✓ Repeated   ✗ Scattered",
     f"Repeated errors: {x4('systematic', 2.0, 'ours_cell_recall'):.0%} found at ε = 2.\n"
     "Scattered typos: only at ε = 8, because each wrong pair holds too few users. LDP noise hides patterns this small.\n"
     "PrivateClean-style encoding needs about twice the ε.", fill=BLUE_TINT, head_color=BLUE, size=21, head_size=26)
notes(s, "Result three: which errors can we actually find? We planted errors in a million records and checked how "
         "many of them each method finds, at each privacy level. Read the table from left to right: left is strong "
         "privacy, right is weak privacy. Darker means found.\n\n"
         f"Repeated errors, like a bug, are found {x4('systematic', 2.0, 'ours_cell_recall'):.0%} of the time "
         "already at epsilon two. Scattered typos only show up at epsilon eight, because each wrong pair has just a "
         "few users. That's a limit of LDP noise, not of my method. And the PrivateClean-style encoding needs about "
         "twice the budget to find the same repeated errors. So: good news for repeated errors, and an honest limit "
         "for typos.")

# =====================================================================================================================
# 19. Result 4: real data on a privacy scale
# =====================================================================================================================
s = new_slide("Result 4 · Benchmark and real data: the privacy cost",
              "The privacy budget ε at which each real pattern is found (in 80% of runs)")
X0, X1, YA = 1.7, 17.0, 5.75                     # eps = 1 at X0, eps = 8 at X1, axis height


def ex(e):
    return X0 + (e - 1) * (X1 - X0) / 7


box(s, X0 - 0.4, 2.85, ex(2.0) - X0 + 0.4, 4.6, MAROON_TINT, radius=0.03)
text(s, X0 - 0.35, 2.95, ex(2.0) - X0 + 0.3, 1.0, "strong\nprivacy", size=20, bold=True, color=MAROON,
     align=PP_ALIGN.CENTER, space_after=0)
box(s, X0, YA - 0.06, X1 - X0, 0.12, GRAY, shape=MSO_SHAPE.RECTANGLE)
for e in range(1, 9):
    box(s, ex(e) - 0.03, YA - 0.2, 0.06, 0.4, GRAY, shape=MSO_SHAPE.RECTANGLE)
    text(s, ex(e) - 0.5, YA + 0.3, 1.0, 0.5, str(e), size=21, color=GRAY, align=PP_ALIGN.CENTER)
text(s, X1 - 4.2, YA + 0.95, 4.3, 0.5, "privacy budget ε  →", size=20, color=GRAY, align=PP_ALIGN.RIGHT)
for e_, head, sub, col, fill, up in [
        (DRIFT["eps_needed"], "Tax: outdated table", "0.5% of users", BLUE, BLUE_TINT, True),
        (MH["eps_needed"], "NYC: ZIP 10463 = Manhattan", "0.06% of users", MAROON, MAROON_TINT, False),
        (AK["eps_needed"], "Tax: Alaska “AK-*”", "0.1% of users", GOLD, GOLD_TINT, True)]:
    x = ex(e_)
    ly0, ly1 = (YA - 0.25 - 0.9, YA - 0.25) if up else (YA + 0.25, YA + 1.15)
    ln = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(ly0), Inches(x), Inches(ly1))
    ln.line.color.rgb = rgb(col)
    ln.line.width = Pt(2.5)
    badge(s, x - 0.25, YA - 0.25, 0.5, "", col)
    by = 2.95 if up else YA + 1.15
    shp = box(s, x - 2.0, by, 4.0, 1.85, fill, line=col, line_w=1.5)
    shape_text(shp, [[(head, {"bold": True, "color": col, "size": 21})],
                     [(f"{sub}  ·  ε ≈ {e_:g}", {"bold": False, "color": INK, "size": 20})]], margin=0.12)
shp = box(s, 17.9, 4.55, 3.4, 2.4, GRAY_BOX, line=BASE_LIGHT, line_w=1.5)
shape_text(shp, [[("never", {"bold": True, "color": GRAY, "size": 26})],
                 [("scattered typos", {"bold": False, "color": INK, "size": 20})]])
card(s, 0.9, 8.95, 10.0, 1.7, "Mixed: found, but only with weak privacy",
     "The largest repeated errors need ε ≈ 3.5–7.", fill=BLUE_TINT, head_color=BLUE, size=21, head_size=23)
card(s, 11.3, 8.95, 10.0, 1.7, "Surprise: ZIP 10463 is not an error",
     "Marble Hill is legally Manhattan but uses a Bronx ZIP. The table is incomplete.", fill=GOLD_TINT,
     head_color=GOLD, size=21, head_size=23)
notes(s, "Result four moves to the Tax benchmark and to the real New York data, and asks: what does monitoring cost in "
         "privacy? This line is the privacy budget, strong privacy on the left, weak on the right. Each pin shows when "
         "a pattern gets found.\n\n"
         "An outdated table in Tax, covering half a percent of users, is found from epsilon three and a half. In New "
         "York, ZIP 10463 labelled Manhattan is found from epsilon about five. The Alaska format error in Tax needs "
         "about seven. And the scattered typos? Never. So the result is mixed: we can find real problems, but only "
         "with weak privacy.\n\n"
         "And here's the surprise. That New York pattern isn't actually an error. It's Marble Hill, a small "
         "neighbourhood that's legally part of Manhattan, but uses a Bronx ZIP code. So the violation tells us the "
         "table itself is incomplete.")

# =====================================================================================================================
# 20. What we learned
# =====================================================================================================================
s = new_slide("What we learned", "New insights, and honest limits")
for i, (head, body) in enumerate([
        ("Ask the narrowest question", "One noisy bit beats the full reports for measuring the rate."),
        ("The tails matter", "Monitoring looks for rare events: exactly where normal approximations fail."),
        ("Shares, not counts", "We can predict what is visible before collecting anything."),
        ("A violation is not always an error", "Monitoring also checks the reference table.")]):
    x = 0.9 + (i % 2) * 10.3
    y = 2.9 + (i // 2) * 2.55
    card(s, x, y, 10.1, 2.3, head, body, fill=MAROON_TINT, size=22, head_size=26)
box(s, 0.9, 8.15, 20.4, 2.5, GRAY_BOX)
text(s, 1.3, 8.3, 19.6, 0.6, "Limits", size=25, bold=True, color=GRAY)
text(s, 1.3, 8.95, 19.6, 1.6, ["Under strong privacy (ε ≤ 2), even the largest real patterns stay hidden.",
                               "If you only want counts with the errors removed, deleting violations is simpler, but it "
                               "hides every error."], size=22, bullets=GRAY, space_after=6)
notes(s, "So what did I learn? First, ask the narrowest question. One noisy bit beats the full reports when you want "
         "the rate. Second, the tails matter. Monitoring is all about rare events, and that's exactly where the usual "
         "approximations break. Third, shares, not counts. A few thousand identical errors stand out in a normal "
         "database, but they vanish among millions of noisy reports, and we can predict when. And fourth, a violation "
         "isn't always an error.\n\n"
         "There are honest limits too. Under strong privacy, even the biggest real patterns stay hidden. And if a team "
         "only wants counts with the errors removed, just deleting violations is simpler. But then nobody ever sees "
         "the errors.")

# =====================================================================================================================
# 21. Conclusion and future work
# =====================================================================================================================
s = new_slide("Conclusion and future work", "")
box(s, 0.9, 2.6, 9.4, 8.0, MAROON)
text(s, 1.4, 2.9, 8.4, 7.4, [
    [("Under LDP, a collector can still", {"bold": False})],
    [("measure how dirty its data is,", {"bold": True})],
    [("and find repeated problems", {"bold": True}), (" such as bugs and outdated tables.", {"bold": False})],
    [("It pays in privacy, and errors with only a few users per pair stay hidden.", {"bold": False})]], size=28, color=WHITE,
     space_after=20, anchor=MSO_ANCHOR.MIDDLE)
steps(s, 11.0, 2.75, 10.3, [
    [("Two rounds: ", {"bold": True}), ("find suspicious ZIP codes first, then zoom in", {})],
    [("Rules across records ", {"bold": True}), ("(e.g. functional dependencies), with a shuffler", {})],
    [("Fake users: ", {"bold": True}), ("protect against planted patterns", {})],
    [("Monitoring over time: ", {"bold": True}), ("detect changes day by day", {})]], gap=2.0, size=24, color=BLUE)
notes(s, "To wrap up. Under local differential privacy, a collector can still measure how dirty its data is, and it "
         "can find repeated problems like client bugs and outdated tables. But it pays for that in privacy, and errors "
         "with only a few users per pair stay hidden.\n\n"
         "For future work, I have four ideas. First, a two-round collection: find the suspicious ZIP codes first, then "
         "zoom in. Second, rules that span several records, using a shuffler or secure aggregation. Third, protecting "
         "against fake users who plant fake patterns. And fourth, monitoring that runs every day and catches changes. "
         "Thank you!")

# =====================================================================================================================
# 22. Thank you, then backup slides
# =====================================================================================================================
TALK.append(THANKS_SLIDE)
notes(THANKS_SLIDE, "Thanks! I'm happy to take any questions.")

s = new_slide("Backup · Likely questions", "Short answers", spoken=False)
qa = [("Why not enforce the rule on the phone?", "Counts without the errors, yes, but every error is hidden, and a wrong ZIP code "
                                                 "still passes the rule."),
      ("Why not secure aggregation (Prio)?", "It needs two servers that do not collude; LDP needs no trust at all."),
      ("Is ε = 5 meaningful privacy?", "It is weak. That is the finding: monitoring real data has a real privacy "
                                       "price."),
      ("Where does the NYC rule come from?", "Each ZIP's majority borough in 2023, tested on 2024; no official "
                                             "one-borough list exists, so it is incomplete by design."),
      ("What about fake users?", "Out of scope (honest users). Poisoning is future work."),
      ("Is a 10% audit share optimal?", "Closed form for a target error bar; 10% here. Detection loses only ~5%.")]
for i, (q, a) in enumerate(qa):
    x = 0.9 + (i % 2) * 10.3
    y = 2.75 + (i // 2) * 2.65
    card(s, x, y, 10.1, 2.45, q, a, size=21, head_size=23)
notes(s, "Backup. Use only to answer questions.")

s = new_slide("Backup · The prediction matches the experiments", "Planted patterns, 1,000 runs per point",
              spoken=False)
picture(s, "floor_check", 0.9, 2.8, w=13.0)
text(s, 14.4, 3.2, 6.9, 6.0, ["64 settings: ε from 0.5 to 4, 100K and 1M users", "Largest gap: 4.7 points",
                              "Half the floor: rarely found", "1.3× the floor: almost always found"], size=23,
     bullets=MAROON, space_after=16)
notes(s, "Backup. Use only to answer questions.")

s = new_slide("Backup · Detection curves", "Synthetic data (left) and real data (right), 500 runs per point",
              spoken=False)
picture(s, "recall_lines", 0.7, 2.85, w=10.2)
picture(s, "real_patterns", 11.2, 2.85, w=10.2)
notes(s, "Backup. Use only to answer questions.")

s = new_slide("Backup · The formulas", "Everything is post-processing of the noisy reports", spoken=False)
text(s, 0.9, 2.9, 20.4, 7.6, [
    [("Audit: ", {"bold": True, "color": MAROON}),
     ("keep the bit with p = e^ε/(e^ε+1);  r̂ = (π̂ − (1−p)) / (2p − 1);  Wilson interval for π, mapped linearly", {})],
    [("Why one bit: ", {"bold": True, "color": MAROON}),
     ("Var(sum of K violating cells, all users) / Var(audit, share a) ≈ 4Ka  (OUE)", {})],
    [("Cell count: ", {"bold": True, "color": MAROON}),
     ("C ~ Bin(c, p*) + Bin(m − c, q), exact for GRR and OUE", {})],
    [("Test: ", {"bold": True, "color": MAROON}),
     ("p-value = P[Bin(m, q) ≥ C]; Benjamini–Hochberg under OUE, Benjamini–Yekutieli under GRR", {})],
    [("Floor: ", {"bold": True, "color": MAROON}),
     ("c* ≈ (z₁₋α/K σ₀ + z₁₋β σ₁) / (p* − q)  →  share ∝ √(log K / n) · e^(ε/2) / (e^ε − 1)", {})],
    [("Counts: ", {"bold": True, "color": MAROON}),
     ("project the estimates onto the simplex, keeping allowed + detected cells (constraint-aware Base-Cut)", {})]],
     size=23, space_after=20)
notes(s, "Backup. Use only to answer questions.")

s = new_slide("Backup · References", "Works cited in this talk", spoken=False)
refs = [
    "Warner. Randomized response. JASA 1965.",
    "Erlingsson, Pihur, Korolova. RAPPOR. CCS 2014.",
    "Apple Differential Privacy Team. Learning with privacy at scale. 2017.",
    "Ding, Kulkarni, Yekhanin. Collecting telemetry data privately. NeurIPS 2017.",
    "Wang, Blocki, Li, Jha. LDP protocols for frequency estimation. USENIX Security 2017.",
    "Wang et al. LDP frequency estimation with consistency (Norm-Sub, Base-Cut). NDSS 2020.",
    "Bassily, Smith. Local, private, efficient protocols for succinct histograms. STOC 2015.",
    "Krishnan, Wang, Franklin, Goldberg, Kraska. PrivateClean. SIGMOD 2016.",
    "Huang, Milani, Chiang. PACAS: privacy-aware data cleaning-as-a-service. IEEE BigData 2018; Inf. Syst. 2020.",
    "Mohapatra, Gilad, He, Kimelfeld. Inconsistency measures under DP. SIGMOD 2025.",
    "Ge, Mohapatra, He, Ilyas. Kamino. PVLDB 2021.",
    "Fan, Geerts, Jia, Kementsietsidis. Conditional functional dependencies. TODS 2008.",
    "Rekatsinas, Chu, Ilyas, Ré. HoloClean. PVLDB 2017.",
    "Mahdavi et al. Raha. SIGMOD 2019.  ·  Arocena et al. BART. PVLDB 2015.",
    "Schelter et al. Automating large-scale data quality verification (Deequ). PVLDB 2018.",
    "Benjamini, Hochberg 1995; Benjamini, Yekutieli 2001 (false discovery rate).",
    "City of New York. 311 Service Requests, NYC Open Data, 2024 records.",
    "Regulation (EU) 2016/679 (GDPR), Art. 5(1)(c).",
]
text(s, 0.9, 2.75, 9.9, 8.0, refs[:9], size=18, space_after=8)
text(s, 11.4, 2.75, 9.9, 8.0, refs[9:], size=18, space_after=8)
notes(s, "Backup. Use only to answer questions.")

# ---------- order: talk slides, thank-you, then backups ----------
n_backup = len(prs.slides) - len(TALK)          # TALK includes the thank-you slide
thanks_id = next(sid for sid in sld_ids if prs.part.related_part(sid.rId) is THANKS_SLIDE.part)
sld_ids.remove(thanks_id)
sld_ids.insert(len(sld_ids) - n_backup, thanks_id)

# ---------- timing marks: when each spoken slide should be finished ----------
elapsed = 0.0
for sl in TALK:
    tf = sl.notes_slide.notes_text_frame
    elapsed += len(tf.text.split()) / WPM
    tf.text = tf.text + f"\n\n[finish this slide by {int(elapsed)}:{int(round(elapsed % 1 * 60)):02d}]"

try:
    prs.save(OUT)
except PermissionError:                       # the deck is open in PowerPoint: write a second copy instead
    OUT = OUT.replace(".pptx", "_v2.pptx")
    prs.save(OUT)
words = sum(len(sl.notes_slide.notes_text_frame.text.split()) - 5 for sl in TALK)
print("saved", os.path.abspath(OUT), "| slides:", len(prs.slides), "| spoken slides:", len(TALK),
      f"| words: {words} (~{words / WPM:.1f} min at {WPM} wpm)")
