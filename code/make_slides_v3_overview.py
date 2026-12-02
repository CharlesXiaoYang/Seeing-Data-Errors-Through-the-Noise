"""Build the midterm presentation on the McMaster committee-meeting template.

Storyline: background (FL, LDP, rules and data errors) -> problem -> why hard -> related work -> approach
-> one pilot observation (results/pilot.json) -> evaluation plan -> contributions -> plan to the final.
"""
import copy
import json
import os

from lxml import etree
from pptx import Presentation
from pptx.chart.axis import ValueAxis
from pptx.chart.data import XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_MARKER_STYLE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, "..", "..", "committee_meeting_slides_v7.pptx")
OUT = os.path.join(HERE, "..", "Midterm_Presentation.pptx")
PILOT = json.load(open(os.path.join(HERE, "results", "pilot.json")))

# ---------- template palette ----------
MAROON = "79003C"
BLUE = "0D5D78"
INK = "222222"
GRAY = "495965"
MAROON_TINT = "F3E9EE"
BLUE_TINT = "E7F0F3"
GRAY_BOX = "F2F2F4"
GRAY_TINT = "E9EBEE"
GOLD = "B07800"
GOLD_TINT = "F7EFD9"
WHITE = "FFFFFF"
RED_TINT = "F8DCDC"
BASE = "8C96A0"
BASE_LIGHT = "BCC3CA"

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


def badge(slide, x, y, d, label, fill, size=30, color=WHITE):
    shp = box(slide, x, y, d, d, fill, shape=MSO_SHAPE.OVAL, name=f"badge {label}")
    shape_text(shp, label, size=size, margin=0, color=color)
    return shp


def arrow(slide, x, y, w, h, fill=BASE_LIGHT):
    return box(slide, x, y, w, h, fill, shape=MSO_SHAPE.RIGHT_ARROW, name="arrow")


def notes(slide, t):
    slide.notes_slide.notes_text_frame.text = t


def table(slide, x, y, col_w, rows, row_h, size=19, fills=None, bold_cols=(), header=MAROON):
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
            c.margin_left = c.margin_right = Inches(0.12)
            c.margin_top = c.margin_bottom = Inches(0.04)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            c.fill.solid()
            if i == 0:
                c.fill.fore_color.rgb = rgb(header)
            else:
                f = fills[i][j] if fills and fills[i][j] else (WHITE if i % 2 else GRAY_BOX)
                c.fill.fore_color.rgb = rgb(f)
            c.text_frame.word_wrap = True
            _runs(c.text_frame.paragraphs[0], rows[i][j], size, WHITE if i == 0 else INK,
                  bold=(i == 0 or j in bold_cols))
    return tbl


# =====================================================================
# 1. Title (template slide, text replaced)
# =====================================================================
s = TITLE_SLIDE
s.shapes.title.text = "Can We Still See Data Errors Through the Noise?"
tb = next(sh for sh in s.shapes if sh.name == "TextBox 6")
paras = tb.text_frame.paragraphs
paras[0].runs[0].text = "Detecting data errors under local differential privacy"
paras[1].runs[0].text = "Yang Xiao"
r = paras[2].runs
r[0].text, r[1].text, r[2].text, r[3].text = "Course: ", "CAS 764", "      Report: ", "Midterm project status"
for extra in r[4:]:
    extra.text = ""
paras[3].runs[0].text = "Dept. of Computing & Software, McMaster University  ·  October 22, 2026"
for extra in paras[3].runs[1:]:
    extra.text = ""
notes(s, "Good morning, everyone. My name is Yang Xiao, and this is my midterm update for the CAS 764 project.\n\n"
         "The title asks a simple question: when data is protected by privacy noise, can we still see the errors in "
         "it?\n\n"
         "I will first give some background, then the problem, my plan, and one early observation.")

# =====================================================================
# 2. Background: FL and LDP
# =====================================================================
s = new_slide("Background: federated learning and local DP",
              "In both, the raw data stays on the device and the server never sees it")
for i in range(3):
    y = 3.05 + i * 0.9
    shp = box(s, 0.9, y, 3.7, 0.75, GRAY_BOX, name=f"device {i + 1}")
    shape_text(shp, [[("Device  ", {"bold": True, "color": INK, "size": 19}),
                      ("data stays here", {"bold": False, "color": GRAY, "size": 17})]])
    arrow(s, 4.85, y + 0.17, 3.9, 0.42)
text(s, 4.7, 5.75, 4.2, 0.5, "sends only an update (FL) or a noisy report (LDP)", size=17, color=GRAY,
     align=PP_ALIGN.CENTER)
shp = box(s, 9.0, 3.05, 4.1, 2.55, MAROON, name="server")
shape_text(shp, [[("Server", {"size": 26})], [("never sees a raw record", {"bold": False, "size": 19})]])
text(s, 13.9, 3.05, 7.4, 2.55, "So how can the server tell whether the data is correct?", size=30, bold=True,
     color=MAROON, anchor=MSO_ANCHOR.MIDDLE)
for x, tint, col, head, items in [
    (0.9, MAROON_TINT, MAROON, "Federated learning (FL) [1]", [
        "Many devices train one shared model together.",
        "Each device trains on its own data and sends only a model update; the server averages the updates.",
        "Updates can still leak private information, so FL is often combined with LDP."]),
    (11.35, BLUE_TINT, BLUE, "Local differential privacy (LDP)", [
        "Each device adds random noise before it sends anything.",
        "No single report can be trusted, so each person is protected.",
        "Used by Google, Apple and Microsoft to collect usage data [3]."]),
]:
    box(s, x, 6.45, 9.95, 4.05, tint, name=head)
    text(s, x + 0.45, 6.75, 9.05, 0.6, head, size=25, bold=True, color=col)
    text(s, x + 0.45, 7.5, 9.05, 2.9, items, size=20, bullets=col, space_after=8)
notes(s, "Let me start with the setting. In my own research, I work on federated learning, or FL. In FL, many "
         "devices, like phones, train one shared model together. The data stays on each device. Only model updates "
         "are sent, and the server averages them.\n\n"
         "But the updates can still leak private information. So we often add local differential privacy, or LDP. "
         "With LDP, each device adds random noise before it sends anything. LDP is also used by Google, Apple and "
         "Microsoft to collect usage data.\n\n"
         "In both cases, the server never sees a raw record. That is great for privacy. But it raises a data "
         "question: if the server never sees the data, how can it tell whether the data is correct? That is what "
         "this project is about.")

# =====================================================================
# 3. Background: how LDP works
# =====================================================================
s = new_slide("Background: how LDP works",
              "Randomized response: each answer is noisy, but the total is still accurate")
text(s, 0.9, 3.0, 11.8, 0.6, "Survey question: “Do you smoke?”", size=25, bold=True)
for i, step in enumerate(["Each person flips a coin. Heads: answer truthfully.",
                          "Tails: flip again, and answer “yes” for heads, “no” for tails.",
                          "The server sees only the answer. Any single “yes” may come from the coin."]):
    y = 3.95 + i * 1.3
    badge(s, 0.95, y, 0.85, str(i + 1), MAROON, size=26)
    text(s, 2.15, y, 10.4, 0.85, step, size=22, anchor=MSO_ANCHOR.MIDDLE)
box(s, 0.9, 8.05, 11.75, 2.45, GRAY_BOX, name="takeaway")
text(s, 1.3, 8.3, 11.0, 2.0, [
    [("Noise for each person, accuracy for the crowd. ", {"bold": True}),
     ("More users give a smaller error; stronger privacy (a smaller ε) gives more noise.", {})],
    [("This coin scheme has ε = ln 3 ≈ 1.1. Standard LDP protocols extend it to many possible answers [2, 4].",
      {"color": GRAY, "size": 19})]], size=21, space_after=10)
box(s, 13.4, 3.0, 7.9, 7.5, MAROON, name="worked example")
for i, (big, lab) in enumerate([("30%", "really smoke"),
                                ("40%", "answer “yes”: a quarter of all answers are coin “yes”"),
                                ("30%", "server's estimate: (40% − 25%) ÷ 0.5")]):
    y = 3.25 + i * 2.4
    text(s, 13.9, y, 6.9, 1.15, big, size=66, bold=True, color=WHITE)
    text(s, 13.9, y + 1.2, 6.9, 0.9, lab, size=20, color=WHITE)
notes(s, "Here is how LDP works, with a classic example called randomized response. Suppose we ask people: do you "
         "smoke? Each person flips a coin. If it is heads, they answer truthfully. If it is tails, they flip again "
         "and just say yes or no based on the second coin.\n\n"
         "Now any single yes could come from the coin, so nobody can be blamed for their answer. But the server can "
         "still recover the total. Say thirty percent of people really smoke. The server sees about forty percent "
         "yes, because a quarter of all answers are random yes. It removes that part and gets back to thirty "
         "percent.\n\n"
         "So: noise for each person, but accuracy for the crowd. With more people, the estimate gets better. With "
         "stronger privacy, it gets noisier.")

# =====================================================================
# 4. Background: rules and data errors
# =====================================================================
s = new_slide("Background: rules and data errors",
              "Data cleaning finds errors by checking each row against known rules")
text(s, 1.2, 3.1, 11.3, 4.8, [
    [("A functional dependency (FD) X → Y: ", {"bold": True}),
     ("rows with the same X must have the same Y. Example: postal code → city.", {})],
    [("A row that breaks the rule is a ", {}), ("data error", {"bold": True, "color": MAROON}),
     (", for example a typo or an old lookup table.", {})],
    [("Data cleaning tools such as HoloClean [6] find these rows and repair them.", {})],
], size=23, space_after=22)
box(s, 0.9, 8.3, 11.75, 1.6, MAROON_TINT, name="key point")
text(s, 1.3, 8.3, 11.0, 1.6, "Key point: data cleaning needs to see the rows.", size=26, bold=True, color=MAROON,
     anchor=MSO_ANCHOR.MIDDLE)
text(s, 13.6, 3.05, 7.7, 0.5, "Rule: FSA (postal prefix) → city", size=20, bold=True, color=GRAY)
rows = [["FSA", "City", "Issue"], ["L8S", "Hamilton", ""], ["L8S", "Hamilton", ""], ["M5V", "Toronto", ""],
        ["L8S", "Toronto", "old lookup"], ["M5V", "Toront", "typo"]]
fills = [None, [None] * 3, [None] * 3, [None] * 3, [RED_TINT] * 3, [RED_TINT] * 3]
table(s, 13.6, 3.7, [1.6, 2.9, 3.2], rows, row_h=0.72, size=21, fills=fills)
text(s, 13.6, 8.2, 7.7, 1.0, "The two red rows break the rule.", size=19, color=GRAY, italic=True)
notes(s, "The second piece of background is about data errors. Databases often follow rules. For example, a postal "
         "code decides the city. We call this a functional dependency. If two rows have the same postal code but "
         "different cities, at least one of them is wrong.\n\n"
         "In the table, the two red rows break this rule. One comes from an old lookup table, and one is a typo. "
         "Data cleaning tools, like HoloClean, use rules like this to find and fix errors.\n\n"
         "But notice one thing: they need to look at the rows.")

# =====================================================================
# 5. The problem
# =====================================================================
s = new_slide("The problem", "Under LDP the server never sees the rows. Can it still detect data errors?")
text(s, 0.9, 2.95, 8.4, 0.5, "What the users really hold", size=21, bold=True)
truth = [["FSA", "City", "Truth"], ["L8S", "Hamilton", "correct"], ["L8S", "Hamilton", "correct"],
         ["M5V", "Toronto", "correct"], ["L8S", "Toronto", "error"], ["M5V", "Toront", "error"]]
table(s, 0.9, 3.5, [1.6, 2.9, 3.0], truth, row_h=0.62, size=19,
      fills=[None, [None] * 3, [None] * 3, [None] * 3, [RED_TINT] * 3, [RED_TINT] * 3])
arrow(s, 8.75, 5.05, 1.5, 0.55, MAROON)
text(s, 8.5, 4.35, 2.0, 0.5, "LDP noise", size=18, bold=True, color=MAROON, align=PP_ALIGN.CENTER)
text(s, 10.55, 2.95, 10.8, 0.5, "What the server sees", size=21, bold=True)
seen = [["FSA", "City", "Server's view"], ["L8S", "Ottawa", "breaks the rule: error or noise?"],
        ["L8S", "Hamilton", "looks fine"], ["M5V", "Hamilton", "breaks the rule: error or noise?"],
        ["L8S", "Toronto", "breaks the rule: error or noise?"], ["M5V", "Toronto", "looks fine (the typo is hidden)"]]
q = MAROON_TINT
table(s, 10.55, 3.5, [1.6, 2.9, 6.25], seen, row_h=0.62, size=19,
      fills=[None, [q] * 3, [None] * 3, [q] * 3, [q] * 3, [None] * 3])
box(s, 0.9, 7.6, 20.4, 2.9, BLUE_TINT, name="question")
text(s, 1.35, 7.85, 19.5, 0.6, "Question", size=25, bold=True, color=BLUE)
text(s, 1.35, 8.55, 19.5, 1.9, [
    [("Using only the noisy reports and the known rule, can the server", {})],
    [("(1) estimate how many records are wrong,   (2) find which kinds of errors are real patterns,   "
      "(3) and still compute accurate counts?", {"bold": True})]], size=22, space_after=8)
notes(s, "Now put the two together. On the left is what the users really hold, with two real errors. On the right is "
         "what the server sees under LDP. The noise has changed some cities. So when the server sees a row that "
         "breaks the rule, it cannot tell whether it is a real error or just noise. The noise can even hide a real "
         "error, like the typo in the last row.\n\n"
         "So my question is: using only the noisy reports and the known rule, can the server still detect data "
         "errors? That means three things: how many records are wrong, which kinds of errors are real patterns, and "
         "can it still give accurate counts?")

# =====================================================================
# 6. Why hard
# =====================================================================
s = new_slide("Why is this hard?", "Errors and noise look alike, and the rule cuts both ways")
cw = (20.4 - 2 * 0.5) / 3
for i, (h_, b_) in enumerate([
    ("Errors look like noise", "A wrong city can be a real error or the privacy noise. Row by row, the server "
                               "cannot tell them apart."),
    ("Errors are rare, noise is large", "If only a few percent of the rows are wrong, that signal can disappear "
                                        "under the noise unless there are many users."),
    ("The rule cuts both ways", "Applied strictly, it removes noise but also erases the real errors. Ignored, the "
                                "errors stay but are buried in noise."),
]):
    x = 0.9 + i * (cw + 0.5)
    col = MAROON if i < 2 else BLUE
    box(s, x, 3.0, cw, 4.1, WHITE, line=col, name=f"challenge {i + 1}")
    badge(s, x + 0.45, 3.4, 0.9, str(i + 1), col)
    text(s, x + 0.45, 4.55, cw - 0.9, 0.6, h_, size=24, bold=True, color=col)
    text(s, x + 0.45, 5.25, cw - 0.9, 1.8, b_, size=20)
box(s, 5.6, 8.33, 11.0, 0.08, BASE_LIGHT, shape=MSO_SHAPE.RECTANGLE, name="spectrum line")
chip(s, 0.9, 7.95, 4.7, 0.8, "Ignore the rule", BASE, size=21)
chip(s, 8.6, 7.95, 5.0, 0.8, "Use it at the server?", BLUE, size=21)
chip(s, 16.6, 7.95, 4.7, 0.8, "Enforce it on the device", MAROON, size=21)
text(s, 0.9, 8.95, 5.6, 1.2, "keeps the errors, but they are buried in noise", size=19, color=GRAY)
text(s, 7.6, 8.95, 7.0, 1.2, "where is the sweet spot?", size=19, color=BLUE, bold=True, align=PP_ALIGN.CENTER)
text(s, 15.7, 8.95, 5.6, 1.2, "little noise, but the errors are erased", size=19, color=GRAY, align=PP_ALIGN.RIGHT)
notes(s, "Why is this hard? Three reasons.\n\n"
         "First, errors look like noise. A wrong city may be a real error, or it may be the privacy noise. Row by "
         "row, they look the same.\n\n"
         "Second, errors are rare, but noise is large. If only two percent of the data is wrong, that signal can "
         "disappear under the noise, unless we have a lot of users.\n\n"
         "Third, the rule cuts both ways. If we enforce it strictly on the device, it removes a lot of noise, but it "
         "also erases the real errors. If we ignore it, we keep the errors, but they are buried in noise. So the "
         "question is where the sweet spot is.")

# =====================================================================
# 7. Related work
# =====================================================================
s = new_slide("Related work", "Each line of work covers one side of the problem")
for i, (head, refs, does, missing, tint, col) in enumerate([
    ("LDP statistics", "RAPPOR [3], Wang et al. [4], CALM [5]", "Accurate counts and marginals under LDP.",
     "Assumes the data is correct.", MAROON_TINT, MAROON),
    ("Rule-based data cleaning", "HoloClean [6], BART [7]", "Finds and repairs rows that break rules.",
     "Needs the raw rows.", BLUE_TINT, BLUE),
    ("Privacy + data quality", "PrivateClean [8], Kamino [9], DP inconsistency measures [10]",
     "Cleans or measures data quality under differential privacy.",
     "A trusted server still sees the raw data.", MAROON_TINT, MAROON),
]):
    x = 0.9 + i * (cw + 0.5)
    box(s, x, 3.0, cw, 5.6, tint, name=head)
    text(s, x + 0.45, 3.35, cw - 0.9, 0.6, head, size=25, bold=True, color=col)
    text(s, x + 0.45, 4.05, cw - 0.9, 0.9, refs, size=18, color=GRAY)
    text(s, x + 0.45, 5.05, cw - 0.9, 3.4, [[("Does: ", {"bold": True}), (does, {})],
                                            [("Missing: ", {"bold": True, "color": col}), (missing, {})]],
         size=23, space_after=20)
box(s, 0.9, 9.0, 20.4, 1.45, GRAY_BOX, name="gap")
text(s, 1.35, 9.0, 19.5, 1.45, [[("Gap: ", {"bold": True, "color": MAROON}),
                                 ("detecting data errors when the server never sees the data.", {"bold": True})]],
     size=24, anchor=MSO_ANCHOR.MIDDLE)
notes(s, "Related work covers each side of the problem, but not the middle.\n\n"
         "First, LDP statistics, like RAPPOR and CALM, give accurate counts under LDP, but they assume the data is "
         "correct.\n\n"
         "Second, rule-based data cleaning, like HoloClean, finds and fixes errors, but it needs the raw rows.\n\n"
         "Third, some work combines privacy and data quality, like PrivateClean and Kamino. But there, a trusted "
         "server still sees the raw data.\n\n"
         "What is missing is error detection when the server never sees the data at all.")

# =====================================================================
# 8. Approach
# =====================================================================
s = new_slide("Approach", "Use the rule in three different places, plus a one-bit audit")
for i, (lab, col, body) in enumerate([
    ("Ignore the rule", BASE, "Users send a noisy (postal code, city) pair. The server just counts. Errors are kept, "
                              "but so is all the noise."),
    ("Rule at the server", BLUE, "The LDP noise level is known exactly, so the server keeps a rule‑breaking pattern "
                                 "only if it is clearly larger than the noise. This can catch errors that repeat."),
    ("Rule on the device", MAROON, "Users send only the postal code; the city is filled in by the rule. Much less "
                                   "noise, but every error is erased."),
]):
    y = 3.0 + i * 2.1
    box(s, 0.9, y, 13.5, 1.9, GRAY_BOX, name=f"option {i + 1}")
    chip(s, 1.25, y + 0.55, 3.9, 0.8, lab, col, size=21)
    text(s, 5.55, y, 8.55, 1.9, body, size=20, anchor=MSO_ANCHOR.MIDDLE)
box(s, 14.8, 3.0, 6.5, 6.1, GOLD_TINT, name="audit")
text(s, 15.25, 3.35, 5.6, 0.6, "New: one-bit audit", size=25, bold=True, color=GOLD)
text(s, 15.25, 4.15, 5.6, 4.8, [
    "A small share of users (e.g. 10%) answers one yes/no question with randomized response:",
    [("“Does my record break the rule?”", {"bold": True})],
    "This tells the server how dirty the data is, at a small cost."], size=21, space_after=14)
text(s, 0.9, 9.45, 20.4, 1.1, [[("Why these techniques: ", {"bold": True, "color": INK}),
                                ("standard LDP protocols are unbiased and their noise level is known exactly, which the "
                                 "test needs [4]. Everything at the server is post-processing, so it costs no extra "
                                 "privacy. FDs are the most common rule in data cleaning and are part of the schema.",
                                 {})]], size=18, color=GRAY)
notes(s, "Here is my approach. I compare three places to use the rule, and I add one new idea.\n\n"
         "The first option ignores the rule. Users send their noisy postal code and city, and the server just "
         "counts.\n\n"
         "The second option uses the rule at the server. Because the noise level of LDP is known exactly, the server "
         "can run a simple statistical test. It keeps a rule-breaking pattern only if it is clearly bigger than the "
         "noise. This can catch errors that repeat, like an old lookup table.\n\n"
         "The third option uses the rule on the device. The user only sends the postal code, and the city is filled "
         "in by the rule. There is much less noise, but the errors are erased.\n\n"
         "The new idea is a one-bit audit. A small group of users, say ten percent, answers one yes-or-no question "
         "with randomized response: does my record break the rule? This tells the server how dirty the data is.\n\n"
         "I chose standard LDP methods because their noise level is known, which the test needs. And everything at "
         "the server is post-processing, so it costs no extra privacy.")

# =====================================================================
# 9. Pilot observation
# =====================================================================
mae_pts = PILOT["mae_ignored"] * 100
s = new_slide("A first observation", "Neither simple option can see the errors")
text(s, 0.9, 2.85, 13.0, 0.5, f"Estimated vs. true error rate  ·  ε = {PILOT['eps']:g}, "
                              f"{PILOT['n']:,} users, {PILOT['runs']} runs per point", size=20, bold=True)
cd = XyChartData()
ideal = cd.add_series("Perfect estimate")
ideal.add_data_point(0, 0)
ideal.add_data_point(0.3, 0.3)
ign = cd.add_series("Rule ignored")
dev = cd.add_series("Rule on the device")
for q_ in PILOT["points"]:
    ign.add_data_point(q_["true"], q_["ignored"])
    dev.add_data_point(q_["true"], q_["on_device"])
gf = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, Inches(0.7), Inches(3.4), Inches(13.4), Inches(7.1), cd)
gf.name = "chart pilot"
ch = gf.chart
ch.font.name = "Arial"
ch.font.size = Pt(18)
ch.font.color.rgb = rgb(GRAY)
ch.has_legend = True
ch.legend.position = XL_LEGEND_POSITION.BOTTOM
ch.legend.include_in_layout = False
ch.legend.font.size = Pt(18)
ch.legend.font.color.rgb = rgb(INK)
# python-pptx returns the same valAx for value_axis and category_axis on XY charts, so pick each by position
axes = {ax.find(qn("c:axPos")).get("val"): ValueAxis(ax) for ax in ch._chartSpace.valAx_lst}
y_max = max(0.35, round(max(q_["ignored"] for q_ in PILOT["points"]) + 0.05, 1))
for axis, title_, top, unit in [(axes["l"], "estimated error rate", y_max, 0.1),
                                (axes["b"], "true error rate", 0.35, 0.05)]:
    axis.minimum_scale = 0
    axis.maximum_scale = top
    axis.major_unit = unit
    axis.tick_labels.number_format = "0%"
    axis.tick_labels.number_format_is_linked = False
    axis.tick_labels.font.size = Pt(17)
    axis.has_major_gridlines = axis is axes["l"]
    axis.has_title = True
    axis.axis_title.text_frame.text = title_
    rr = axis.axis_title.text_frame.paragraphs[0].runs[0]
    rr.font.size = Pt(18)
    rr.font.bold = False
    rr.font.color.rgb = rgb(GRAY)
axes["l"].major_gridlines.format.line.color.rgb = rgb("E3E6EA")
axes["l"].format.line.fill.background()
axes["b"].format.line.color.rgb = rgb("C9CED4")
s_ideal, s_ign, s_dev = ch.plots[0].series
s_ideal.marker.style = XL_MARKER_STYLE.NONE
s_ideal.format.line.color.rgb = rgb(INK)
s_ideal.format.line.width = Pt(2)
s_ideal.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
for ser, col in [(s_ign, BASE), (s_dev, MAROON)]:
    ser.format.line.fill.background()
    ser.marker.style = XL_MARKER_STYLE.CIRCLE
    ser.marker.size = 11
    ser.marker.format.fill.solid()
    ser.marker.format.fill.fore_color.rgb = rgb(col)
    ser.marker.format.line.color.rgb = rgb(WHITE)
for i, (col, head, body) in enumerate([
    (MAROON, "Rule on the device", "Always 0%. The server thinks the data is clean, however dirty it really is."),
    (BASE, "Rule ignored", f"Right on average, but one run is off by about {mae_pts:.0f} percentage points."),
]):
    y = 3.1 + i * 2.25
    badge(s, 14.6, y + 0.08, 0.45, "", col)
    text(s, 15.3, y, 6.0, 0.6, head, size=24, bold=True, color=col if col != BASE else GRAY)
    text(s, 15.3, y + 0.7, 6.0, 1.4, body, size=20)
box(s, 14.6, 7.75, 6.7, 2.75, BLUE_TINT, name="goal")
text(s, 15.0, 7.75, 5.9, 2.75, "Goal for the rest of the project: a way to see the errors through the noise.",
     size=22, bold=True, color=BLUE, anchor=MSO_ANCHOR.MIDDLE)
notes(s, "I already have one early observation, and it shows that the problem is real. The x-axis is the true error "
         "rate. The y-axis is the error rate that the server estimates. A perfect method would sit on the dashed "
         "line.\n\n"
         "The red points use the rule on the device. They are always at zero. No matter how dirty the data is, the "
         "server thinks the data is clean.\n\n"
         "The gray points ignore the rule. They are right on average, but each single run is far off, by about "
         f"{mae_pts:.0f} percentage points. If the true error rate is five percent, that is useless.\n\n"
         "So neither simple option can see the errors. Finding a better way is the goal for the rest of the "
         "project.")

# =====================================================================
# 10. Evaluation plan
# =====================================================================
s = new_slide("Evaluation plan", "Datasets, metrics and experiments for the final report")
cols = [
    ("Datasets", MAROON, MAROON_TINT, [
        [("Synthetic: ", {"bold": True}), ("one FD, up to 10⁶ users, controlled error rate and error type.", {})],
        [("UCI Adult [12]: ", {"bold": True}), ("48,842 real census records; FD education → education-num.", {})],
        [("Tax [11]: ", {"bold": True}), ("a standard data-cleaning benchmark, with errors added by BART [7].", {})]]),
    ("Metrics", BLUE, BLUE_TINT, [
        [("Error-rate estimate: ", {"bold": True}), ("how far from the true error rate?", {})],
        [("Detection: ", {"bold": True}), ("precision and recall of the error patterns found.", {})],
        [("Count accuracy: ", {"bold": True}), ("total variation distance, which bounds the error of every "
                                                "counting query.", {})]]),
    ("Experiments", MAROON, MAROON_TINT, [
        "E1  Detection vs. privacy level ε and number of users",
        "E2  Random vs. repeated errors",
        "E3  Count accuracy of each way to use the rule",
        "E4  Audit: how many users are needed?",
        "E5  Real data: Adult and Tax",
        "E6  An adaptive method: audit first, then choose"]),
]
for i, (head, col, tint, items) in enumerate(cols):
    x = 0.9 + i * (cw + 0.5)
    box(s, x, 3.0, cw, 6.6, tint, name=head)
    text(s, x + 0.45, 3.35, cw - 0.9, 0.6, head, size=25, bold=True, color=col)
    text(s, x + 0.45, 4.15, cw - 0.9, 5.3, items, size=21, space_after=14)
text(s, 0.9, 9.85, 20.4, 0.6, "Setup: ε from 0.5 to 4, 10⁴ to 10⁶ users, error rate from 0 to 30%; a Python + NumPy "
                              "simulator.", size=18, color=GRAY)
notes(s, "For the final report, here is the evaluation plan.\n\n"
         "I will use three datasets. Synthetic data lets me control the error rate and the error type, and scale to "
         "one million users. UCI Adult is real census data with a known rule: education determines the education "
         "number. And Tax is a standard data cleaning benchmark, where I can add errors with a tool called BART.\n\n"
         "I will use three metrics. First, how close the estimated error rate is to the truth. Second, whether the "
         "server finds the right error patterns, measured by precision and recall. Third, the accuracy of the counts, "
         "measured by total variation distance, which bounds the error of every counting query.\n\n"
         "The experiments vary the privacy level, the number of users and the type of errors, and then test "
         "everything on real data.")

# =====================================================================
# 11. Contributions and limitations
# =====================================================================
s = new_slide("Expected contributions and limitations", "What the project adds, and where it stops")
box(s, 0.9, 3.0, 12.2, 7.5, MAROON_TINT, name="contributions")
text(s, 1.35, 3.35, 11.3, 0.6, "Expected contributions", size=25, bold=True, color=MAROON)
for i, (h_, b_) in enumerate([
    ("A new problem: ", "detecting data errors under local privacy, when the server cannot see the data."),
    ("Two methods: ", "a server-side test that separates repeated errors from noise, and a one-bit audit for the "
                      "error rate."),
    ("Guidance: ", "when to enforce, soften or ignore a rule, tested on synthetic and real data."),
]):
    y = 4.2 + i * 1.45
    badge(s, 1.35, y, 0.7, str(i + 1), MAROON, size=22)
    text(s, 2.35, y - 0.05, 10.4, 1.35, [[(h_, {"bold": True}), (b_, {})]], size=20)
text(s, 1.35, 8.65, 11.3, 1.7, [
    [("Scientific: ", {"bold": True, "color": MAROON}), ("brings data-cleaning ideas into local privacy.", {})],
    [("Practical: ", {"bold": True, "color": MAROON}),
     ("data collectors and FL systems can monitor data quality without seeing the data.", {})]], size=19)
box(s, 13.5, 3.0, 7.8, 7.5, BLUE_TINT, name="limitations")
text(s, 13.95, 3.35, 6.9, 0.6, "Limitations", size=25, bold=True, color=BLUE)
text(s, 13.95, 4.2, 6.9, 6.1, [
    "The rules are assumed known and public.",
    "Only functional dependencies over categorical data.",
    "Finds error patterns, not individual bad rows: LDP hides rows by design.",
    "The synthetic error models are simple."], size=22, bullets=BLUE, space_after=18)
notes(s, "I expect three contributions. First, a new problem: detecting data errors under local privacy. Second, two "
         "methods: a server-side test that separates repeated errors from noise, and a one-bit audit for the error "
         "rate. Third, clear guidance on when to enforce, soften or ignore a rule.\n\n"
         "There are also limitations. I assume the rules are known and public. I only handle functional dependencies "
         "on categorical data. The server finds error patterns, not individual bad rows, because LDP hides the rows "
         "by design. And my synthetic errors are simple.")

# =====================================================================
# 12. Status and plan
# =====================================================================
s = new_slide("Status and plan", "Done so far, and what comes next before the final")
box(s, 2.3, 6.26, 17.6, 0.08, MAROON, shape=MSO_SHAPE.RECTANGLE, name="timeline")
for i, (head, sub, items, done) in enumerate([
    ("Now", "midterm", ["Problem defined", "Simulator built", "First versions of the methods",
                        "First observation"], True),
    ("Weeks 1–2", "", ["Evaluate the server-side test", "Evaluate the audit"], False),
    ("Weeks 3–4", "", ["Random vs. repeated errors", "Adult and Tax data"], False),
    ("Final", "report", ["Adaptive method", "Final report"], False),
]):
    cx = 2.3 + i * (17.6 / 3)
    node = box(s, cx - 0.3, 6.0, 0.6, 0.6, MAROON if done else WHITE, line=MAROON, line_w=3.0,
               shape=MSO_SHAPE.OVAL, name=f"node {head}")
    text(s, cx - 2.4, 4.3, 4.8, 0.6, head, size=25, bold=True, color=MAROON, align=PP_ALIGN.CENTER)
    text(s, cx - 2.4, 4.95, 4.8, 0.5, sub, size=20, bold=True, color=GRAY, align=PP_ALIGN.CENTER)
    text(s, cx - 2.4, 6.95, 4.8, 3.5, items, size=19, align=PP_ALIGN.CENTER, space_after=6)
notes(s, "Finally, the plan. So far, I have defined the problem, built a simulator, written first versions of the "
         "methods, and made the first observation. In the next two weeks, I will evaluate the server-side test and "
         "the audit in detail. After that, I will compare random and repeated errors and move to the real datasets. "
         "For the final, I will add an adaptive method and write the report.")

# =====================================================================
# 13. Thank you (template slide) and 14. backup references
# =====================================================================
notes(THANKS_SLIDE, "Thank you. I am happy to take any questions.")
s = new_slide("Backup · References", "Works cited in this talk")
refs = [
    "[1] B. McMahan, E. Moore, D. Ramage, S. Hampson, B. Agüera y Arcas. Communication-efficient learning of deep "
    "networks from decentralized data. AISTATS 2017.",
    "[2] S. L. Warner. Randomized response: A survey technique for eliminating evasive answer bias. JASA 60, 1965.",
    "[3] Ú. Erlingsson, V. Pihur, A. Korolova. RAPPOR: Randomized aggregatable privacy-preserving ordinal response. "
    "CCS 2014.",
    "[4] T. Wang, J. Blocki, N. Li, S. Jha. Locally differentially private protocols for frequency estimation. "
    "USENIX Security 2017.",
    "[5] Z. Zhang, T. Wang, N. Li, S. He, J. Chen. CALM: Consistent adaptive local marginal for marginal release "
    "under LDP. CCS 2018.",
    "[6] T. Rekatsinas, X. Chu, I. F. Ilyas, C. Ré. HoloClean: Holistic data repairs with probabilistic inference. "
    "PVLDB 10, 2017.",
    "[7] P. C. Arocena, B. Glavic, G. Mecca, R. J. Miller, P. Papotti, D. Santoro. Messing up with BART: Error "
    "generation for evaluating data-cleaning algorithms. PVLDB 9, 2015.",
    "[8] S. Krishnan, J. Wang, M. J. Franklin, K. Goldberg, T. Kraska. PrivateClean: Data cleaning and differential "
    "privacy. SIGMOD 2016.",
    "[9] C. Ge, S. Mohapatra, X. He, I. F. Ilyas. Kamino: Constraint-aware differentially private data synthesis. "
    "PVLDB 14, 2021.",
    "[10] Computing inconsistency measures under differential privacy. arXiv:2502.11009, 2025.",
    "[11] X. Chu, I. F. Ilyas, P. Papotti. Holistic data cleaning: Putting violations into context. ICDE 2013.",
    "[12] B. Becker, R. Kohavi. Adult. UCI Machine Learning Repository, 1996.",
]
text(s, 0.9, 2.9, 9.9, 7.7, refs[:6], size=17, space_after=10)
text(s, 11.4, 2.9, 9.9, 7.7, refs[6:], size=17, space_after=10)
notes(s, "Backup slide with the references. Show it only if someone asks about related work.")

# move the thank-you slide to just before the backup slide
thanks_id = next(sid for sid in sld_ids if prs.part.related_part(sid.rId) is THANKS_SLIDE.part)
sld_ids.remove(thanks_id)
sld_ids.insert(len(sld_ids) - 1, thanks_id)

prs.save(OUT)
spoken = [sl.notes_slide.notes_text_frame.text for sl in list(prs.slides)[:-1]]
words = sum(len(t.split()) for t in spoken)
print("saved", os.path.abspath(OUT), "slides:", len(prs.slides), f"spoken words: {words} (~{words / 130:.1f} min)")
