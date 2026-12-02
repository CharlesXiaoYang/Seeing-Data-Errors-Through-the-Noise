"""Build the midterm presentation on the McMaster committee-meeting template.

Storyline: why noise (LDP) -> how LDP works -> rules and data errors -> the conflict (problem) -> why hard
-> first observation (results/pilot.json) -> related work -> one tool used three times -> steps 1-3 on a worked
example (results/demo.json) -> evaluation plan -> contributions -> plan to the final.
"""
import copy
import json
import os

import numpy as np
from lxml import etree
from pptx import Presentation
from pptx.chart.axis import ValueAxis
from pptx.chart.data import CategoryChartData, XyChartData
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
OUT = os.environ.get("MIDTERM_OUT", os.path.join(HERE, "..", "Midterm_Presentation.pptx"))
PILOT = json.load(open(os.path.join(HERE, "results", "pilot.json")))
DEMO = json.load(open(os.path.join(HERE, "results", "demo.json")))
MULTI = json.load(open(os.path.join(HERE, "results", "demo_multi.json")))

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
NBSP = " "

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


def shape_text(shp, paras, size=20, color=WHITE, bold=True, align=PP_ALIGN.CENTER, margin=0.08, space_after=0):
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
        p.space_after = Pt(space_after)
        _runs(p, para, size, color, bold)


def chip(slide, x, y, w, h, label, fill, color=WHITE, size=20):
    shp = box(slide, x, y, w, h, fill, radius=0.5, name=f"chip {label}")
    shape_text(shp, label, size=size, color=color)
    return shp


def badge(slide, x, y, d, label, fill, size=30, color=WHITE):
    shp = box(slide, x, y, d, d, fill, shape=MSO_SHAPE.OVAL, name=f"badge {label}")
    shape_text(shp, label, size=size, margin=0, color=color)
    return shp


def arrow(slide, x, y, w, h, fill=BASE_LIGHT, shape=MSO_SHAPE.RIGHT_ARROW):
    return box(slide, x, y, w, h, fill, shape=shape, name="arrow")


def steps(slide, x, y, w, items, gap=1.3, size=22, d=0.85, color=MAROON):
    for i, item in enumerate(items):
        yy = y + i * gap
        badge(slide, x + 0.05, yy, d, str(i + 1), color, size=26)
        h = gap - 0.1
        text(slide, x + d + 0.35, yy + d / 2 - h / 2, w - d - 0.35, h, [item], size=size, anchor=MSO_ANCHOR.MIDDLE)


def notes(slide, t):
    slide.notes_slide.notes_text_frame.text = t


def table(slide, x, y, col_w, rows, row_h, size=19, fills=None, bold_cols=(), header=MAROON, center_cols=()):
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
                f = fills[i][j] if fills and fills[i] and fills[i][j] else (WHITE if i % 2 else GRAY_BOX)
                c.fill.fore_color.rgb = rgb(f)
            c.text_frame.word_wrap = True
            p = c.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT if j in center_cols else PP_ALIGN.LEFT
            _runs(p, rows[i][j], size, WHITE if i == 0 else INK, bold=(i == 0 or j in bold_cols))
    return tbl


def axis_style(axis, title_, fmt, top=None, unit=None, grid=False):
    axis.minimum_scale = 0
    if top is not None:
        axis.maximum_scale = top
    if unit is not None:
        axis.major_unit = unit
    axis.tick_labels.number_format = fmt
    axis.tick_labels.number_format_is_linked = False
    axis.tick_labels.font.size = Pt(17)
    axis.has_major_gridlines = grid
    if grid:
        axis.major_gridlines.format.line.color.rgb = rgb("E3E6EA")
        axis.format.line.fill.background()
    else:
        axis.format.line.color.rgb = rgb("C9CED4")
    if title_:
        axis.has_title = True
        axis.axis_title.text_frame.text = title_
        rr = axis.axis_title.text_frame.paragraphs[0].runs[0]
        rr.font.size = Pt(18)
        rr.font.bold = False
        rr.font.color.rgb = rgb(GRAY)


def chart_base(ch, legend):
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


def fmt_int(v):
    return f"{v:,.0f}".replace("-", "−")


# ---------- numbers used on several slides ----------
e1 = np.exp(1.0)
keep10 = e1 / (e1 + 9)                       # coin-style GRR on 10 cities at eps = 1
clean_seen = 1 - keep10                      # a correct row is reported with a wrong city
err_seen = 1 - 1 / (e1 + 9)                  # a wrong row is reported with a wrong city
dirty_seen = 0.95 * clean_seen + 0.05 * err_seen
A, D, C = DEMO["audit"], DEMO["detect"], DEMO["clean"]
TRUE_ERR = DEMO["true_error_rate"]
mae_pts = PILOT["mae_ignored"] * 100

# =====================================================================
# 1. Title (template slide, text replaced)
# =====================================================================
s = TITLE_SLIDE
s.shapes.title.text = "Can We Still See Data Errors Through the Noise?"
tb = next(sh for sh in s.shapes if sh.name == "TextBox 6")
paras = tb.text_frame.paragraphs
paras[0].runs[0].text = "Checking data quality under local differential privacy"
paras[1].runs[0].text = "Yang Xiao"
r = paras[2].runs
r[0].text, r[1].text, r[2].text, r[3].text = "Course: ", "CAS 764", "      Report: ", "Midterm project status"
for extra in r[4:]:
    extra.text = ""
paras[3].runs[0].text = "Dept. of Computing & Software, McMaster University  ·  October 22, 2026"
for extra in paras[3].runs[1:]:
    extra.text = ""
notes(s, "Good morning, everyone. My name is Yang Xiao, and this is my midterm update for my CAS 764 project.\n\n"
         "The title asks a simple question: when data is protected by privacy noise, can we still see the errors in "
         "it? Let me start with some background.")

# =====================================================================
# 2. Background: why the server must not see the data
# =====================================================================
s = new_slide("Background: the server must not see your data",
              "Local differential privacy: each device adds noise before it sends anything")
for i in range(3):
    y = 3.05 + i * 0.9
    shp = box(s, 0.9, y, 3.7, 0.75, GRAY_BOX, name=f"device {i + 1}")
    shape_text(shp, [[("Device  ", {"bold": True, "color": INK, "size": 19}),
                      ("data stays here", {"bold": False, "color": GRAY, "size": 17})]])
    arrow(s, 4.85, y + 0.17, 3.9, 0.42)
text(s, 4.7, 5.75, 4.2, 0.5, "sends only a noisy report", size=17, color=GRAY, align=PP_ALIGN.CENTER)
shp = box(s, 9.0, 3.05, 4.1, 2.55, MAROON, name="server")
shape_text(shp, [[("Server", {"size": 26})], [("never sees a raw record", {"bold": False, "size": 19})]])
text(s, 13.9, 3.05, 7.4, 2.55, [[("Why? ", {"color": MAROON}),
                                 ("The collector is not trusted, or not allowed by law, to see personal data.",
                                  {"color": INK})]], size=27, bold=True, anchor=MSO_ANCHOR.MIDDLE)
for x, tint, col, head, items in [
    (0.9, MAROON_TINT, MAROON, "Why not just collect the raw data?", [
        "Privacy laws such as GDPR [1] require collecting only the personal data that is needed.",
        "A server that stores everyone's raw data is a target for leaks and attacks.",
        "People answer more honestly when nobody can see their real answer [2]."]),
    (11.35, BLUE_TINT, BLUE, "Local differential privacy (LDP)", [
        "Each device adds random noise before it sends anything.",
        "No single report can be trusted, so each person is protected.",
        "Deployed at scale: Google Chrome settings [3], Apple emoji and new words [4], Microsoft Windows "
        "telemetry [5]."]),
]:
    box(s, x, 6.45, 9.95, 4.05, tint, name=head)
    text(s, x + 0.45, 6.75, 9.05, 0.6, head, size=25, bold=True, color=col)
    text(s, x + 0.45, 7.5, 9.05, 2.9, items, size=20, bullets=col, space_after=8)
notes(s, "Let me start with the setting. Many companies collect data from our phones and computers. But often the "
         "collector is not trusted, or not allowed by law, to see personal data. Privacy laws like GDPR say: collect "
         "only what you need. And a server that stores everyone's raw data is a target for leaks.\n\n"
         "So they use local differential privacy, or LDP. Each device adds random noise before it sends anything. No "
         "single report can be trusted, so each person is protected.\n\n"
         "This is used in practice. Google uses it for Chrome settings, Apple for popular emoji and new words, and "
         "Microsoft for Windows usage data. In all of these, the server never sees anyone's real data.")

# =====================================================================
# 3. Background: how LDP works
# =====================================================================
s = new_slide("Background: how LDP works",
              "Randomized response: each answer is noisy, but the total is still accurate")
text(s, 0.9, 3.0, 11.8, 0.6, "Survey question: “Do you smoke?”", size=25, bold=True)
steps(s, 0.9, 3.95, 11.7, ["Each person flips a coin. Heads: answer truthfully.",
                           "Tails: flip again, and answer “yes” for heads, “no” for tails.",
                           "The server sees only the answer. Any single “yes” may come from the coin."])
box(s, 0.9, 8.05, 11.75, 2.45, GRAY_BOX, name="takeaway")
text(s, 1.3, 8.25, 11.0, 2.1, [
    [("Noise for each person, accuracy for the crowd. ", {"bold": True}),
     ("More users give a smaller error; stronger privacy gives more noise.", {})],
    [("Key trick: ", {"bold": True, "color": MAROON}),
     ("the server knows how the noise was added, so it can remove it. The whole method is built on this.", {})]],
     size=21, space_after=10)
box(s, 13.4, 3.0, 7.9, 7.5, MAROON, name="worked example")
for i, (big, lab) in enumerate([("30%", "really smoke"),
                                ("40%", "answer “yes”: a quarter of all answers are coin “yes”"),
                                ("30%", "server's estimate: (40% − 25%) ÷ 0.5")]):
    y = 3.25 + i * 2.4
    text(s, 13.9, y, 6.9, 1.15, big, size=66, bold=True, color=WHITE)
    text(s, 13.9, y + 1.2, 6.9, 0.9, lab, size=20, color=WHITE)
notes(s, "Here is how LDP works, with a classic example. We ask people: do you smoke? Each person flips a coin. Heads, "
         "they tell the truth. Tails, they flip again and answer yes or no at random.\n\n"
         "Any single yes could come from the coin, so nobody can be blamed. But the server can still find the total. "
         "If thirty percent really smoke, the server sees forty percent yes, because a quarter of all answers are "
         "random yes. It removes that part and gets back to thirty percent.\n\n"
         "Please remember this trick: the server knows how the noise was added, so it can remove it. My whole method "
         "is built on it.")

# =====================================================================
# 4. Background: rules and data errors
# =====================================================================
s = new_slide("Background: rules and data errors",
              "Data cleaning finds errors by checking each row against known rules")
text(s, 1.2, 3.1, 11.3, 5.0, [
    [("A public table, ", {"bold": True}),
     ("for example from Canada Post, gives the correct city for every postal code.", {})],
    [("In data-cleaning terms, this is a functional dependency postal code → city whose correct values are "
      "known (a constant CFD [10]).", {"color": GRAY, "size": 19})],
    [("A row that breaks the rule is a ", {}), ("data error", {"bold": True, "color": MAROON}),
     (": a typo, or an old address database.", {})],
    [("Cleaning tools such as HoloClean [11] find these rows by checking them one by one.", {})],
], size=23, space_after=18)
box(s, 0.9, 8.6, 11.75, 1.5, MAROON_TINT, name="key point")
text(s, 1.3, 8.6, 11.0, 1.5, "Key point: data cleaning needs to see every row.", size=26, bold=True, color=MAROON,
     anchor=MSO_ANCHOR.MIDDLE)
text(s, 13.6, 3.05, 7.7, 0.5, "Public table: L8S → Hamilton, M5V → Toronto", size=20, bold=True, color=GRAY)
rows = [["FSA", "City", "Issue"], ["L8S", "Hamilton", ""], ["L8S", "Hamilton", ""], ["M5V", "Toronto", ""],
        ["L8S", "Toronto", "old database"], ["M5V", "Toront", "typo"]]
fills = [None, [None] * 3, [None] * 3, [None] * 3, [RED_TINT] * 3, [RED_TINT] * 3]
table(s, 13.6, 3.7, [1.6, 2.9, 3.2], rows, row_h=0.72, size=21, fills=fills)
text(s, 13.6, 8.2, 7.7, 1.0, "The two red rows break the rule.", size=19, color=GRAY, italic=True)
notes(s, "The second piece of background is data errors. Data often follows rules. For example, Canada Post has a "
         "public table that gives the correct city for every postal code. In data cleaning, this is a special kind of "
         "functional dependency where the correct values are known.\n\n"
         "A row that breaks the rule is a data error, like a typo or an old address database. Cleaning tools like "
         "HoloClean find these rows by checking them one by one. But notice: they need to see every row.")

# =====================================================================
# 5. The problem: the conflict
# =====================================================================
s = new_slide("The problem", "Privacy says: never look at the data. Data cleaning says: look at every row.")
rows = [["", "Without LDP", "With LDP"],
        ["Privacy", "Everyone's real data is exposed", "Protected"],
        ["Data-quality checks", "Easy: look at every row", "Impossible with today's tools"]]
fills = [None, [GRAY_BOX, RED_TINT, BLUE_TINT], [GRAY_BOX, BLUE_TINT, RED_TINT]]
table(s, 0.9, 3.0, [4.4, 8.0, 8.0], rows, row_h=0.85, size=22, fills=fills, bold_cols=(0,))
box(s, 0.9, 5.95, 20.4, 3.25, MAROON_TINT, name="goal")
text(s, 1.35, 6.2, 19.5, 0.6, "Goal", size=25, bold=True, color=MAROON)
text(s, 1.35, 6.9, 19.5, 2.2, [
    [("Keep the privacy of LDP, but give back the ability to check data quality. ", {"bold": True}),
     ("Using only the noisy reports and the public table, can the server tell", {})],
    [("(1) how many records are wrong,   (2) which errors repeat,   (3) and still produce accurate counts?",
      {"bold": True, "color": MAROON})]], size=24, space_after=14)
text(s, 0.9, 9.5, 20.4, 0.9, "Even a postal code needs protection: postal code + gender + birth date identify most "
                             "Americans (87% in [6], 63% in [7]).", size=19, color=GRAY)
notes(s, "Now we can state the problem. The table shows a conflict. Without LDP, the company sees everyone's real "
         "data, which is bad for privacy, but checking data quality is easy. With LDP, privacy is protected, but data "
         "cleaning becomes impossible, because nobody can look at the rows.\n\n"
         "And a postal code really is sensitive: together with gender and birth date, it identifies most Americans.\n\n"
         "So my goal is to keep the privacy of LDP, but give back the ability to check data quality. Using only the "
         "noisy reports and the public table, can the server tell how many records are wrong, which errors repeat, "
         "and still produce accurate counts?")

# =====================================================================
# 6. Why hard
# =====================================================================
s = new_slide("Why is this hard?", "Real errors look like noise, and they are tiny compared with it")
text(s, 0.9, 2.85, 6.8, 0.5, "What the users really hold", size=20, bold=True)
truth = [["FSA", "City", "Truth"], ["L8S", "Hamilton", "correct"], ["L8S", "Hamilton", "correct"],
         ["M5V", "Toronto", "correct"], ["L8S", "Toronto", "error"], ["M5V", "Toront", "error"]]
table(s, 0.9, 3.35, [1.45, 2.6, 2.45], truth, row_h=0.55, size=18,
      fills=[None, [None] * 3, [None] * 3, [None] * 3, [RED_TINT] * 3, [RED_TINT] * 3])
arrow(s, 7.65, 4.75, 1.4, 0.5, MAROON)
text(s, 7.35, 4.15, 2.0, 0.5, "LDP noise", size=17, bold=True, color=MAROON, align=PP_ALIGN.CENTER)
text(s, 9.3, 2.85, 12.0, 0.5, "What the server sees", size=20, bold=True)
q = MAROON_TINT
seen = [["FSA", "City", "Server's view"], ["L8S", "Ottawa", "breaks the rule: error or noise?"],
        ["L8S", "Hamilton", "looks fine"], ["M5V", "Hamilton", "breaks the rule: error or noise?"],
        ["L8S", "Toronto", "breaks the rule: error or noise?"], ["M5V", "Toronto", "looks fine (the typo is hidden)"]]
table(s, 9.3, 3.35, [1.45, 2.6, 7.95], seen, row_h=0.55, size=18,
      fills=[None, [q] * 3, [None] * 3, [q] * 3, [q] * 3, [None] * 3])
for i, (h_, body) in enumerate([
    ("Errors look like noise", [[("Every row that breaks the rule could be a real error or just noise. Row by row, "
                                  "the server cannot tell.", {})]]),
    ("Errors are tiny next to the noise", [
        [("Clean data: the server already sees ", {}), (f"{clean_seen:.1%}", {"bold": True, "color": MAROON}),
         (" of rows breaking the rule. With 5% errors: ", {}), (f"{dirty_seen:.1%}", {"bold": True, "color": MAROON}),
         (".", {})],
        [("(10 cities, ε = 1, only the city is randomized)", {"size": 17, "color": GRAY})]]),
]):
    x = 0.9 + i * 10.45
    box(s, x, 7.1, 9.95, 3.4, WHITE, line=MAROON, name=f"difficulty {i + 1}")
    badge(s, x + 0.45, 7.45, 0.85, str(i + 1), MAROON, size=26)
    text(s, x + 1.6, 7.45, 7.9, 0.85, h_, size=24, bold=True, color=MAROON, anchor=MSO_ANCHOR.MIDDLE)
    text(s, x + 1.6, 8.45, 7.9, 1.95, body, size=21, space_after=6)
notes(s, "Why is this hard? On the left is what users really hold, with two real errors. On the right is what the "
         "server sees after the noise. Some cities were changed by the noise. So every row that breaks the rule could "
         "be a real error, or just noise. Row by row, there is no way to tell. The noise can even hide a real error, "
         "like the typo in the last row.\n\n"
         "Second, the real errors are tiny compared with the noise. In a simple setting with ten cities, if the data "
         f"is completely clean, the server already sees {clean_seen * 100:.1f} percent of rows breaking the rule. If "
         f"five percent of the data is wrong, it sees {dirty_seen * 100:.1f} percent. The real signal is less than one "
         "percentage point.")

# =====================================================================
# 7. First observation (pilot)
# =====================================================================
s = new_slide("First observation", "The obvious fixes fail: enforcing the rule hides every error, ignoring it drowns "
                                   "them in noise")
text(s, 0.9, 2.85, 13.0, 0.5, f"Estimated vs. true error rate  ·  ε = {PILOT['eps']:g}, "
                              f"{PILOT['n']:,} users, {PILOT['runs']} runs per point", size=20, bold=True)
cd = XyChartData()
ideal = cd.add_series("Perfect estimate")
ideal.add_data_point(0, 0)
ideal.add_data_point(0.3, 0.3)
ign = cd.add_series("Ignore the rule")
dev = cd.add_series("Enforce the rule on the device")
for q_ in PILOT["points"]:
    ign.add_data_point(q_["true"], q_["ignored"])
    dev.add_data_point(q_["true"], q_["on_device"])
gf = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, Inches(0.7), Inches(3.4), Inches(13.4), Inches(7.1), cd)
gf.name = "chart pilot"
ch = gf.chart
chart_base(ch, legend=True)
# python-pptx returns the same valAx for value_axis and category_axis on XY charts, so pick each by position
axes = {ax.find(qn("c:axPos")).get("val"): ValueAxis(ax) for ax in ch._chartSpace.valAx_lst}
y_max = max(0.35, round(max(q_["ignored"] for q_ in PILOT["points"]) + 0.05, 1))
axis_style(axes["l"], "estimated error rate", "0%", y_max, 0.1, grid=True)
axis_style(axes["b"], "true error rate", "0%", 0.35, 0.05)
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
    (MAROON, "Enforce the rule on the device", "Users send only the postal code; the city comes from the table. "
                                               "The server always sees 0% errors."),
    (BASE, "Ignore the rule", f"Right on average, but one run is off by about {mae_pts:.0f}{NBSP}percentage points."),
]):
    y = 3.1 + i * 2.6
    badge(s, 14.6, y + 0.08, 0.45, "", col)
    text(s, 15.3, y, 6.0, 0.95, head, size=23, bold=True, color=col if col != BASE else GRAY)
    text(s, 15.3, y + 1.0, 6.0, 1.5, body, size=20)
box(s, 14.6, 8.55, 6.7, 1.95, BLUE_TINT, name="need")
text(s, 15.0, 8.55, 5.9, 1.95, "We need a third way that sees the errors through the noise.", size=22, bold=True,
     color=BLUE, anchor=MSO_ANCHOR.MIDDLE)
notes(s, "So what about the obvious fixes? This is my first observation. The x-axis is the true error rate, and the "
         "y-axis is the error rate the server estimates. A perfect method would sit on the dashed line.\n\n"
         "The red points enforce the rule on the device: users only send the postal code, and the city is filled in "
         "from the table. The server always sees zero errors, no matter how dirty the data is.\n\n"
         f"The gray points ignore the rule. They are right on average, but one run is off by about {mae_pts:.0f} "
         "percentage points. So neither obvious fix works.")

# =====================================================================
# 8. Related work
# =====================================================================
s = new_slide("Related work", "Each line of work covers one side of the problem")
cw = (20.4 - 2 * 0.5) / 3
for i, (head, refs, does, missing, tint, col) in enumerate([
    ("LDP statistics", "RAPPOR [3], Wang et al. [8], CALM [9]", "Accurate counts under LDP.",
     "Assumes the data is correct.", MAROON_TINT, MAROON),
    ("Rule-based data cleaning", "HoloClean [11], BART [12]", "Finds and repairs rows that break rules.",
     "Needs the raw rows.", BLUE_TINT, BLUE),
    ("Cleaning + privacy", "PrivateClean [13], PACAS [14], DP inconsistency measures [15]",
     "Cleans randomized data but assumes the cleaning is right [13]; anonymized cleaning service [14]; measures "
     "how dirty data is, under central DP [15].",
     "Telling real errors from LDP noise.", MAROON_TINT, MAROON),
]):
    x = 0.9 + i * (cw + 0.5)
    box(s, x, 3.0, cw, 5.9, tint, name=head)
    text(s, x + 0.45, 3.35, cw - 0.9, 0.6, head, size=25, bold=True, color=col)
    text(s, x + 0.45, 4.05, cw - 0.9, 0.9, refs, size=18, color=GRAY)
    text(s, x + 0.45, 4.95, cw - 0.9, 3.85, [[("Does: ", {"bold": True}), (does, {})],
                                             [("Missing: ", {"bold": True, "color": col}), (missing, {})]],
         size=20, space_after=16)
box(s, 0.9, 9.2, 20.4, 1.3, GRAY_BOX, name="gap")
text(s, 1.35, 9.2, 19.5, 1.3, [[("Gap: ", {"bold": True, "color": MAROON}),
                                ("telling real errors from noise when the server only sees LDP reports.",
                                 {"bold": True})]], size=24, anchor=MSO_ANCHOR.MIDDLE)
notes(s, "Related work covers each side, but not this question. LDP statistics, like RAPPOR and CALM, give accurate "
         "counts, but assume the data is correct. Data cleaning, like HoloClean, finds errors, but needs the raw "
         "rows.\n\n"
         "The closest work is PrivateClean. It cleans randomized data, but it assumes the cleaning is correct, and "
         "never asks whether a violation is a real error or just noise. That is the gap I target.")

# =====================================================================
# 9. Approach overview
# =====================================================================
s = new_slide("Approach: one tool, used three times",
              "Remove the known noise, and know how large the leftover error is")
box(s, 0.9, 3.0, 5.7, 7.5, MAROON, name="tool")
text(s, 1.35, 3.35, 4.8, 0.6, "The tool", size=26, bold=True, color=WHITE)
text(s, 1.35, 4.2, 4.8, 6.1, [
    "The server knows how the noise was added, so it can remove it.",
    "It also knows how large the leftover error is.",
    [("Same trick as the smoking example: 40% → 30%.", {"italic": True})]], size=22, color=WHITE, space_after=18)
rows9 = [
    ("10% of users", "check their own record against the public table, answer yes/no with the coin",
     "① Audit", "remove the coin noise", "How many are wrong?"),
    ("90% of users", "send a noisy (postal code, city)",
     "② Detect", "denoise each rule-breaking pair; compare with its error bar", "Which errors repeat?"),
    ("", "", "③ Clean", "keep allowed pairs + detected errors; drop the rest", "Accurate counts"),
]
for i, (who, what, step, how, out) in enumerate(rows9):
    y = 3.0 + i * 2.6
    if who:
        shp = box(s, 7.1, y, 4.2, 2.1, GRAY_BOX, name=f"users {i}")
        shape_text(shp, [[(who, {"bold": True, "color": INK, "size": 21})],
                         [(what, {"bold": False, "color": GRAY, "size": 17})]], margin=0.15, space_after=4)
        arrow(s, 11.45, y + 0.82, 0.75, 0.45)
    shp = box(s, 12.3, y, 5.0, 2.1, MAROON_TINT, line=MAROON, line_w=1.5, name=f"step {i}")
    shape_text(shp, [[(step, {"bold": True, "color": MAROON, "size": 23})],
                     [(how, {"bold": False, "color": INK, "size": 17})]], margin=0.15, space_after=4)
    arrow(s, 17.45, y + 0.82, 0.75, 0.45)
    shp = box(s, 18.3, y, 3.0, 2.1, BLUE_TINT, name=f"output {i}")
    shape_text(shp, [[(out, {"bold": True, "color": BLUE, "size": 20})], [(f"Q{i + 1}", {"color": GRAY, "size": 17})]],
               margin=0.12)
arrow(s, 14.55, 7.77, 0.5, 0.36, BASE_LIGHT, shape=MSO_SHAPE.DOWN_ARROW)
notes(s, "Here is my approach. It uses just one tool, three times. The tool is the smoking trick: the server knows how "
         "the noise was added, so it can remove it, and it also knows how large the leftover error is.\n\n"
         "The users are split into two groups. Ten percent check their own record against the public table, and "
         "answer one yes-or-no question. That is step one, and it tells how many records are wrong. The other ninety "
         "percent send a noisy postal code and city. From these, step two finds which errors repeat, and step three "
         "builds an accurate table of counts.\n\n"
         f"I will walk through each step with one example: {DEMO['n']:,} users, and five percent errors.")

# =====================================================================
# 10. Step 1: audit
# =====================================================================
s = new_slide("Step 1 · Audit", "How many records are wrong? Ask one yes/no question, with the coin")
steps(s, 0.9, 3.15, 11.8, [
    "The phone looks up its postal code in the public table: does my city match?",
    "It answers “is my record wrong?” with the coin from the smoking example.",
    [("The server removes the coin part: ", {}),
     (f"({A['seen_yes']:.1%} − 25%) ÷ 0.5 = {A['estimate']:.1%}", {"bold": True})]], gap=1.55)
box(s, 0.9, 8.0, 11.75, 2.5, GRAY_BOX, name="why one bit")
text(s, 1.3, 8.0, 11.0, 2.5, [[("Why only one bit? ", {"bold": True, "color": MAROON}),
                               ("A yes/no question is the least noisy question under LDP, so 10% of the users are "
                                "enough. It also counts errors that are too spread out to see one by one.", {})]],
     size=21, anchor=MSO_ANCHOR.MIDDLE)
box(s, 13.4, 3.0, 7.9, 7.5, MAROON, name="audit result")
text(s, 13.9, 3.3, 6.9, 0.6, "Worked example", size=20, bold=True, color=WHITE)
text(s, 13.9, 3.9, 6.9, 0.9, f"{A['users']:,} of {DEMO['n']:,} users answer · ε = ln 3", size=18, color=WHITE)
for i, (big, lab) in enumerate([(f"{A['estimate']:.1%}", f"estimated error rate (± {A['margin'] * 100:.1f} points)"),
                                (f"{TRUE_ERR:.1%}", "true error rate")]):
    y = 5.0 + i * 2.6
    text(s, 13.9, y, 6.9, 1.2, big, size=72, bold=True, color=WHITE)
    text(s, 13.9, y + 1.3, 6.9, 0.8, lab, size=20, color=WHITE)
notes(s, "Step one, the audit. Each phone looks up its postal code in the public table and checks if the city "
         "matches. Then it answers: is my record wrong? It uses the same coin as the smoking example.\n\n"
         f"In the example, {A['users']:,} users answer. The server sees {A['seen_yes'] * 100:.1f} percent yes. It removes "
         f"the coin part and gets {A['estimate'] * 100:.1f} percent, give or take about {A['margin'] * 100:.0f} points. "
         f"The true value is {TRUE_ERR * 100:.0f} percent.\n\n"
         "Why only one question? Because a yes-or-no question is the least noisy thing we can ask under LDP.")

# =====================================================================
# 11. Step 2: detect
# =====================================================================
viol = sorted([r_ for r_ in D["rows"] if not r_["allowed"]], key=lambda r_: -r_["estimate"])
shown = viol[:3] + [viol[-1]]
rest = viol[3:-1]
s = new_slide("Step 2 · Detect", "Which errors repeat? Denoise each rule-breaking pair and compare it with its "
                                 "error bar")
steps(s, 0.9, 3.15, 9.6, [
    f"{D['users']:,} users send a noisy (postal code, city). Each tells the truth only {D['p_keep']:.1%} of the time.",
    f"So every pair gets about {D['q_other'] * D['users']:,.0f} reports, even pairs nobody really has.",
    [("Denoise each pair. With no real errors, a rule-breaking pair is ", {}),
     (f"0{NBSP}±{NBSP}{D['sigma']:,.0f}", {"bold": True}), (". Above ", {}),
     (f"3{NBSP}×{NBSP}{D['sigma']:,.0f}{NBSP}≈{NBSP}{D['threshold']:,.0f}", {"bold": True, "color": MAROON}),
     (": a real, repeated error.", {})]], gap=2.1, size=21)
rows11 = [["Rule-breaking pair", "Seen", "Denoised", "Decision"]]
fills11 = [None]
for r_ in shown:
    real = r_["decision"] == "REAL ERROR"
    rows11.append([f"{r_['code']}, {r_['city']}", fmt_int(r_["seen"]), fmt_int(r_["estimate"]),
                   [("Real error", {"bold": True, "color": MAROON})] if real else "noise → 0"])
    fills11.append([MAROON_TINT] * 4 if real else None)
rows11.insert(4, [f"{len(rest)} more pairs", f"~{np.mean([r_['seen'] for r_ in rest]):,.0f}",
                  f"{fmt_int(min(r_['estimate'] for r_ in rest))} to {fmt_int(max(r_['estimate'] for r_ in rest))}",
                  "noise → 0"])
fills11.insert(4, None)
text(s, 11.0, 2.85, 10.3, 0.5, f"Worked example  ·  line at {D['threshold']:,.0f}", size=20, bold=True)
table(s, 11.0, 3.4, [3.6, 1.5, 2.6, 2.6], rows11, row_h=0.72, size=19, fills=fills11, center_cols=(1, 2))
true_l8s = next(r_["true"] for r_ in D["rows"] if r_["code"] == "L8S" and r_["city"] == "Toronto")
typo_rng = (min(r_["true"] for r_ in viol[1:]), max(r_["true"] for r_ in viol[1:]))
box(s, 11.0, 8.0, 10.3, 2.5, BLUE_TINT, name="takeaway")
text(s, 11.4, 8.0, 9.5, 2.5, [[("Only L8S → Toronto crosses the line: ", {"bold": True, "color": BLUE}),
                               (f"the old address database ({true_l8s:,} people). The random typos are spread over "
                                f"{len(viol) - 1} pairs ({typo_rng[0]}–{typo_rng[1]} people each): too small to see one "
                                "by one, but Step 1 already counted them.", {})]], size=19, anchor=MSO_ANCHOR.MIDDLE)
notes(s, f"Step two finds where the errors are. The other {D['users']:,} users send a noisy postal code and city. Each "
         f"person tells the truth only {D['p_keep'] * 100:.1f} percent of the time; otherwise they report a random "
         "pair.\n\n"
         f"So the raw numbers are almost all noise: every pair gets about {D['q_other'] * D['users']:,.0f} reports, even "
         "pairs that nobody really has.\n\n"
         "The server removes the known noise from each pair. For a pair that breaks the rule, the result should be "
         f"close to zero, give or take about {D['sigma']:,.0f} people. So we draw a line at three times that, about "
         f"{D['threshold']:,.0f}. Above the line means a real, repeated error. Below the line means noise.\n\n"
         "Only one pair crosses the line: L8S with Toronto. That is exactly the old address database. The random typos "
         "are too spread out to see one by one, but step one already counted them.")

# =====================================================================
# 12. Step 3: clean the table
# =====================================================================
s = new_slide("Step 3 · Clean the table", "Keep the allowed pairs and the detected errors; everything else is noise")
text(s, 0.9, 2.85, 12.5, 0.5, "People put in the wrong cell of the count table  ·  worked example, one run", size=20,
     bold=True)
labels = ["Ignore the rule", "Enforce the rule", "Ours: allowed + detected"]
vals = [C["ignore"]["misplaced"], C["enforce"]["misplaced"], C["ours"]["misplaced"]]
cd = CategoryChartData()
cd.categories = labels
cd.add_series("people misplaced", vals)
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.7), Inches(3.4), Inches(12.6), Inches(6.3), cd)
gf.name = "chart clean"
text(s, 0.9, 9.85, 12.5, 0.65, "One run. Not always the best: with scattered errors and little noise, ignoring the "
                               "rule wins. The final report maps when.", size=18, color=GRAY, italic=True)
ch = gf.chart
chart_base(ch, legend=False)
axis_style(ch.value_axis, "people misplaced (lower is better)", "#,##0", grid=True)
ch.category_axis.tick_labels.font.size = Pt(18)
ch.category_axis.format.line.color.rgb = rgb("C9CED4")
plot = ch.plots[0]
plot.gap_width = 70
plot.has_data_labels = True
plot.data_labels.number_format = "#,##0"
plot.data_labels.number_format_is_linked = False
plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
plot.data_labels.font.size = Pt(20)
plot.data_labels.font.bold = True
plot.data_labels.font.color.rgb = rgb(INK)
for i, col in enumerate([BASE, MAROON, BLUE]):
    pt = plot.series[0].points[i]
    pt.format.fill.solid()
    pt.format.fill.fore_color.rgb = rgb(col)
for i, (lab, col, body) in enumerate([
    ("Ignore the rule", BASE, f"keeps the noise of all {len(viol)} impossible pairs in the table."),
    ("Enforce the rule", MAROON, f"erases the real error: L8S → Toronto becomes 0 (truth {DEMO['l8s_toronto_true']:,})."),
    ("Ours", BLUE, "removes only what is noise."),
]):
    y = 3.0 + i * 1.65
    chip(s, 13.9, y, 3.6, 0.62, lab, col, size=18)
    text(s, 13.9, y + 0.72, 7.4, 0.9, body, size=19)
box(s, 13.9, 8.05, 7.4, 2.45, GRAY_BOX, name="how we score")
text(s, 14.25, 8.05, 6.8, 2.45, [
    [("How we score: ", {"bold": True, "color": MAROON}),
     ("compare with the true table cell by cell; people misplaced = sum of |estimated − true| ÷ 2.", {})],
    [("Any count, e.g. “how many in Hamilton?”, is off by at most this number.", {"color": GRAY})]],
     size=18, space_after=6, anchor=MSO_ANCHOR.MIDDLE)
notes(s, "Step three builds the final table of counts. We keep the pairs that the rule allows, plus the real errors "
         "from step two, and set everything else to zero.\n\n"
         "To score a table, we compare it with the true table, cell by cell, and count how many people end up in the "
         "wrong cell. Any count, like how many people live in Hamilton, is off by at most this number.\n\n"
         f"In this run, ignoring the rule misplaces about {C['ignore']['misplaced']:,.0f} people, enforcing it about "
         f"{C['enforce']['misplaced']:,.0f}, and our way about {C['ours']['misplaced']:,.0f}. But this is one run, and "
         "our way is not always best: when errors are scattered and the noise is small, ignoring the rule wins. "
         "Finding out when is part of the final report.")

# =====================================================================
# 12b. What LDP lets us find
# =====================================================================


def min_share(n_users, eps, k=20, report=0.9, z=3.0):
    """Smallest share of users a wrong pair needs before it crosses the z-sigma line (GRR over k pairs).

    Only the reporting share of users sends pairs, so the pattern and the noise both live in that group.
    """
    e = np.exp(eps)
    p_, q_ = e / (e + k - 1), 1 / (e + k - 1)
    m = report * n_users
    return z * np.sqrt(q_ * (1 - q_) / m) / (p_ - q_)


s = new_slide("What can the server find under LDP?",
              "Every error can be counted; only errors shared by many users can be located")
rows_f = [["Kind of error", "Counted?", "Located?"],
          ["Repeated by many users (old database, common typo)", "Yes", "Yes"],
          ["Repeated, but by few users", "Yes", "No"],
          ["Scattered, all different", "Yes", "No"]]
yes, no = BLUE_TINT, RED_TINT
table(s, 0.9, 3.0, [6.9, 2.0, 2.0], rows_f, row_h=0.78, size=19, bold_cols=(0,),
      fills=[None, [None, yes, yes], [None, yes, no], [None, yes, no]])
text(s, 0.9, 6.25, 10.9, 0.6, "Real data mixes both kinds, and many errors repeat because one cause keeps making "
                              "them [19, 20].", size=17, color=GRAY, italic=True)
text(s, 12.4, 2.85, 8.9, 0.5, "A wrong pair must be shared by at least …", size=19, bold=True)
rows_t = [["Users", "ε ≈ 1.1", "ε = 2"]] + [
    [label, f"{min_share(nn, np.log(3)):.1%}", f"{min_share(nn, 2.0):.2%}"]
    for label, nn in [("100,000", 1e5), ("1 million", 1e6), ("10 million", 1e7)]]
table(s, 12.4, 3.4, [3.3, 2.7, 2.7], rows_t, row_h=0.7, size=19, bold_cols=(0,), center_cols=(1, 2))
text(s, 12.4, 6.3, 8.9, 0.5, "… of all users. More users or a larger ε → smaller errors can be found.", size=17,
     color=GRAY)
found = [p_ for p_ in MULTI["patterns"] if p_["found"]]
missed = [p_ for p_ in MULTI["patterns"] if not p_["found"]]
box(s, 0.9, 7.05, 9.95, 3.45, MAROON_TINT, name="multi example")
text(s, 1.3, 7.25, 9.2, 0.55, f"Example: {len(MULTI['patterns'])} repeated errors at once", size=21, bold=True,
     color=MAROON)
text(s, 1.3, 7.9, 9.2, 2.5, [
    [("Found: ", {"bold": True}), ("; ".join(f"{p_['code']} → {p_['city']} ({p_['size']:,} people)" for p_ in found),
                                   {})],
    [("Missed: ", {"bold": True}), ("; ".join(f"{p_['code']}, {p_['city']} ({p_['size']:,} people, below the line)"
                                              for p_ in missed), {})],
    [("Step 1 still counted all errors: ", {"bold": True}),
     (f"estimated {MULTI['audit_estimate']:.1%}, true {MULTI['true_error_rate']:.1%}.", {})]], size=20, space_after=10)
box(s, 11.35, 7.05, 9.95, 3.45, BLUE_TINT, name="scattered")
text(s, 11.75, 7.25, 9.2, 0.55, "Scattered errors: counted, not located", size=21, bold=True, color=BLUE)
text(s, 11.75, 7.9, 9.2, 2.5, [
    "Locating one scattered error would reveal that person's data, which is exactly what LDP forbids. No LDP method "
    "can do it [21].",
    [("Next: ", {"bold": True}), ("locate them by group, e.g. the error rate per postal code.", {})]], size=20,
     space_after=12)
notes(s, "So what can the server find under LDP? Every error is counted in step one. But step two can only locate a "
         "wrong pair if enough users share it. The cause does not matter: an old database, or a typo that many people "
         "make, both work.\n\n"
         f"The table on the right shows how many users must share a wrong pair: with one hundred thousand users, about "
         f"{min_share(1e5, np.log(3)) * 100:.0f} percent; with one million users, below one percent.\n\n"
         "In a run with three repeated errors at once, the two large ones were found, and the small one was missed. "
         "Single scattered errors can never be located under LDP, by any method, because that would reveal a person's "
         "data. They are still counted. A next step is to locate them by group, for example the error rate per "
         "postal code.")

# =====================================================================
# 13. Evaluation plan
# =====================================================================
s = new_slide("Evaluation plan", "Datasets, metrics and experiments for the final report")
cols = [
    ("Datasets", MAROON, MAROON_TINT, [
        [("Synthetic: ", {"bold": True}), ("I control the error rate and type; up to 10⁶ users.", {})],
        [("UCI Adult [17]: ", {"bold": True}), ("48,842 real census records; public rule education → "
                                                "education-num.", {})],
        [("Tax [16]: ", {"bold": True}), ("a data-cleaning benchmark, with errors added by BART [12].", {})]]),
    ("Metrics, one per step", BLUE, BLUE_TINT, [
        [("Step 1: ", {"bold": True}), ("distance between estimated and true error rate.", {})],
        [("Step 2: ", {"bold": True}), ("precision and recall of the detected error patterns.", {})],
        [("Step 3: ", {"bold": True}), ("people put in the wrong cell (total variation distance), which bounds the "
                                        "error of every count query.", {})]]),
    ("Experiments", MAROON, MAROON_TINT, [
        "E1  Audit accuracy vs. ε and audit size",
        "E2  Detection vs. ε, users and error size",
        "E3  Random vs. repeated errors",
        "E4  Counts: ours vs. ignore / enforce",
        "E5  Real data: Adult and Tax",
        "E6  Adaptive: audit first, then choose",
        "E7  Locate scattered errors by group"]),
]
for i, (head, col, tint, items) in enumerate(cols):
    x = 0.9 + i * (cw + 0.5)
    box(s, x, 3.0, cw, 6.6, tint, name=head)
    text(s, x + 0.45, 3.35, cw - 0.9, 0.6, head, size=25, bold=True, color=col)
    text(s, x + 0.45, 4.15, cw - 0.9, 5.3, items, size=20, space_after=12)
text(s, 0.9, 9.85, 20.4, 0.6, "Setup: ε from 0.5 to 4, 10⁴ to 10⁶ users, error rate from 0 to 30%; a Python + NumPy "
                              "simulator.", size=18, color=GRAY)
notes(s, "For the final report, I will use synthetic data, where I control the errors, and two real datasets: UCI "
         "Adult, and Tax, a standard data cleaning benchmark.\n\n"
         "I score each step separately: how close the error rate is, whether we find the right error patterns, and "
         "how many people are put in the wrong cell. And I vary the privacy level, the number of users and the type "
         "of errors, to find out when errors can be seen through the noise.")

# =====================================================================
# 14. Contributions and limitations
# =====================================================================
s = new_slide("Expected contributions and limitations", "What the project adds, and where it stops")
box(s, 0.9, 3.0, 12.2, 7.5, MAROON_TINT, name="contributions")
text(s, 1.35, 3.35, 11.3, 0.6, "Expected contributions", size=25, bold=True, color=MAROON)
for i, (h_, b_) in enumerate([
    ("A new problem: ", "checking data quality when the server only sees LDP reports."),
    ("A three-step method: ", "audit, detect and clean, using only noisy reports and a public table."),
    ("An analysis: ", "when errors are visible through the noise, and an adaptive way to use the rule."),
]):
    y = 4.2 + i * 1.45
    badge(s, 1.35, y, 0.7, str(i + 1), MAROON, size=22)
    text(s, 2.35, y - 0.05, 10.4, 1.35, [[(h_, {"bold": True}), (b_, {})]], size=21)
text(s, 1.35, 8.65, 11.3, 1.7, [
    [("Scientific: ", {"bold": True, "color": MAROON}), ("brings data-cleaning ideas into local privacy.", {})],
    [("Practical: ", {"bold": True, "color": MAROON}),
     ("LDP collectors (telemetry, surveys) can monitor data quality without seeing data.", {})]], size=19)
box(s, 13.5, 3.0, 7.8, 7.5, BLUE_TINT, name="limitations")
text(s, 13.95, 3.35, 6.9, 0.6, "Limitations", size=25, bold=True, color=BLUE)
text(s, 13.95, 4.2, 6.9, 6.1, [
    "The rule must come from a known public table; general FDs are future work.",
    "Categorical data only.",
    "Scattered errors can be counted but not located; no LDP method can locate them [21].",
    "The audit uses up some of the users."], size=21, bullets=BLUE, space_after=16)
notes(s, "I expect three contributions: a new problem, checking data quality under local privacy; a three-step method "
         "that uses only noisy reports and a public table; and an analysis of when errors can be seen through the "
         "noise.\n\n"
         "There are limitations. The rule must come from a known public table. I only handle categorical data. The "
         "server finds error patterns, not individual bad rows; that is on purpose, because LDP hides rows. And the "
         "audit uses up some of the users.")

# =====================================================================
# 15. Status and plan
# =====================================================================
s = new_slide("Status and plan", "Done so far, and what comes next before the final")
box(s, 2.3, 6.26, 17.6, 0.08, MAROON, shape=MSO_SHAPE.RECTANGLE, name="timeline")
for i, (head, sub, items, done) in enumerate([
    ("Now", "midterm", ["Problem defined", "Simulator built", "First versions of Steps 1–3"], True),
    ("Weeks 1–2", "", ["Evaluate Steps 1–3", "Fewer false alarms in Step 2 [18]"], False),
    ("Weeks 3–4", "", ["Random vs. repeated errors", "Adult and Tax data"], False),
    ("Final", "report", ["Adaptive method", "Locate errors by group", "Final report"], False),
]):
    cx = 2.3 + i * (17.6 / 3)
    box(s, cx - 0.3, 6.0, 0.6, 0.6, MAROON if done else WHITE, line=MAROON, line_w=3.0, shape=MSO_SHAPE.OVAL,
        name=f"node {head}")
    text(s, cx - 2.5, 4.3, 5.0, 0.6, head, size=25, bold=True, color=MAROON, align=PP_ALIGN.CENTER)
    text(s, cx - 2.5, 4.95, 5.0, 0.5, sub, size=20, bold=True, color=GRAY, align=PP_ALIGN.CENTER)
    text(s, cx - 2.5, 6.95, 5.0, 3.5, items, size=19, align=PP_ALIGN.CENTER, space_after=6)
notes(s, "Finally, the plan. So far, I have defined the problem, built a simulator, and written first versions of the "
         "three steps. Next, I will evaluate each step properly, and use a better line in step two, with fewer false "
         "alarms. Then I will move to real data. For the final, I will add an adaptive method, and a way to locate "
         "scattered errors by group.")

# =====================================================================
# 16. Thank you (template slide) and 17. backup references
# =====================================================================
notes(THANKS_SLIDE, "Thank you. I am happy to take any questions.")
s = new_slide("Backup · References", "Works cited in this talk")
refs = [
    "[1] Regulation (EU) 2016/679: General Data Protection Regulation (GDPR), Art. 5(1)(c) data minimisation, 2016.",
    "[2] S. L. Warner. Randomized response: A survey technique for eliminating evasive answer bias. JASA 60, 1965.",
    "[3] Ú. Erlingsson, V. Pihur, A. Korolova. RAPPOR: Randomized aggregatable privacy-preserving ordinal response. "
    "CCS 2014.",
    "[4] Apple Differential Privacy Team. Learning with privacy at scale. Apple Machine Learning Journal, 2017.",
    "[5] B. Ding, J. Kulkarni, S. Yekhanin. Collecting telemetry data privately. NeurIPS 2017.",
    "[6] L. Sweeney. Simple demographics often identify people uniquely. CMU Data Privacy Working Paper 3, 2000.",
    "[7] P. Golle. Revisiting the uniqueness of simple demographics in the US population. WPES 2006.",
    "[8] T. Wang, J. Blocki, N. Li, S. Jha. Locally differentially private protocols for frequency estimation. "
    "USENIX Security 2017.",
    "[9] Z. Zhang, T. Wang, N. Li, S. He, J. Chen. CALM: Consistent adaptive local marginal for marginal release "
    "under LDP. CCS 2018.",
    "[10] W. Fan, F. Geerts, X. Jia, A. Kementsietsidis. Conditional functional dependencies for capturing data "
    "inconsistencies. ACM TODS 33, 2008.",
    "[11] T. Rekatsinas, X. Chu, I. F. Ilyas, C. Ré. HoloClean: Holistic data repairs with probabilistic inference. "
    "PVLDB 10, 2017.",
    "[12] P. C. Arocena et al. Messing up with BART: Error generation for evaluating data-cleaning algorithms. "
    "PVLDB 9, 2015.",
    "[13] S. Krishnan, J. Wang, M. J. Franklin, K. Goldberg, T. Kraska. PrivateClean: Data cleaning and differential "
    "privacy. SIGMOD 2016.",
    "[14] Y. Huang, M. Milani, F. Chiang. PACAS: Privacy-aware, data cleaning-as-a-service. IEEE BigData 2018.",
    "[15] Computing inconsistency measures under differential privacy. arXiv:2502.11009, 2025.",
    "[16] X. Chu, I. F. Ilyas, P. Papotti. Holistic data cleaning: Putting violations into context. ICDE 2013.",
    "[17] B. Becker, R. Kohavi. Adult. UCI Machine Learning Repository, 1996.",
    "[18] Y. Benjamini, Y. Hochberg. Controlling the false discovery rate. J. Royal Statistical Society B 57, 1995.",
    "[19] X. Wang, X. L. Dong, A. Meliou. Data X-Ray: A diagnostic tool for data errors. SIGMOD 2015.",
    "[20] Z. Abedjan et al. Detecting data errors: Where are we and what needs to be done? PVLDB 9, 2016.",
    "[21] J. C. Duchi, M. I. Jordan, M. J. Wainwright. Local privacy and minimax bounds: Sharp rates for probability "
    "estimation. NeurIPS 2013.",
]
text(s, 0.9, 2.85, 9.9, 7.8, refs[:11], size=14, space_after=6)
text(s, 11.4, 2.85, 9.9, 7.8, refs[11:], size=14, space_after=6)
notes(s, "Backup slide with the references. Show it only if someone asks about related work.")

# move the thank-you slide to just before the backup slide
thanks_id = next(sid for sid in sld_ids if prs.part.related_part(sid.rId) is THANKS_SLIDE.part)
sld_ids.remove(thanks_id)
sld_ids.insert(len(sld_ids) - 1, thanks_id)

prs.save(OUT)
spoken = [sl.notes_slide.notes_text_frame.text for sl in list(prs.slides)[:-1]]
words = sum(len(t.split()) for t in spoken)
print("saved", os.path.abspath(OUT), "slides:", len(prs.slides), f"spoken words: {words} (~{words / 130:.1f} min)")
