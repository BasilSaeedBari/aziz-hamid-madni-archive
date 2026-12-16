# Builds the bilingual (Urdu + English) deck for
# "Aziz_Hamid_Madni_Thought_and_Artistry_UR" -> Aziz_Hamid_Madni_Presentation.pptx
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.oxml.ns import qn
import os

UR = "Noto Nastaliq Urdu"
SERIF = "Georgia"
SANS = "Segoe UI"

BG = RGBColor(0xF6, 0xF0, 0xE4)
INK = RGBColor(0x1E, 0x2A, 0x3A)
MAROON = RGBColor(0x7A, 0x1F, 0x2B)
GOLD = RGBColor(0xA8, 0x84, 0x4E)
MUTED = RGBColor(0x6B, 0x66, 0x5E)
CARD = RGBColor(0xFF, 0xFB, 0xF3)
TEAL = RGBColor(0x2F, 0x5D, 0x62)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
SW = 13.333


# ---------- helpers ----------
def _style_run(run, size, color, bold=False, italic=False, font=SANS, urdu=False):
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.italic = italic
    f.color.rgb = color
    f.name = font
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is not None:
            rPr.remove(el)
    latin = rPr.find(qn("a:latin"))
    cs = rPr.makeelement(qn("a:cs"), {"typeface": UR})
    latin.addnext(cs)
    if urdu:
        rPr.set("lang", "ur-PK")
        rPr.set("altLang", "en-US")


def text(slide, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP, fill=None, line=None):
    """paras: list of dicts or lists of run-dicts.
    para keys: runs=[(text, {opts})] or t=text, size, color, bold, italic, font, ur(bool), align, space"""
    shp = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is not None:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    if line is not None:
        shp.line.color.rgb = line
    tf = shp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.08)
    tf.margin_top = tf.margin_bottom = Inches(0.03)
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        ur = p.get("ur", False)
        para.alignment = p.get("align", PP_ALIGN.RIGHT if ur else PP_ALIGN.LEFT)
        if ur:
            para._p.get_or_add_pPr().set("rtl", "1")
        if "space" in p:
            para.space_before = Pt(p["space"])
        if "line" in p:
            para.line_spacing = p["line"]
        runs = p.get("runs") or [(p["t"], {})]
        for t, o in runs:
            r = para.add_run()
            r.text = t
            _style_run(
                r,
                o.get("size", p.get("size", 18)),
                o.get("color", p.get("color", INK)),
                o.get("bold", p.get("bold", False)),
                o.get("italic", p.get("italic", False)),
                o.get("font", p.get("font", UR if ur else SANS)),
                urdu=ur,
            )
    return shp


def rect(slide, x, y, w, h, fill, line=None, shape=MSO_SHAPE.RECTANGLE, lw=1.0):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(lw)
    s.shadow.inherit = False
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = 0.12
    return s


def seg(slide, x1, y1, x2, y2, color=MUTED, w=1.5, dash=False, arrow=False):
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = color
    c.line.width = Pt(w)
    ln = c.line._get_or_add_ln()
    if dash:
        d = ln.makeelement(qn("a:prstDash"), {"val": "dash"})
        ln.append(d)
    if arrow:
        t = ln.makeelement(qn("a:tailEnd"), {"type": "triangle", "w": "med", "len": "med"})
        ln.append(t)
    return c


def new_slide(en_title=None, ur_title=None, num=True):
    s = prs.slides.add_slide(BLANK)
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = BG
    if en_title:
        text(s, 0.6, 0.32, 6.4, 0.7, [dict(t=en_title, size=28, font=SERIF, color=INK, bold=True)],
             anchor=MSO_ANCHOR.MIDDLE)
    if ur_title:
        text(s, 6.4, 0.18, 6.35, 0.95, [dict(t=ur_title, ur=True, size=26, color=MAROON)],
             anchor=MSO_ANCHOR.MIDDLE)
    if en_title or ur_title:
        rect(s, 0.6, 1.15, SW - 1.2, 0.03, GOLD)
    if num:
        idx = len(prs.slides)
        text(s, SW - 1.4, 7.0, 0.9, 0.35,
             [dict(t=str(idx), size=11, color=MUTED, align=PP_ALIGN.RIGHT)])
        text(s, 0.6, 7.0, 6, 0.35,
             [dict(t="Aziz Hamid Madni  ·  Thought & Artistry", size=10, color=MUTED)])
    return s


def context(slide, en, y=1.27):
    """One-line framing under the title, so the audience knows what they are looking at."""
    text(slide, 0.6, y, SW - 1.2, 0.45,
         [dict(runs=[("CONTEXT   ", {"size": 10.5, "bold": True, "color": GOLD, "italic": False}), (en, {})],
               size=14.5, italic=True, color=MUTED, font=SERIF)], anchor=MSO_ANCHOR.MIDDLE)


def link(slide, en, y):
    """The connection I'm drawing, in one bold line with an arrow."""
    text(slide, 1.2, y, SW - 2.4, 0.5,
         [dict(runs=[("↳  ", {"color": MAROON}), (en, {})], size=17, bold=True, color=INK,
               align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)


def notes(slide, t):
    slide.notes_slide.notes_text_frame.text = t


def couplet(slide, y, l1, l2, en, size=34, hl=(), box_h=2.0, en_size=17, x=1.2, w=None):
    """Urdu couplet (centered) with English gloss beneath. hl = words to colour maroon."""
    w = w or SW - 2 * x
    rect(slide, x, y, w, box_h + 1.05, CARD, line=RGBColor(0xE4, 0xD8, 0xC2))
    rect(slide, x, y, 0.08, box_h + 1.05, MAROON)

    def runs(line):
        out, rest = [], line
        for word in hl:
            if word in rest:
                a, b = rest.split(word, 1)
                if a:
                    out.append((a, {}))
                out.append((word, {"color": MAROON}))
                rest = b
        if rest:
            out.append((rest, {}))
        return out

    text(slide, x + 0.3, y + 0.05, w - 0.6, box_h,
         [dict(runs=runs(l1), ur=True, size=size, align=PP_ALIGN.CENTER, line=Pt(size * 1.75)),
          dict(runs=runs(l2), ur=True, size=size, align=PP_ALIGN.CENTER, line=Pt(size * 1.75))],
         anchor=MSO_ANCHOR.MIDDLE)
    text(slide, x + 0.3, y + box_h + 0.12, w - 0.6, 0.9,
         [dict(t=l, size=en_size, italic=True, color=TEAL, font=SERIF, align=PP_ALIGN.CENTER)
          for l in en], anchor=MSO_ANCHOR.TOP)


# ================= SLIDES =================

# 1. Title
s = new_slide(num=False)
rect(s, 0, 0, SW, 7.5, INK)
rect(s, 0.9, 0.9, SW - 1.8, 5.7, INK, line=GOLD, lw=1.25)
text(s, 1.2, 1.25, SW - 2.4, 1.6, [dict(t="نشریات کے اندر جاگتے رہنا", ur=True, size=54,
                                        color=RGBColor(0xF3, 0xE3, 0xC3), align=PP_ALIGN.CENTER)],
     anchor=MSO_ANCHOR.MIDDLE)
text(s, 1.2, 2.95, SW - 2.4, 0.7, [dict(t="Staying Awake Inside the Broadcast", size=32, font=SERIF,
                                        color=WHITE, align=PP_ALIGN.CENTER)])
rect(s, SW / 2 - 1.2, 3.8, 2.4, 0.03, GOLD)
text(s, 1.2, 3.95, SW - 2.4, 0.9, [dict(t="عزیز حامد مدنی کی فکر اور فن", ur=True, size=26,
                                        color=GOLD, align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)
text(s, 1.2, 4.85, SW - 2.4, 0.5, [dict(t="The Thought and Artistry of Aziz Hamid Madni (1922–1991)", size=18,
                                        color=RGBColor(0xD9, 0xD4, 0xC8), align=PP_ALIGN.CENTER)])
text(s, 1.2, 5.6, SW - 2.4, 0.5, [dict(runs=[("Basil Saeed Bari  ·  ", {}), ("باسل سعید باری", {"font": UR})],
                                        size=16, color=WHITE, align=PP_ALIGN.CENTER)])
text(s, 1.2, 6.75, SW - 2.4, 0.4, [dict(t="Jahan-e-Urdu  ·  Final Presentation", size=12,
                                         color=RGBColor(0xA9, 0xA4, 0x98), align=PP_ALIGN.CENTER)])
notes(s, "Assalam-o-alaikum. My topic is my great-great-uncle, the poet Aziz Hamid Madni. "
         "Title: 'Nashriyaat ke andar jaagte rehna' - staying awake inside the broadcast. "
         "He spent 32 years inside Radio Pakistan, and I want to ask how he stayed honest there. (~20 sec)")

# 2. Family tree
s = new_slide("My Family Tree", "خاندانی شجرہ")
BW, BH = 3.0, 0.92
rows = [1.35, 2.55, 3.75, 4.95, 6.0]


def person(cx, y, ur, en, role, kind="normal"):
    fill, line, uc, ec = CARD, RGBColor(0xD8, 0xC9, 0xAE), INK, MUTED
    if kind == "madni":
        fill, line, uc, ec = MAROON, MAROON, WHITE, RGBColor(0xF3, 0xE3, 0xC3)
    elif kind == "key":
        fill, line, uc, ec = RGBColor(0xF1, 0xE4, 0xC8), GOLD, INK, RGBColor(0x5A, 0x4A, 0x30)
    elif kind == "me":
        fill, line, uc, ec = TEAL, TEAL, WHITE, RGBColor(0xDD, 0xEE, 0xEE)
    rect(s, cx - BW / 2, y, BW, BH, fill, line=line, shape=MSO_SHAPE.ROUNDED_RECTANGLE, lw=1.25)
    text(s, cx - BW / 2 + 0.05, y + 0.0, BW - 0.1, 0.5, [dict(t=ur, ur=True, size=15, color=uc,
                                                            align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)
    text(s, cx - BW / 2 + 0.05, y + 0.47, BW - 0.1, 0.44,
         [dict(runs=[(en, {"bold": True}), ("  ·  " + role, {})], size=10.5, color=ec, align=PP_ALIGN.CENTER)],
         anchor=MSO_ANCHOR.TOP)


def family(px, py, kids):
    """elbow lines from parent box bottom (px, py) to kids [(cx, y)]"""
    mid = py + (kids[0][1] - py) / 2
    seg(s, px, py, px, mid)
    xs = [k[0] for k in kids] + [px]
    seg(s, min(xs), mid, max(xs), mid)
    for kx, ky in kids:
        seg(s, kx, mid, kx, ky)


X_SAQI, X_MADNI, X_SAEED = 4.2, 2.4, 6.0
X_AKHTAR, X_SAIFY = 4.4, 7.8
X_AZFAR, X_QT = 2.6, 6.2
person(X_SAQI, rows[0], "محمد حامد صدیقی (ساقی)", "Muhammad Hamid Siddiqui", "poet")
person(X_MADNI, rows[1], "عزیز حامد مدنی", "Aziz Hamid Madni", "1922–1991", "madni")
person(X_SAEED, rows[1], "سعید حامد · پردادا", "Saeed Hamid", "born 1902")
# 20-year age gap between the brothers
text(s, X_MADNI + BW / 2 - 0.05, rows[1] + 0.12, X_SAEED - X_MADNI - BW + 0.1, 0.7,
     [dict(t="20", size=16, bold=True, font=SERIF, color=MAROON, align=PP_ALIGN.CENTER),
      dict(t="years", size=9, color=MAROON, align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)
person(X_AKHTAR, rows[2], "اختر سعید حامد · دادا", "Akhtar Saeed Hamid", "grandfather")
person(X_SAIFY, rows[2], "پروفیسر ڈاکٹر ظفر سعید سیفی", "Dr. Zafar Saeed Saify", "editor, Kulliyat", "key")
person(X_AZFAR, rows[3], "اظفر سعید اعظمی · ابو", "Azfar Saeed Aazmi", "father")
person(X_QT, rows[3], "ڈاکٹر قرۃ العین طارق · پھوپھو", "Dr. Qurratulain Tariq", "biographer", "key")
person(X_AZFAR, rows[4] + 0.05, "باسل سعید باری", "Basil Saeed Bari", "me", "me")

family(X_SAQI, rows[0] + BH, [(X_MADNI, rows[1]), (X_SAEED, rows[1])])
family(X_SAEED, rows[1] + BH, [(X_AKHTAR, rows[2]), (X_SAIFY, rows[2])])
family(X_AKHTAR, rows[2] + BH, [(X_AZFAR, rows[3]), (X_QT, rows[3])])
seg(s, X_AZFAR, rows[3] + BH, X_AZFAR, rows[4] + 0.05)
# Madni raised his brother's sons
seg(s, X_MADNI - 0.9, rows[1] + BH, X_MADNI - 0.9, rows[2] + BH / 2, color=MAROON, w=1.75, dash=True)
seg(s, X_MADNI - 0.9, rows[2] + BH / 2, X_AKHTAR - BW / 2, rows[2] + BH / 2, color=MAROON, w=1.75,
    dash=True, arrow=True)
text(s, 0.45, rows[2] + BH / 2 + 0.05, 2.5, 0.4,
     [dict(t="raised them  ·  پرورش کی", size=10.5, color=MAROON, italic=True)])

# right-hand key
rect(s, 9.75, 1.45, 3.0, 3.75, CARD, line=RGBColor(0xE4, 0xD8, 0xC2))
rect(s, 9.75, 1.45, 3.0, 0.08, MAROON)
text(s, 9.9, 1.65, 2.75, 0.75, [dict(t="میرے پردادا کے بھائی", ur=True, size=20, color=MAROON,
                                     align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)
text(s, 9.9, 2.4, 2.75, 4.3, [
    dict(t="My paternal great-great-uncle", size=14, bold=True, align=PP_ALIGN.CENTER),
    dict(t="My great-grandfather (b. 1902) was 20 years older and passed away first, so Madni raised his two sons in PIB Colony, Karachi.",
         size=13, color=MUTED, space=10),
    dict(runs=[("Dr. Saify  ", {"bold": True, "color": GOLD}), ("compiled the 803-page Kulliyat (2013)", {})],
         size=13, color=INK, space=14),
    dict(runs=[("Phupho  ", {"bold": True, "color": GOLD}),
               ("PhD in Urdu; wrote his first biography (2011)", {})], size=13, color=INK, space=10),
], anchor=MSO_ANCHOR.TOP)
notes(s, "Here is how I am connected. Madni's father was the poet Muhammad Hamid Siddiqui 'Saqi'. "
         "Madni never married. His brother Saeed Hamid - my pardada - was born in 1902, twenty years before him, and so passed away much earlier; Madni then raised his two sons: "
         "my dada Akhtar Saeed Hamid, and Prof. Dr. Zafar Saeed Saify, who later compiled the Kulliyat-e-Aziz Hamid Madni. "
         "My dada's daughter, my Phupho Dr. Qurratulain Tariq, did her PhD in Urdu and wrote the first full book on him, "
         "'Jin se teri bazm mein the hangame' (2011). So Madni sahab is my paternal great-great-uncle. (~60 sec)")

# 3. The house
s = new_slide("The House with the Bookcases", "پی آئی بی کالونی، مکان ۳۰۴ اور ۳۰۵")
text(s, 1.0, 1.55, SW - 2.0, 1.2, [
    dict(t="سیڑھیوں کے پاس اونچی الماریاں — مجھے خبر تک نہ تھی کہ یہ کتابیں کس کی ہیں", ur=True, size=26,
         align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)
text(s, 1.0, 2.75, SW - 2.0, 0.6, [
    dict(t="Until 18, I ran past his bookcases without knowing whose books they were.", size=19, italic=True,
         font=SERIF, color=TEAL, align=PP_ALIGN.CENTER)])
for i, (ur, en, by) in enumerate([
    ("کلیاتِ عزیز حامد مدنی", "Kulliyat-e-Azeez Hamid Madani", "ed. Dr. Zafar Saeed Saify  ·  2013"),
    ("جن سے تری بزم میں تھے ہنگامے", "Jin Se Teri Bazm Mein The Hangame", "Dr. Qurratulain Tariq  ·  2011"),
]):
    x = 1.9 + i * 5.0
    rect(s, x, 3.75, 4.5, 2.2, CARD, line=GOLD, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    rect(s, x, 3.75, 4.5, 0.1, MAROON)
    text(s, x + 0.15, 3.95, 4.2, 0.9, [dict(t=ur, ur=True, size=24, align=PP_ALIGN.CENTER, color=MAROON)],
         anchor=MSO_ANCHOR.MIDDLE)
    text(s, x + 0.15, 4.9, 4.2, 1.0, [dict(t=en, size=14, bold=True, font=SERIF, align=PP_ALIGN.CENTER),
                                     dict(t=by, size=12, color=MUTED, align=PP_ALIGN.CENTER, space=4)])
text(s, 1.0, 6.2, SW - 2.0, 0.5, [dict(t="Years later, Dr. Saify handed me both books.", size=15, color=MUTED,
                                       align=PP_ALIGN.CENTER)])
notes(s, "I lived in Houses 304 and 305 of PIB Colony until I was eighteen - the same rooms where Madni raised my dada. "
         "I ran past tall wooden bookcases without knowing they were his. Years later Dr. Saify gave me the Kulliyat, "
         "and my Phupho's biography. That is where this essay begins. (~35 sec)")

# 4. Who was Madni - timeline
s = new_slide("Who Was Aziz Hamid Madni?", "عزیز حامد مدنی: ایک تعارف")
events = [("1922", "رائے پور میں پیدائش", "Born, Raipur"),
          ("1948", "کراچی آمد", "Migrates to Karachi"),
          ("1950", "ریڈیو پاکستان", "Joins Radio Pakistan"),
          ("1982", "بطور کنٹرولر ریٹائر", "Retires as Controller"),
          ("1983", "نخلِ گماں", "Nakhl-e-Guman published"),
          ("1991", "وفات", "Passes away")]
y0 = 3.15
seg(s, 1.0, y0, SW - 1.0, y0, color=GOLD, w=2.5)
step = (SW - 2.4) / (len(events) - 1)
for i, (yr, ur, en) in enumerate(events):
    cx = 1.2 + i * step
    dot = rect(s, cx - 0.14, y0 - 0.14, 0.28, 0.28, MAROON if yr in ("1950", "1982") else INK,
               shape=MSO_SHAPE.OVAL)
    text(s, cx - 1.0, 1.85, 2.0, 0.6, [dict(t=yr, size=28, bold=True, font=SERIF, color=MAROON,
                                            align=PP_ALIGN.CENTER)])
    text(s, cx - 1.05, 3.4, 2.1, 0.75, [dict(t=ur, ur=True, size=17, align=PP_ALIGN.CENTER)],
         anchor=MSO_ANCHOR.MIDDLE)
    text(s, cx - 1.05, 4.12, 2.1, 0.6, [dict(t=en, size=12.5, color=MUTED, align=PP_ALIGN.CENTER)])
rect(s, 1.0, 5.15, SW - 2.0, 1.45, CARD, line=RGBColor(0xE4, 0xD8, 0xC2))
text(s, 1.2, 5.2, SW - 2.4, 0.75, [dict(t="ایم اے انگریزی  ·  چار شعری مجموعے  ·  جدید اردو شاعری  ·  مہدی حسن کی آواز",
                                         ur=True, size=18, align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)
text(s, 1.2, 5.95, SW - 2.4, 0.55, [dict(t="M.A. English  ·  4 poetry collections  ·  critic of modern Urdu poetry  ·  sung by Mehdi Hassan",
                                          size=14, color=TEAL, align=PP_ALIGN.CENTER)])
notes(s, "Born in Raipur in 1922 (he later wrote 1926 in one letter). M.A. in English literature. "
         "Came to Karachi in 1948, joined Radio Pakistan in 1950 as Programme Executive and retired as Controller in 1982 - "
         "32 years. Four collections, from Chashm-e-Nigaran to Nakhl-e-Guman, and the critical book Jadeed Urdu Shairi. "
         "He pushed the ghazal toward dry social scepticism, and Mehdi Hassan carried his lyrics to ordinary listeners. (~45 sec)")

# 5. The question
s = new_slide()
rect(s, 0, 0, SW, 7.5, INK)
text(s, 1.0, 0.9, SW - 2.0, 0.5, [dict(t="THE QUESTION  ·  سوال", size=14, color=GOLD, bold=True,
                                       align=PP_ALIGN.CENTER)])
text(s, 1.0, 1.5, SW - 2.0, 1.7, [dict(t="سمجھوتہ زدہ اداروں کے اندر کوئی سچا کیسے رہے؟", ur=True, size=40,
                                       color=RGBColor(0xF3, 0xE3, 0xC3), align=PP_ALIGN.CENTER)],
     anchor=MSO_ANCHOR.MIDDLE)
text(s, 1.0, 3.25, SW - 2.0, 0.8, [dict(t="How does an insider stay honest inside compromised institutions?",
                                        size=24, italic=True, font=SERIF, color=WHITE, align=PP_ALIGN.CENTER)])
text(s, 1.0, 4.0, SW - 2.0, 0.5, [dict(t="For 32 years he was part of the state’s voice — yet his ghazal calls the whole public air a lie.",
                                       size=15, color=GOLD, align=PP_ALIGN.CENTER)])
for i, (lab, ur, en) in enumerate([("GHAZAL  ·  غزل", "غلط بیاں یہ فضا مہر و کیں دروغ دروغ", "“This air speaks false”"),
                                   ("NAZM  ·  نظم", "کتاب کا کیڑا", "“The Bookworm”")]):
    x = 1.6 + i * 5.3
    rect(s, x, 4.75, 4.8, 1.85, RGBColor(0x2A, 0x38, 0x4B), line=GOLD, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    text(s, x + 0.1, 4.8, 4.6, 0.4, [dict(t=lab, size=12, bold=True, color=GOLD, align=PP_ALIGN.CENTER)])
    text(s, x + 0.1, 5.15, 4.6, 0.9, [dict(t=ur, ur=True, size=21, color=WHITE, align=PP_ALIGN.CENTER)],
         anchor=MSO_ANCHOR.MIDDLE)
    text(s, x + 0.1, 6.05, 4.6, 0.45, [dict(t=en, size=14, italic=True, font=SERIF,
                                            color=RGBColor(0xD9, 0xD4, 0xC8), align=PP_ALIGN.CENTER)])
notes(s, "Reading his work, one question kept coming back: a man who spent three decades in state broadcasting - "
         "how does he stay honest inside compromised institutions? I look at two works: the ghazal "
         "'Ghalat-bayan ye faza... darogh darogh' and the nazm 'Kitaab ka Keeda'. (~25 sec)")

# 6. Couplet 1
s = new_slide("Lies, Lies", "دروغ دروغ")
context(s, "A ghazal is a chain of separate couplets sharing one refrain. In this one, every couplet ends: darogh darogh — lies, lies.")
couplet(s, 1.9, "غلط بیاں یہ فضا مہر و کیں دروغ دروغ", "شراب لاؤ غم کفر و دیں دروغ دروغ",
        ["This air speaks false — its love and hatred: lies, lies.",
         "Bring wine — this grief over faith and disbelief: lies, lies."], hl=("دروغ دروغ",))
text(s, 1.2, 5.1, SW - 2.4, 0.8, [dict(t="نخلِ گماں، ۱۹۸۳ء — جنرل ضیاء کا مارشل لا", ur=True, size=22, color=MAROON,
                                       align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)
link(s, "Published 1983 — a year after he retired from state radio, with Zia still in power.", 5.95)
notes(s, "The ghazal appears in Nakhl-e-Guman, 1983. It calls the whole public atmosphere false without naming any ruler. "
         "The ghazal usually throws wine at the preacher; Madni throws it at a public air where piety and hatred are staged. "
         "He retired in 1982 after five years under Zia - but Zia ruled until 1988, so 1983 was not safe either. "
         "'Gham-e-kufr-o-diin darogh darogh' - I hear a strike at state-imposed piety. (~45 sec)")

# 7. Orwell
s = new_slide("Two Men in State Radio", "مدنی اور جارج آرویل")
for i, (name, ur, inst, yrs, out) in enumerate([
    ("George Orwell", "جارج آرویل", "BBC Eastern Service", "1941 – 43  ·  2 years", "left  →  1984, Animal Farm"),
    ("Aziz Hamid Madni", "عزیز حامد مدنی", "Radio Pakistan", "1950 – 82  ·  32 years", "stayed inside  →  the ghazal")]):
    x = 1.2 + i * 5.75
    rect(s, x, 1.85, 5.2, 2.2, CARD, line=GOLD if i else RGBColor(0xD8, 0xC9, 0xAE),
         shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    text(s, x + 0.2, 1.85, 4.8, 0.65, [dict(t=ur, ur=True, size=20, color=MAROON, align=PP_ALIGN.CENTER)],
         anchor=MSO_ANCHOR.MIDDLE)
    text(s, x + 0.2, 2.45, 4.8, 1.6, [dict(t=name, size=20, bold=True, font=SERIF, align=PP_ALIGN.CENTER),
                                    dict(t=inst, size=15, color=INK, align=PP_ALIGN.CENTER, space=4),
                                    dict(t=yrs, size=15, color=MUTED, align=PP_ALIGN.CENTER),
                                    dict(t=out, size=14, italic=True, color=TEAL, align=PP_ALIGN.CENTER, space=4)])
context(s, "Orwell’s years in state radio fed into 1984. He left after 2 years; Madni stayed 32 — and wrote doubt.")
text(s, 6.15, 2.55, 1.0, 0.8, [dict(t="vs", size=24, italic=True, font=SERIF, color=GOLD, align=PP_ALIGN.CENTER)],
     anchor=MSO_ANCHOR.MIDDLE)
couplet(s, 4.25, "ہزار نخل گماں ہیں ابھی نمود آثار", "ازل کے دن سے ہے کشت یقیں دروغ دروغ",
        ["A thousand trees of doubt are sprouting; the field of certainty, since day one: lies, lies."],
        size=22, box_h=1.45, en_size=14, hl=("نخل گماں", "کشت یقیں"))
notes(s, "This ties him to George Orwell - both worked in state radio. Orwell did Indian broadcasts at the BBC from 1941 to 43; "
         "his biographer D.J. Taylor sees that bureaucracy in 1984 and Animal Farm. But Orwell left after two years; "
         "Madni stayed thirty-two. Couplet 2 chooses doubt over orthodoxy: a thousand trees of doubt, and the planted field "
         "of certainty is a lie. (~45 sec)")

# 8. Couplet 5
s = new_slide("Neither Side Plays Innocent", "میں اور… تو اور…")
context(s, "Two people in a quarrel: each plays the innocent victim. Madni calls both poses a lie.")
couplet(s, 1.9, "میں اور شکوہ سرایٔ زخم بے سببی", "تو اور دشنہ تہ آستیں دروغ دروغ",
        ["Me — singing complaints of an unprovoked wound?",
         "You — hiding a dagger beneath your sleeve? Lies, lies."], hl=("میں اور", "تو اور"))
link(s, "An insider sees both sides of the desk — so no one gets to act surprised.", 5.4)
notes(s, "Couplet 5 uses a deadpan 'main aur... tu aur...' - 'me, and complaining of an innocent wound? You, and a dagger "
         "under your sleeve?' He mocks both postures - his own wounded innocence and the other's hidden knife - "
         "so neither side can pretend to be surprised. (~30 sec)")

# 9. Couplets 3-4
s = new_slide("Unranked Lives", "رشکِ رقیباں اور مستیٔ پنہاں")
context(s, "Couplets 3 & 4 compare two kinds of devotion: one performed to make rivals jealous, one that needs no audience at all.")
for i, (tag, l1, l2, gloss, story, verdict, hl) in enumerate([
    ("COUPLET 3  ·  LOVE PERFORMED FOR RIVALS",
     "حدیث رشک رقیباں ہوئی ہے جس کی نذر", "میں اور اس کی لگن ہم نشیں دروغ دروغ",
     "A passion offered up to make rivals envious — me, devoted to that? Lies, lies.",
     "Today: every admissions season, teenagers post videos of robots they built, titled “MIT — accepted” or “rejected”. "
     "The hobby becomes a scoreboard for others to envy.",
     "Madni calls this kind of love a lie.", ("رشک رقیباں",)),
    ("COUPLET 4  ·  LOVE THAT NEEDS NO AUDIENCE",
     "خود اپنی مستیٔ پنہاں سے ہاتھ آتا ہے", "شکار نافۂ آہوئے چیں دروغ دروغ",
     "The musk-deer chases a scent that is its own. Joy comes from your hidden rapture, not the hunt.",
     "Today: in a Karachi cloth market, an 85-year-old engineer (PhD Germany, ex-Volkswagen) reads in a 3×5 ft parts stall "
     "he opened for his son, who died 30 years ago. No audience, no ranking.",
     "This is masti-e-pinhan: hidden rapture.", ("مستیٔ پنہاں",)),
]):
    x, y, w = 0.9 + i * 5.93, 1.85, 5.6
    rect(s, x, y, w, 4.4, CARD, line=RGBColor(0xE4, 0xD8, 0xC2), shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    rect(s, x, y, w, 0.07, MAROON if i == 0 else TEAL)
    text(s, x + 0.2, y + 0.12, w - 0.4, 0.35, [dict(t=tag, size=11, bold=True, color=GOLD, align=PP_ALIGN.CENTER)])

    def _r(line, hl=hl):
        for word in hl:
            if word in line:
                a, b = line.split(word, 1)
                return [(a, {}), (word, {"color": MAROON}), (b, {})]
        return [(line, {})]
    text(s, x + 0.2, y + 0.45, w - 0.4, 1.15,
         [dict(runs=_r(l1), ur=True, size=19, align=PP_ALIGN.CENTER, line=Pt(34)),
          dict(runs=_r(l2), ur=True, size=19, align=PP_ALIGN.CENTER, line=Pt(34))], anchor=MSO_ANCHOR.MIDDLE)
    text(s, x + 0.3, y + 1.6, w - 0.6, 0.6, [dict(t=gloss, size=12.5, italic=True, font=SERIF, color=TEAL,
                                                 align=PP_ALIGN.CENTER)])
    rect(s, x + 1.5, y + 2.3, w - 3.0, 0.02, GOLD)
    text(s, x + 0.3, y + 2.4, w - 0.6, 1.95, [
        dict(t=story, size=13, color=INK, align=PP_ALIGN.CENTER),
        dict(runs=[("→  ", {"color": MAROON}), (verdict, {})], size=13.5, bold=True, color=MAROON,
             align=PP_ALIGN.CENTER, space=8)])
link(s, "Maybe Madni’s poems were like that stall — kept open inside the radio, expecting no applause.", 6.4)
notes(s, "Couplets 3 and 4 move from public slogans to private vanity. Couplet 3 rejects devotion aimed at making rivals "
         "jealous - like teenagers uploading MIT robot portfolios titled 'accepted' or 'rejected'. Couplet 4 uses the musk-deer "
         "chasing its own scent. Looking for a bearing in a cloth market, I met an 85-year-old German-trained engineer, ex-Volkswagen, "
         "in a tiny stall he opened for his son - who died thirty years ago. He still sits there, hoping his son returns "
         "'kisi aur shakal mein'. That unranked absorption is the closest thing I've seen to masti-e-pinhan. "
         "Maybe Madni's poems were a stall like that, kept open inside the radio. (~60 sec)")

# 10. Couplet 7
s = new_slide("The Flower and the Soil", "سرشتِ گل اور ملالِ زمیں")
context(s, "A flower’s ache comes from growing — not from resenting the soil it grows in. Bad ground is no excuse.")
couplet(s, 1.9, "ملول کچھ غم بالیدگی سے ہے ورنہ", "سرشت گل کو ملال زمیں دروغ دروغ",
        ["It aches a little from growing —", "that the flower resents its soil: lies, lies."],
        hl=("بالیدگی", "ملال زمیں"))
text(s, 1.2, 5.2, SW - 2.4, 0.9, [
    dict(t="Clifton beach: cleaned by volunteers, buried in trash within a week.", size=16, color=MUTED,
         align=PP_ALIGN.CENTER),
    dict(t="If I resent them — am I the flower blaming the soil?", size=18, bold=True, color=INK,
         align=PP_ALIGN.CENTER, space=4)])
notes(s, "Couplet 7 asks: does broken ground justify cynicism? The flower's pain comes from growing - balidagi - "
         "not from hating its soil. Last winter volunteers cleaned part of Clifton beach; within a week it was full of trash again. "
         "If I resent those people, am I the flower blaming the soil? It is easier on paper than on a Karachi afternoon. (~40 sec)")

# 11. Couplets 6 & 8
s = new_slide("The Unheard Cry", "مقتل اور تری گلی")
context(s, "People cry out from the killing ground; the safe street says it never heard. Strange words from a lifelong broadcaster.")
couplet(s, 1.9, "صدائیں دیں تجھے خلق خدا نے مقتل سے", "تری گلی میں خبر تک نہیں دروغ دروغ",
        ["God’s people called to you from the killing ground —", "and your lane never heard? Lies, lies."],
        hl=("مقتل", "تری گلی"))
text(s, 1.2, 5.05, SW - 2.4, 0.45, [
    dict(t="Kohat, Feb 2026: Dr. Mehwish Hasnain was shot dead after hospital duty. At Karachi dinner tables, relatives said:", size=15, color=MUTED,
         align=PP_ALIGN.CENTER)])
text(s, 1.2, 5.45, SW - 2.4, 0.8, [dict(t="اللہ نے لکھا تھا", ur=True, size=24, color=MAROON, align=PP_ALIGN.CENTER)],
     anchor=MSO_ANCHOR.MIDDLE)
link(s, "Our lane hears at once — then hides behind fate.", 6.25)
notes(s, "Couplets 6 and 8 expose polite denial. In 6, the gathering stays gracious while it is praised; the frown "
         "(chin-bar-jabin) appears the moment someone looks honestly. In 8, people cry out from the maqtal, and 'your lane' "
         "claims it never heard. Coming from a career broadcaster, that line feels uncomfortable. In February 2026, "
         "Dr. Mehwish Hasnain was killed in Kohat on her way home from hospital. At dinner tables relatives closed the topic with "
         "'Allah ne likha tha'. The poem's lane pretends not to hear; ours hears at once and hides behind fate. (~50 sec)")

# 12. Kitaab ka Keeda
s = new_slide("The Bookworm", "کتاب کا کیڑا")
context(s, "A comic nazm: the bookworm eats the words but never the meaning — a picture of a dead institution.")
couplet(s, 1.8, "کیا خوب ہے یہ مجلس اوراق کہن بھی", "ویران کتب خانوں کی دیمک تری لابی",
        ["Grand council of old pages! The termites of ruined libraries — your lobby."],
        size=22, box_h=1.3, en_size=14, hl=("لابی",))
couplet(s, 4.25, "تو چاٹ گیا دانش کہنہ کی فصیلیں", "بنیاد عمارت کو ہے ڈھانا تری ہابی",
        ["You licked away old wisdom’s walls; wrecking the foundation — your hobby."],
        size=22, box_h=1.3, en_size=14, hl=("ہابی",))
text(s, 1.2, 6.62, SW - 2.4, 0.4, [dict(t="↳  Office English (lobby, hobby) in Persian metre — written by a Controller of Radio Pakistan.",
                                        size=14, bold=True, color=MAROON, align=PP_ALIGN.CENTER)])
notes(s, "The nazm 'Kitaab ka Keeda' mocks dead institutions with farce. Fourteen couplets rhyme in -aabi: daabi, jawaabi, "
         "hisaabi - and Madni slips in the English words 'lobby' and 'hobby' next to Firdausi and Ibn Khaldun. "
         "What strikes me is who chose them: an M.A. in English who sat in - probably chaired - meetings full of that jargon. "
         "Then at couplet 15 he breaks the rhyme: 'tu kirm-e-kitabi nahin, ik kirm-e-khalal hai'. "
         "Is that worm at the next desk, or at his own? (~45 sec)")

# 13. Power of zero
s = new_slide("The Power of Zero", "صفر کی طاقت")
context(s, "The worm stands for systems that count everything and understand nothing — and I still see it today.")
text(s, 1.0, 1.75, SW - 2.0, 1.0, [dict(runs=[("اعداد کے قالب میں ہے تو ", {}), ("صفر کی طاقت", {"color": MAROON})],
                                       ur=True, size=34, align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)
text(s, 1.0, 2.75, SW - 2.0, 0.5, [dict(t="“In the mould of numbers, you are the power of zero.”", size=18, italic=True,
                                       font=SERIF, color=TEAL, align=PP_ALIGN.CENTER)])
for i, (head, body) in enumerate([
    ("The theory  ·  Neil Postman, Technopoly (1992)",
     "When grades, rankings and metrics replace human judgement, a culture slowly empties of meaning — "
     "without anyone banning a single book."),
    ("What I see  ·  my CS labs, Karachi",
     "Ask classmates why Computer Science: “CS mein jobs hain.” Lab questions go into AI; code is submitted "
     "that no one has read. Marks go up — understanding stays at zero.")]):
    x = 1.0 + i * 5.8
    rect(s, x, 3.4, 5.5, 2.0, CARD, line=RGBColor(0xE4, 0xD8, 0xC2), shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    text(s, x + 0.2, 3.48, 5.1, 0.45, [dict(t=head, size=14, bold=True, color=MAROON, align=PP_ALIGN.CENTER)])
    text(s, x + 0.3, 3.95, 4.9, 1.4, [dict(t=body, size=14, color=INK, align=PP_ALIGN.CENTER)])
text(s, 1.0, 5.5, SW - 2.0, 0.8, [dict(t="تو کرم کتابی نہیں اک کرم خلل ہے", ur=True, size=22, color=MAROON,
                                       align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)
link(s, "Busy on paper, adding nothing: not a bookworm — a worm of disruption.", 6.3)
notes(s, "The worm reduces knowledge to 'sifr ki taqat' - the power of zero: busy on paper, adding nothing. "
         "Neil Postman's Technopoly shows how numbers replace human judgement until a culture loses meaning without banning books. "
         "In my own CS labs, classmates say 'CS mein jobs hain', then paste lab questions into AI and submit code they never read. "
         "That is the kirm-e-khalal. (~40 sec)")

# 14. Conclusion
s = new_slide("A Stall Inside the Radio", "ریڈیو کے اندر ایک دکان")
context(s, "Back to the question: how did a man inside state radio stay honest?")
text(s, 1.0, 1.75, SW - 2.0, 1.0, [dict(t="ان کا کلام ریڈیو کے اندر ان کی ذاتی دکان تھا", ur=True, size=30,
                                       align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)
text(s, 1.0, 2.75, SW - 2.0, 0.5, [dict(t="His poems: a private stall kept open inside the radio.", size=19, italic=True,
                                       font=SERIF, color=TEAL, align=PP_ALIGN.CENTER)])
rect(s, 2.2, 3.45, SW - 4.4, 1.1, CARD, line=RGBColor(0xE4, 0xD8, 0xC2), shape=MSO_SHAPE.ROUNDED_RECTANGLE)
text(s, 2.4, 3.45, SW - 4.8, 1.1, [
    dict(t="The irony", size=13, bold=True, color=MAROON, align=PP_ALIGN.CENTER),
    dict(runs=[("The same radio carried his verse to strangers — Mehdi Hassan, ", {}),
               ("تازہ ہوا بہار کی", {"font": UR})], size=15, align=PP_ALIGN.CENTER)],
     anchor=MSO_ANCHOR.MIDDLE)
text(s, 1.0, 4.75, SW - 2.0, 1.4, [dict(t="دروغ", ur=True, size=60, color=MAROON, align=PP_ALIGN.CENTER)],
     anchor=MSO_ANCHOR.MIDDLE)
text(s, 1.0, 6.15, SW - 2.0, 0.5, [dict(t="1983, under martial law — a whole ghazal signed with one word.", size=16,
                                        color=INK, align=PP_ALIGN.CENTER)])
notes(s, "My best - but partial - answer: his poetry was his private stall inside the radio, open for a reader who might "
         "or might not come. But it breaks on one irony: Mehdi Hassan's 'Taza hawa bahar ki' circulates as a Radio Mehfil "
         "recording - so the same institution that may have compromised him also carried his words to strangers. "
         "I can't say if that makes him more complicit or less. At minimum, the poems leave a man who, in 1983, under martial law, "
         "wrote 'darogh' across an entire ghazal. I underline that word. (~50 sec)")

# 15. Thank you
s = new_slide(num=False)
rect(s, 0, 0, SW, 7.5, INK)
text(s, 1.0, 1.2, SW - 2.0, 1.6, [dict(t="شکریہ", ur=True, size=66, color=RGBColor(0xF3, 0xE3, 0xC3),
                                       align=PP_ALIGN.CENTER)], anchor=MSO_ANCHOR.MIDDLE)
text(s, 1.0, 2.85, SW - 2.0, 0.6, [dict(t="Thank you  ·  Questions?", size=26, font=SERIF, color=WHITE,
                                        align=PP_ALIGN.CENTER)])
rect(s, SW / 2 - 1.2, 3.7, 2.4, 0.03, GOLD)
text(s, 1.5, 4.0, SW - 3.0, 2.6, [
    dict(t="Key sources", size=12, bold=True, color=GOLD, align=PP_ALIGN.CENTER),
    dict(t="Madni, A. H. (2013). Kulliyat-e-Azeez Hamid Madani (Z. S. Saifi, Ed.). Academy Bazyaft.", size=11,
         color=RGBColor(0xD9, 0xD4, 0xC8), align=PP_ALIGN.CENTER, space=4),
    dict(t="Tariq, Q. (2011). Jin Se Teri Bazm Mein The Hangame: Azeez Hamid Madani — Hayat-o-Fan.", size=11,
         color=RGBColor(0xD9, 0xD4, 0xC8), align=PP_ALIGN.CENTER),
    dict(t="Rekhta digital editions  ·  Orwell (1945, 1949)  ·  Taylor (2003)  ·  Postman (1992)  ·  Semab (2026)",
         size=11, color=RGBColor(0xD9, 0xD4, 0xC8), align=PP_ALIGN.CENTER),
    dict(t="With thanks to Dr. Zafar Saeed Saify and my Phupho, Dr. Qurratulain Tariq.", size=12, italic=True,
         color=WHITE, align=PP_ALIGN.CENTER, space=10),
])
notes(s, "Shukriya. Special thanks to Dr. Saify, who gave me the Kulliyat and the family history, "
         "and to my Phupho, who helped polish the Urdu of the essay. Happy to take questions.")

out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Aziz_Hamid_Madni_Presentation.pptx")
prs.save(out)
print("saved", out, len(prs.slides), "slides")
