#!/usr/bin/env python3
"""
Generates the PowerPoint presentation for "Etcd 101: The parts they don't teach you"
Requirements: pip install python-pptx
Run: python etcd-pptx.py → produces etcd101_codemotion_2026.pptx
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from lxml import etree as _etree
from pygments import lex
from pygments.lexers import BashLexer
from pygments.token import Comment, Name, String, Number, Operator, Punctuation

# ── Colors (matched to rm26 template: orange/blue scheme) ──
# Template theme: dk1=#0E1E30, accent4=#FF5C00 (orange), lt2=#1E66FA (blue)
# Semantic: WHITE = primary text, LIGHT_GRAY = secondary, GRAY = muted
WHITE      = RGBColor(0x0E, 0x1E, 0x30)   # primary text — template dk1 (navy)
LIGHT_GRAY = RGBColor(0x33, 0x42, 0x55)   # secondary body text
GRAY       = RGBColor(0x6B, 0x7B, 0x8D)   # muted / tertiary
ORANGE     = RGBColor(0xFF, 0x5C, 0x00)   # accent4 from template
GREEN      = RGBColor(0x00, 0x96, 0x5C)   # accent3 from template
YELLOW     = RGBColor(0xC4, 0x8A, 0x00)   # dark gold for light bg
RED        = RGBColor(0xD8, 0x2A, 0x76)   # accent2 from template (magenta-red)
DARK_ORANGE = RGBColor(0xC4, 0x46, 0x00)
DARK_GREEN  = RGBColor(0x00, 0x6B, 0x40)
BLUE_BOX    = RGBColor(0x0E, 0x1E, 0x30)  # template dk1 — navy boxes
CODE_BG    = RGBColor(0x0E, 0x1E, 0x30)   # dark navy bg for code blocks
ON_DARK    = RGBColor(0xFF, 0xFF, 0xFF)   # actual white — text on dark boxes/banners
ON_CODE    = RGBColor(0x51, 0xE5, 0xFF)   # accent1 cyan — code text on dark CODE_BG

# ── Syntax-highlight helpers ─────────────────────────────
_BASH_LEXER = BashLexer(stripnl=False, stripall=False)
_NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'

# Syntax highlight colors — render on dark CODE_BG (#0E1E30), stay bright
_SH_GRAY   = RGBColor(0x7B, 0x8E, 0xA0)   # muted on navy
_SH_WHITE  = RGBColor(0xE8, 0xEC, 0xF0)   # near-white
_SH_LGRAY  = RGBColor(0xB0, 0xBC, 0xCC)   # light on navy
_SH_GREEN  = RGBColor(0x54, 0xF0, 0xB2)   # accent5 — bright green
_SH_YELLOW = RGBColor(0xF8, 0xDB, 0x5C)   # accent6 — gold
_SH_ORANGE = RGBColor(0xFF, 0x5C, 0x00)   # accent4 — orange

def _token_color(ttype, value=''):
    if ttype in Comment:      return _SH_GRAY
    if ttype in Name.Builtin: return RGBColor(0x56, 0x9C, 0xD6)
    if ttype in Name.Variable: return _SH_ORANGE
    if ttype in String:       return _SH_YELLOW
    if ttype in Number:       return RGBColor(0xB5, 0xCE, 0xA8)
    if ttype in Operator or ttype in Punctuation: return _SH_WHITE
    if value.startswith('-'): return _SH_LGRAY
    return _SH_GREEN

def _add_run(para_p, text, color, size_pt):
    if not text:
        return
    r = _etree.SubElement(para_p, f'{{{_NS_A}}}r')
    rPr = _etree.SubElement(r, f'{{{_NS_A}}}rPr')
    rPr.set('lang', 'en-US')
    rPr.set('dirty', '0')
    rPr.set('b', '0')
    rPr.set('sz', str(int(size_pt * 100)))
    solidFill = _etree.SubElement(rPr, f'{{{_NS_A}}}solidFill')
    srgbClr   = _etree.SubElement(solidFill, f'{{{_NS_A}}}srgbClr')
    srgbClr.set('val', str(color))
    latin = _etree.SubElement(rPr, f'{{{_NS_A}}}latin')
    latin.set('typeface', 'Cascadia Code')
    t = _etree.SubElement(r, f'{{{_NS_A}}}t')
    t.text = text

import copy as _copy
_tpl = Presentation('rm26-template.pptx')
# Save slide XML from template slides we want to preserve
_keep_first = _tpl.slides[0]  # slide 1
_keep_pen = _tpl.slides[11]   # slide 12 (penultimate)
_keep_last = _tpl.slides[12]  # slide 13 (last)

prs = Presentation('rm26-template.pptx')
# Store layout indices from the template copy (before deleting slides)
_LAYOUT_FIRST = list(_tpl.slide_layouts).index(_keep_first.slide_layout)
_LAYOUT_ENDING_PEN = list(_tpl.slide_layouts).index(_keep_pen.slide_layout)
_LAYOUT_ENDING_LAST = list(_tpl.slide_layouts).index(_keep_last.slide_layout)

# Delete ALL template slides — we'll re-add the ones we need
_del_ns = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
while len(prs.slides) > 0:
    rId = prs.slides._sldIdLst[0].get(_del_ns + 'id')
    prs.part.drop_rel(rId)
    prs.slides._sldIdLst.remove(prs.slides._sldIdLst[0])

# Re-add template slide 1 as the first slide
_s1 = prs.slides.add_slide(prs.slide_layouts[_LAYOUT_FIRST])
for shape in _keep_first.shapes:
    _el = _copy.deepcopy(shape._element)
    _s1.shapes._spTree.append(_el)
W = prs.slide_width   # 10" (from template)
H = prs.slide_height  # 5.625" (from template)
# Scale factor: template is 10×5.625 vs original design at 13.333×7.5
_SCALE = W / Inches(13.333)  # 0.75
_LAYOUT_TITLE   = 14  # TITLE_1 — CENTER_TITLE + SUBTITLE (template slide 4)
_LAYOUT_SECTION = 8   # ONE_COLUMN_TEXT_1_1 — TITLE + SUBTITLE + BODY (template slide 8)
_LAYOUT_CONTENT = 14  # TITLE_1 — same as template slide 4
_LAYOUT_BLANK   = 11  # BLANK_1_1 — minimal blank (fallback)

# ── Helper functions ────────────────────────────────────
def set_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_text(slide, left, top, width, height, text, size=18, color=WHITE, bold=False, align=PP_ALIGN.LEFT, font_name="Segoe UI"):
    txBox = slide.shapes.add_textbox(Emu(left), Emu(top), Emu(width), Emu(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(_spt(size))
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = align
    return txBox

def add_multiline(slide, left, top, width, height, lines, size=18, color=WHITE, line_spacing=1.5, font_name="Segoe UI", bullet_color=ORANGE):
    """lines = list of (text, color, bold) or just str"""
    txBox = slide.shapes.add_textbox(Emu(left), Emu(top), Emu(width), Emu(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        if isinstance(line, str):
            txt, clr, bld = line, color, False
        else:
            txt, clr, bld = line
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = txt
        p.font.size = Pt(_spt(size))
        p.font.color.rgb = clr
        p.font.bold = bld
        p.font.name = font_name
        p.space_after = Pt(_spt(size) * (line_spacing - 1))
    return txBox

def add_code_block(slide, left, top, width, height, code_text, size=14):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Emu(left), Emu(top), Emu(width), Emu(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = CODE_BG
    shape.line.fill.background()
    shape.shadow.inherit = False
    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_left = Pt(_spt_code(16))
    tf.margin_top = Pt(_spt_code(12))
    tf.margin_right = Pt(_spt_code(16))
    tf.margin_bottom = Pt(_spt_code(12))
    scaled_size = _spt_code(size)
    for i, line in enumerate(code_text.split("\n")):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.space_before = Pt(0)
        pPr = p._p.get_or_add_pPr()
        pPr.set('algn', 'l')
        tokens = [(tt, v.rstrip('\n')) for tt, v in lex(line, _BASH_LEXER) if v.strip('\n')]
        for ttype, value in tokens:
            _add_run(p._p, value, _token_color(ttype, value), scaled_size)
    return shape

def add_accent_bar(slide, left, top, width, height):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(left), Emu(top), Emu(width), Emu(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = ORANGE
    shape.line.fill.background()
    return shape

def add_demo_banner(slide):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, em(0.8), em(6.5), em(3.2), em(0.55))
    shape.fill.solid()
    shape.fill.fore_color.rgb = ORANGE
    shape.line.fill.background()
    tf = shape.text_frame
    tf.margin_left = Pt(0)
    tf.margin_top = Pt(0)
    tf.margin_bottom = Pt(0)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = "⬤  LIVE DEMO"
    p.font.size = Pt(_spt_code(20))
    p.font.color.rgb = ON_DARK
    p.font.bold = True
    p.font.name = "Segoe UI"
    p.alignment = PP_ALIGN.CENTER

def add_k8s_banner(slide):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, em(0.8), em(6.5), em(3.2), em(0.55))
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(0x1E, 0x66, 0xFA)  # template lt2 blue
    shape.line.fill.background()
    tf = shape.text_frame
    tf.margin_left = Pt(0)
    tf.margin_top = Pt(0)
    tf.margin_bottom = Pt(0)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = "K8S"
    p.font.size = Pt(_spt_code(20))
    p.font.color.rgb = ON_DARK
    p.font.bold = True
    p.font.name = "Segoe UI"
    p.alignment = PP_ALIGN.CENTER

def add_section_number(slide, number):
    add_text(slide, em(0.8), em(0.35), em(1), em(0.6),
             f"{number:02d}", size=14, color=ORANGE, bold=True)

def add_notes(slide, text):
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = text

def em(inches):
    return Emu(int(inches * 914400 * _SCALE))

def _spt(pt_val):
    """Scale a font size for the template dimensions.
    Uses a gentler scale (0.88) for small sizes. Minimum 12pt for body text."""
    if pt_val <= 18:
        return max(12, int(pt_val * 0.88))
    return int(pt_val * _SCALE)

def _spt_code(pt_val):
    """Scale for code blocks and diagram labels (dark bg, good contrast).
    Minimum 10pt — smaller is readable on dark backgrounds."""
    if pt_val <= 16:
        return max(10, int(pt_val * 0.82))
    return int(pt_val * _SCALE)

def _dbox(slide, left, top, w, h, text, bg, fg=ON_DARK, size=14, bold=False):
    """Filled rectangle for diagram slides."""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, em(left), em(top), em(w), em(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = bg
    shape.line.fill.background()
    tf = shape.text_frame
    tf.margin_left = Pt(_spt_code(6))
    tf.margin_top = Pt(_spt_code(4))
    tf.margin_bottom = Pt(_spt_code(4))
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(_spt_code(size))
    p.font.color.rgb = fg
    p.font.bold = bold
    p.font.name = "Segoe UI"
    p.alignment = PP_ALIGN.CENTER
    return shape

def _dline(slide, x1, y1, x2, y2, color=GRAY):
    """Straight connector for diagram slides."""
    conn = slide.shapes.add_connector(1, em(x1), em(y1), em(x2), em(y2))
    conn.line.fill.solid()
    conn.line.fill.fore_color.rgb = color
    conn.line.width = Pt(1)
    return conn

def std_slide(title_text, section_num=None, is_demo=False, is_k8s=False):
    slide = prs.slides.add_slide(prs.slide_layouts[_LAYOUT_CONTENT])
    # Remove placeholders to avoid labels/overlap with manual content
    for ph in list(slide.placeholders):
        if ph.placeholder_format.idx in (0, 1):
            sp = ph._element
            sp.getparent().remove(sp)
    # Place title manually at the top
    add_text(slide, em(0.8), em(0.55), em(11), em(0.8), title_text, size=32, color=WHITE, bold=True)
    if section_num is not None:
        add_section_number(slide, section_num)
    if is_demo:
        add_demo_banner(slide)
    elif is_k8s:
        add_k8s_banner(slide)
    return slide

def section_slide(section_title, section_num, subtitle=""):
    slide = prs.slides.add_slide(prs.slide_layouts[_LAYOUT_SECTION])
    # PH 0 = TITLE
    for ph in slide.placeholders:
        if ph.placeholder_format.idx == 0:
            ph.text = f"SECTION {section_num}"
            break
    # PH 1 = SUBTITLE
    for ph in slide.placeholders:
        if ph.placeholder_format.idx == 1:
            ph.text = section_title
            break
    # PH 2 = BODY — use for subtitle text, clear bullet formatting
    for ph in slide.placeholders:
        if ph.placeholder_format.idx == 2:
            ph.text = subtitle if subtitle else ""
            for p in ph.text_frame.paragraphs:
                pPr = p._p.get_or_add_pPr()
                # Remove bullet by setting buNone
                _buNone = _etree.SubElement(pPr, f'{{{_NS_A}}}buNone')
            break
    # CoNDENSE logo (white, same position as cover)
    slide.shapes.add_picture('logo-white-16-9.png', em(0.4), em(0.3), em(1.3))
    return slide


# Template slide 1 is already in the deck (kept from template).

# ═══════════════════════════════════════════════════════
#  SLIDE — Cover (talk title)
# ═══════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[_LAYOUT_TITLE])
# etcd logo — centered behind all text (add first for z-order)
_etcd_logo = s.shapes.add_picture('etcd-logo.png', em(4.5), em(0.8), em(4.3))
# Set ~80% transparent so text stays readable
_ns_p = 'http://schemas.openxmlformats.org/presentationml/2006/main'
_blipFill = _etcd_logo._element.find(f'{{{_ns_p}}}blipFill')
_blip = _blipFill.find(f'{{{_NS_A}}}blip')
_alphaModFix = _etree.SubElement(_blip, f'{{{_NS_A}}}alphaModFix')
_alphaModFix.set('amt', '20000')  # 20% opacity (80% transparent)
# Move it to the back of the shape tree (before placeholders)
_sp_tree = s.shapes._spTree
_sp_tree.remove(_etcd_logo._element)
_sp_tree.insert(2, _etcd_logo._element)
# PH 0 = CENTER_TITLE — talk title
for ph in s.placeholders:
    if ph.placeholder_format.idx == 0:
        ph.text = "Etcd 101"
        break
# PH 1 = SUBTITLE
for ph in s.placeholders:
    if ph.placeholder_format.idx == 1:
        ph.text = "The parts they don't teach you"
        break
# Logo — top left
s.shapes.add_picture('logo-black-16-9.png', em(0.4), em(0.3), em(1.3))
# Pronunciation + etymology — bottom right, subtle
add_text(s, em(5.0), em(6.2), em(7.5), em(0.5),
         "/ˈɛtsiːdiː/  —  \"etc\" as in et cetera + \"d\" as in distributed", size=14, color=GRAY, align=PP_ALIGN.RIGHT)
# Speaker info — centered below subtitle
add_text(s, em(0.45), em(5.2), em(12.4), em(0.5),
         "Nicola Racco  ·  Cloud Native Architect & CTO", size=18, color=GRAY, align=PP_ALIGN.CENTER)
add_notes(s, """Good morning everyone. My name is Nicola Racco, I'm Cloud Native Architect and CTO at CoNDENSE.tech.

Last year I watched a 200-node Kubernetes cluster go completely read-only. Deployments frozen. Pods not scheduling. Every controller retrying in a loop. The root cause? etcd hit its 2 GB storage quota — because nobody had configured compaction. One number, one oversight, total outage.

That's what this talk is about. Not the textbook definition of etcd — the parts that burn you in production.

Live demos throughout. Everything runs on a three-node cluster in Docker. You can reproduce it tonight.

Let's go.""")

# ═══════════════════════════════════════════════════════
#  SLIDE — The parts they teach you
# ═══════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[_LAYOUT_CONTENT])
for ph in list(s.placeholders):
    if ph.placeholder_format.idx in (0, 1):
        sp = ph._element
        sp.getparent().remove(sp)
add_text(s, em(0.8), em(0.55), em(11), em(0.5),
         "The parts they teach you", size=32, color=WHITE, bold=True)
add_text(s, em(0.8), em(1.1), em(11), em(0.4),
         "a quick tour of the internet's etcd wisdom", size=16, color=GRAY)

myths = [
    '"Kubernetes handles etcd for you."',
    '"More etcd nodes = more performance."',
    '"Just bump --quota-backend-bytes to 8 GB. Problem solved."',
    '"Disk I/O doesn\'t matter for etcd — it\'s mostly reads."',
]
y = em(2.2)
row_h = em(1.1)
for myth in myths:
    add_text(s, em(0.55), y, em(0.45), row_h, "✕", size=22, color=RED, bold=True)
    add_text(s, em(1.1), y, em(11.8), row_h, myth, size=22, color=LIGHT_GRAY)
    y += row_h

add_notes(s, """How many of you have hit the 2 GB alarm in production? [pause] About a third of the room — that's typical.

[Pause on each myth. Let the audience read it before you comment.]

"Kubernetes handles etcd for you." True for managed clusters, until it isn't. When etcd goes down, the expectation is that you know what to do. If you self-host, you're fully responsible. This myth is behind the majority of etcd production outages.

"More etcd nodes = more performance." Actually the opposite. Every write must be acknowledged by a quorum. Going from 3 to 5 nodes slows write throughput by about 5%.

"Just bump --quota-backend-bytes to 8 GB." The most common Stack Overflow answer. It treats the symptom. The database is growing because compaction isn't running. Making the bucket bigger just delays the explosion.

"Disk I/O doesn't matter — it's mostly reads." etcd is far more sensitive to disk performance than people expect — the consequences go beyond slow writes.

These aren't edge cases. Each one has caused real production incidents.

Before we go further — a question some of you are probably thinking about.""")

# ═══════════════════════════════════════════════════════
#  SLIDE — But isn't etcd being replaced?
# ═══════════════════════════════════════════════════════
s = std_slide("But isn't etcd being replaced?", section_num=0)

# Left: context
add_multiline(s, em(0.8), em(1.6), em(7.5), em(5.0), [
    ("The Kubernetes steering committee", ORANGE, True),
    ("has discussed making the storage backend pluggable.", LIGHT_GRAY, False),
    ("Not because etcd is broken —", LIGHT_GRAY, False),
    ("because operators want more deployment flexibility.", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Kine: a thin compatibility shim", ORANGE, True),
    ("▸ etcd-compatible gRPC → SQL (Postgres, MySQL, SQLite)", LIGHT_GRAY, False),
    ("▸ k3s uses SQLite in single-server mode, etcd in HA", LIGHT_GRAY, False),
    ("▸ Niche use cases — not production-grade clusters", LIGHT_GRAY, False),
], size=17, line_spacing=1.3)

# Right: verdict box
_v_bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, em(8.5), em(1.5), em(3.8), em(4.6))
_v_bg.fill.solid()
_v_bg.fill.fore_color.rgb = BLUE_BOX
_v_bg.line.fill.solid()
_v_bg.line.fill.fore_color.rgb = ORANGE
_v_bg.line.width = Pt(_spt_code(1.5))
_v_bg.shadow.inherit = False
add_text(s, em(8.7), em(1.7), em(3.4), em(0.4), "The answer:", size=13, color=ON_DARK)
add_text(s, em(8.7), em(2.1), em(3.4), em(1.2), "No.", size=48, color=ORANGE, bold=True)
add_multiline(s, em(8.7), em(3.5), em(3.4), em(2.4), [
    ("Every kubeadm, EKS, GKE, and", ON_DARK, False),
    ("AKS control plane runs etcd.", ON_DARK, False),
    ("Kine covers edge and dev.", _SH_LGRAY, False),
], size=14, line_spacing=1.2)
add_notes(s, """I get this question every time. Let's address it up front.

The Kubernetes steering committee has discussed making the storage backend pluggable. The core question isn't "is etcd bad" — it's "should Kubernetes be storage-backend-agnostic?"

Kine implements the etcd gRPC API and translates calls to SQL. k3s uses it with SQLite in single-server mode — useful for edge devices, CI environments. In HA mode, k3s uses embedded etcd.

But the reality: every kubeadm cluster, every EKS, GKE, and AKS control plane — etcd. The discussion is about long-term flexibility, not an active migration.

So no, etcd is not being replaced. That's why we're here. Now let me show you what it actually is.""")

# ═══════════════════════════════════════════════════════
#  SLIDE — What is etcd?
# ═══════════════════════════════════════════════════════
s = std_slide("What is etcd?", section_num=0)
add_multiline(s, em(0.8), em(1.6), em(6), em(5), [
    ("A distributed MVCC key-value store", ORANGE, True),
    ("written in Go  ·  open source  ·  CNCF graduated", GRAY, False),
    ("", WHITE, False),
    ("MVCC = Multi-Version Concurrency Control", WHITE, True),
    ("  Every write creates a new revision, old ones kept", LIGHT_GRAY, False),
    ("  → Time-travel queries (read any past revision)", LIGHT_GRAY, False),
    ("  → Real-time watch (stream changes since revision N)", LIGHT_GRAY, False),
    ("  → Safe concurrent access (no read locks)", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("▸ Strong consistency  (linearizable reads)", WHITE, True),
    ("▸ Watch  (push notifications, not polling)", WHITE, True),
    ("▸ Leases  (TTL-based locks / leader election)", WHITE, True),
    ("▸ Transactions  (atomic compare-and-swap)", WHITE, True),
    ("", WHITE, False),
    ("Used by: Kubernetes, Patroni, Vitess…", GRAY, False),
], size=16, line_spacing=1.1)
add_code_block(s, em(7.0), em(1.6), em(5.5), em(3),
"""# The etcd data model
$ etcdctl put /config/db "postgres"
OK

$ etcdctl get /config/db
/config/db
postgres

$ etcdctl watch /config/db
# streams every change in real time""", size=13)
add_notes(s, """Let's start with a shared definition, because "distributed key-value store" doesn't tell you much.

The most important thing to understand upfront: etcd is an MVCC store — Multi-Version Concurrency Control. Every write increments a global revision counter and creates a new entry. Old revisions are kept until explicitly compacted. This gives you three powerful capabilities for free:

Time-travel queries: read the value of any key at any past revision. "What was /config/db at revision 50?" — etcd can answer that.

Real-time watching: "stream all changes to /config/ since revision 100." This is how Kubernetes controllers work — they watch prefixes and catch up from their last known revision.

Safe concurrent access: readers never block writers. A read transaction sees a consistent snapshot at a specific revision while writes create new revisions. No read locks needed.

This MVCC model also has an operational cost — revisions accumulate and the database grows until you compact. We'll see exactly how that plays out later.

Strong consistency means every read returns the latest committed write, or it fails. No eventual consistency mode.

Watch is not polling — a long-lived gRPC stream that etcd pushes events onto.

Leases are TTL-based keys. Attach a TTL, and the key disappears if nobody renews it before it expires. This is how distributed locks and heartbeats are implemented.

Transactions give you atomic compare-and-swap: "set this key to X, but only if it currently holds value Y". One round trip, no locks.

These four primitives make etcd a natural fit for: distributed configuration, service discovery, distributed locking, and leader election in any clustered system. Kubernetes is the most prominent user, but Patroni uses it for Postgres HA, Vitess for topology metadata. Even CockroachDB uses etcd's Raft library — not etcd itself, but a testament to how foundational the project's components are. The code on the right shows a completely non-Kubernetes example — a plain config key. We'll use the same model throughout.""")

# ═══════════════════════════════════════════════════════
#  SLIDE — Lab Setup: Install tools
# ═══════════════════════════════════════════════════════
s = std_slide("Lab Setup — Install tools (macOS)", section_num=0)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(2.5), [
    ("No Kubernetes needed for this lab!", ORANGE, True),
    ("Just Docker Desktop and etcdctl", LIGHT_GRAY, False),
], size=20, line_spacing=1.5)
add_code_block(s, em(0.8), em(3.0), em(11.5), em(1.5),
"""$ brew install etcd   # ships etcdctl — the etcd CLI""", size=14)
add_multiline(s, em(0.8), em(4.8), em(3), em(0.5), [
    ("Verify:", ORANGE, True),
], size=16)
add_code_block(s, em(0.8), em(5.2), em(11.5), em(1.3),
"""$ etcdctl version   # API version: 3.x""", size=14)
add_notes(s, """Before any theory, let's get our hands on a real cluster.

No Kubernetes, no cloud account. Just Docker Desktop and etcdctl.

[Run: etcdctl version]

API version 3. That's all we need.""")

# ═══════════════════════════════════════════════════════
#  SLIDE — Lab Setup: Docker Compose cluster
# ═══════════════════════════════════════════════════════
s = std_slide("Lab Setup — 3-node etcd cluster", section_num=0)
add_code_block(s, em(0.8), em(1.6), em(5.8), em(4.7),
"""# docker-compose.yaml (×3 nodes)
services:
  etcd1:
    image: gcr.io/.../etcd:v3.6.8
    command:
      - etcd
      - --name=etcd1
      - --listen-client-urls=
          http://0.0.0.0:2379
      - --advertise-client-urls=
          http://etcd1:2379
      - --initial-cluster=
          etcd1=...:2380,
          etcd2=...:2380,
          etcd3=...:2380
      - --initial-cluster-state=new
    ports: ["2379:2379"]
  etcd2/etcd3: same, different ports""", size=11)
add_code_block(s, em(7.0), em(1.6), em(5.5), em(4.7),
"""# Start the cluster
$ docker compose up -d

# Configure etcdctl
$ export ETCDCTL_ENDPOINTS=\\
    http://localhost:2379,\\
    http://localhost:2381,\\
    http://localhost:2383

# Verify
$ etcdctl endpoint health
http://localhost:2379 is healthy
http://localhost:2381 is healthy
http://localhost:2383 is healthy

$ etcdctl endpoint status \\
    --write-out=table""", size=12)
add_notes(s, """Three nodes, three containers, three exposed ports.

Each node declares the other two via --initial-cluster. This is how Raft peers find each other at bootstrap. --initial-cluster-state=new tells each node "you are forming a fresh cluster" — as opposed to "existing", which means "join a running cluster". We'll come back to that distinction during the recovery demo.

No TLS for the lab. In production you'd use mutual TLS for both peer and client communication, but HTTP keeps demo commands clean and readable.

[Run: docker compose up -d]
[Run: export ETCDCTL_ENDPOINTS]
[Run: etcdctl endpoint health]

Three healthy. That was easy — plain HTTP, no auth. In production Kubernetes, it's a different story.""")

# Connecting to etcd in Kubernetes (contrast with lab)
s = std_slide("Connecting to etcd in Kubernetes", section_num=0, is_k8s=True)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(4.7), [
    ("Our lab: plain HTTP, no auth", GREEN, True),
    ("Production K8s: mTLS, distroless image", RED, True),
    ("", WHITE, False),
    ("Static pod in kube-system", ORANGE, True),
    ("Managed by kubelet, not the scheduler", LIGHT_GRAY, False),
    ("The image is distroless — no shell", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Cert paths (kubeadm):", ORANGE, True),
    ("/etc/kubernetes/pki/etcd/ca.crt", GREEN, False),
    ("/etc/kubernetes/pki/etcd/healthcheck-client.crt", GREEN, False),
    ("/etc/kubernetes/pki/etcd/healthcheck-client.key", GREEN, False),
    ("", WHITE, False),
    ("Managed K8s (GKE, EKS, AKS):", GRAY, False),
    ("No direct access — control plane is opaque", GRAY, False),
], size=15, line_spacing=1.2)
add_code_block(s, em(7.0), em(1.6), em(5.5), em(4.7),
"""# Option A: kubectl exec (no shell needed)
$ kubectl -n kube-system exec \\
  etcd-<node> -- etcdctl \\
  --cacert=/etc/kubernetes/pki/etcd/ca.crt \\
  --cert=.../healthcheck-client.crt \\
  --key=.../healthcheck-client.key \\
  endpoint health

# Option B: SSH to the control-plane node
$ export ETCDCTL_CACERT=.../ca.crt
$ export ETCDCTL_CERT=.../healthcheck-client.crt
$ export ETCDCTL_KEY=.../healthcheck-client.key
$ export ETCDCTL_ENDPOINTS=https://127.0.0.1:2379
$ etcdctl endpoint health""", size=11)
add_notes(s, """Quick contrast. We just connected with plain HTTP. In production Kubernetes, etcd is locked down with mTLS.

The image is distroless: no sh, no bash. kubectl exec -- sh returns "executable not found." Pass etcdctl directly.

Two options: kubectl exec with cert flags, or SSH to the control-plane node. Use healthcheck-client.crt — kubeadm generates it specifically for operator access.

For managed clusters (GKE, EKS, AKS): you don't have direct access. The control plane is opaque.

Back to our lab — let's explore what we've got.""")

# Demo: Getting to know our cluster
s = std_slide("Getting to know our cluster", section_num=0, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(11.5), em(2.5),
"""$ etcdctl endpoint status --write-out=table

+----------------+------------------+---------+---------+-----------+...
|    ENDPOINT    |        ID        | VERSION | DB SIZE | IS LEADER |...
+----------------+------------------+---------+---------+-----------+...
| 127.0.0.1:2379 | 8e9e05c52164694d |  3.6.x  |  20 kB  |   true    |...
| 127.0.0.1:2381 | ...              |  3.6.x  |  20 kB  |   false   |...
| 127.0.0.1:2383 | ...              |  3.6.x  |  20 kB  |   false   |...
+----------------+------------------+---------+---------+-----------+...""", size=13)
add_code_block(s, em(0.8), em(4.2), em(11.5), em(2.2),
"""# While we talk theory, let's stress the cluster in the background:
$ VALUE=$(head -c 256 /dev/urandom | base64)
$ for i in $(seq 1 6000); do
    etcdctl put /demo/key "${VALUE}-${i}"
  done &
# ↑ writing the same key 6,000 times — we'll check the result later""", size=13)
add_notes(s, """etcdctl endpoint status with table output gives us a complete picture in one command.

Endpoint, member ID, version, database size, who is the leader — and in the full output, the Raft term and Raft index.

The term starts at 1 and increments with every leader election. A rising term in production means instability. The index is the Raft log length — how many operations have committed. A large divergence between nodes means one is lagging.

[Run: etcdctl endpoint status --write-out=table]

Notice the DB SIZE column — about 20KB for a fresh cluster.

Now launch the write loop in the background. We're going to write the same key 6,000 times with a ~256 byte value. By the time we reach the revision model slides, it'll be done and we can see what happened to the DB size.

[Run: VALUE=$(head -c 256 /dev/urandom | base64)]
[Run: for i in $(seq 1 6000); do etcdctl put /demo/key "${VALUE}-${i}"; done &]

Let it run. While it runs, let me show you the four primitives you'll use throughout the talk.""")

# Basic etcd commands
s = std_slide("The basics: put, get, watch", section_num=0, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(5.8), em(4.7),
"""# PUT — write a key
$ etcdctl put /app/config '{"port":8080}'
OK

# GET — read it back
$ etcdctl get /app/config
/app/config
{"port":8080}

# GET with prefix — list a subtree
$ etcdctl get /app/ --prefix --keys-only
/app/config

# DELETE
$ etcdctl del /app/config""", size=13)
add_code_block(s, em(7.0), em(1.6), em(5.5), em(4.7),
"""# WATCH — push notifications
# Terminal 1:
$ etcdctl watch /app/ --prefix
# ... blocks, waiting for events ...

# Terminal 2:
$ etcdctl put /app/config '{"port":9090}'

# → Terminal 1 instantly shows:
#   PUT  /app/config  {"port":9090}

# No polling. etcd pushes every change
# to all subscribers in real time.""", size=13)
add_notes(s, """Let's get our hands dirty. Three operations that make etcd more than a key-value store.

[Run: etcdctl put /app/config '{"port":8080}']
[Run: etcdctl get /app/config]

Put and get — familiar. But prefix queries are the key: one GET /app/ --prefix returns everything under a path. This is how Kubernetes organizes its entire state tree.

[Open a second terminal]
[Terminal 1: etcdctl watch /app/ --prefix]
[Terminal 2: etcdctl put /app/config '{"port":9090}']

Watch — the event appears instantly. No polling. That's how etcd works as a key-value store. But what does this look like in Kubernetes?""")

# Kubernetes keys — what's actually stored
s = std_slide("Exploring /registry/", section_num=0, is_k8s=True)
add_code_block(s, em(0.8), em(1.6), em(11.5), em(4.5),
"""# All Kubernetes keys
$ etcdctl get /registry/ --prefix --keys-only | head -20

/registry/apiregistration.k8s.io/apiservices/v1.apps
/registry/configmaps/default/kube-root-ca.crt
/registry/deployments/kube-system/coredns
/registry/namespaces/default
/registry/pods/kube-system/etcd-control-plane
/registry/secrets/default/default-token-xxxxx
...

# Every K8s object → a key in etcd
# The value is a serialized protobuf""", size=13)
add_notes(s, """Everything in Kubernetes is a key in etcd under /registry/.

The path encodes the complete object identity: resource type, namespace, name. /registry/deployments/kube-system/coredns is the CoreDNS Deployment. /registry/secrets is where Secrets land — which is why etcd encryption at rest matters.

No magic. No separate database. Every kubectl get reads from one of these paths. Every kubectl apply writes to one.

The same put, get, and prefix queries you just ran — that's exactly what kube-apiserver does under the hood. Now — how do Kubernetes controllers react to changes? They use Watch.""")

# Watch: K8s application
s = std_slide("Watch: the controller engine", section_num=0, is_k8s=True)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(2), [
    ("No polling!", ORANGE, True),
    ("Controllers receive push events", LIGHT_GRAY, False),
    ("via gRPC stream", LIGHT_GRAY, False),
], size=18, line_spacing=1.4)
add_code_block(s, em(0.8), em(2.9), em(11.5), em(2.2),
"""# Terminal 1: watch
$ etcdctl watch /registry/pods --prefix

# Terminal 2: create a pod
$ kubectl run nginx --image=nginx

# → The watch shows the PUT event in real time
# This is exactly what kubelet does""", size=13)
add_multiline(s, em(0.8), em(5.2), em(11.5), em(0.8), [
    ("ErrCompacted:", YELLOW, True),
    ("If a watcher lags behind the compaction point, etcd closes the stream.", LIGHT_GRAY, False),
    ("The controller must re-list all keys and resume from the current revision.", LIGHT_GRAY, False),
], size=12, line_spacing=1.1)
add_notes(s, """Every Kubernetes controller is an infinite loop that watches etcd and reconciles state. The scheduler watches /registry/pods for unscheduled pods. kubelet watches pods assigned to its node. They don't poll — they watch.

This is the same watch primitive you just used. The difference: Kubernetes controllers watch /registry/ prefixes, and they rely on revision history to catch up after restarts.

If a controller lags behind the compaction point, etcd closes the stream with ErrCompacted. The controller must re-list and resume. We'll understand why when we cover compaction.

Watch is the first coordination primitive. The second one is leases.""")

# Lease: the etcd primitive
s = std_slide("Leases: TTL-based key expiration", section_num=0, is_demo=True)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(4.5), [
    ("What is a Lease?", ORANGE, True),
    ("A TTL handle that you attach keys to.", LIGHT_GRAY, False),
    ("Lease expires → keys deleted automatically.", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("The lifecycle:", ORANGE, True),
    ("1.  Grant a lease with a TTL", LIGHT_GRAY, False),
    ("2.  Attach keys to it (put --lease=...)", LIGHT_GRAY, False),
    ("3.  Renew periodically to keep it alive", LIGHT_GRAY, False),
    ("4.  Stop renewing → keys vanish", RED, False),
    ("", WHITE, False),
    ("Use cases: distributed locks, leader election,", GRAY, False),
    ("service registration, session keep-alive", GRAY, False),
], size=17, line_spacing=1.15)
add_code_block(s, em(7.0), em(1.6), em(5.5), em(3.8),
"""# Grant a 10-second lease
$ etcdctl lease grant 10
lease 694d8257013fff05 granted with TTL(10s)

# Attach a key to the lease
$ etcdctl put /service/web1 "alive" \\
    --lease=694d8257013fff05

# Renew it (or let it expire)
$ etcdctl lease keep-alive 694d8257013fff05

# After TTL expires: key is gone
$ etcdctl get /service/web1
# (empty)""", size=12)
add_multiline(s, em(7.0), em(5.5), em(5.5), em(0.8), [
    ("Key insight:", ORANGE, True),
    ("Every renewal is an etcd write.", YELLOW, False),
    ("It goes through Raft. It fsyncs to WAL.", GRAY, False),
], size=14, line_spacing=1.1)
add_notes(s, """The second coordination primitive: Leases.

[Run: etcdctl lease grant 10]
[Run: etcdctl put /service/web1 "alive" --lease=...]
[Wait 10 seconds, then: etcdctl get /service/web1 — empty]

A Lease is a TTL handle. Attach keys, renew periodically. Stop renewing — process crashes, network partition, slow disk — the keys vanish automatically.

No ZooKeeper, no Redis, no custom protocol. The etcd client library wraps this into a few lines of Go.

The operational insight: every renewal is an etcd write. Raft, fsync, the whole path. If your disk is slow, renewals are slow. Keep that in mind — we'll see the consequences next.""")

# Lease: the Kubernetes synthesis
s = std_slide("Lease in Kubernetes: leader election", section_num=0, is_k8s=True)
add_multiline(s, em(0.8), em(1.6), em(11.5), em(3.0), [
    ("How do Kubernetes leaders work?", WHITE, True),
    ("kube-scheduler and controller-manager use etcd leases", LIGHT_GRAY, False),
    ("to elect a single active leader at a time.", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("▸ Lease = TTL-based lock", ORANGE, False),
    ("▸ If the leader doesn't renew → lease expires → new leader", LIGHT_GRAY, False),
    ("▸ Namespace: kube-system / Object: Lease", LIGHT_GRAY, False),
], size=17, line_spacing=1.25)
# Callout: the lease-fsync connection
_lb = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, em(0.8), em(4.5), em(11.5), em(1.5))
_lb.fill.solid()
_lb.fill.fore_color.rgb = BLUE_BOX
_lb.line.fill.solid()
_lb.line.fill.fore_color.rgb = ORANGE
_lb.line.width = Pt(_spt_code(2))
add_multiline(s, em(1.0), em(4.6), em(11.1), em(1.3), [
    ("Slow disk → lease renewal delayed → scheduler loses leadership", ON_DARK, True),
    ("→ spurious control plane re-election — caused by a disk, not a bug", ON_DARK, False),
    ("etcd performance affects every layer above it.", ORANGE, True),
], size=14, line_spacing=1.15)
add_notes(s, """Same primitive, applied to Kubernetes. kube-scheduler and kube-controller-manager use etcd leases for leader election. The active replica renews every 2 seconds. If it can't renew within 10 seconds, it releases leadership.

That renewal is an etcd write — Raft, fsync, the whole path. Slow disk means slow renewals. Slow enough, and the scheduler loses its lease even though it's perfectly healthy.

This is the thread that will run through the entire talk: etcd performance affects every layer above it. Disk latency, write amplification, compaction — they all connect here.

We'll keep coming back to this. Now let's understand the architecture.""")

# ═══════════════════════════════════════════════════════
#  SECTION 1 — The right mental model
# ═══════════════════════════════════════════════════════
s = section_slide("Etcd: the right mental model", 1, "It's not \"just a key-value store\"")
add_notes(s, """Section 1: The right mental model.

Most engineers who work with Kubernetes have a vague understanding of etcd — "it's the thing that stores cluster state." That mental model will fail you in production.

Let's open the box.""")

# Architecture
s = std_slide("etcd Architecture", section_num=1)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(5), [
    ("Log replicated with Raft consensus", WHITE, True),
    ("", WHITE, False),
    ("▸ Write-Ahead Log (WAL)", LIGHT_GRAY, False),
    ("    Every write goes to disk first (fsync)", GRAY, False),
    ("", WHITE, False),
    ("▸ BoltDB backend", LIGHT_GRAY, False),
    ("    B+ tree — the persistent storage", GRAY, False),
    ("", WHITE, False),
    ("▸ In-memory index", LIGHT_GRAY, False),
    ("    Fast lookup: key → revision", GRAY, False),
], size=18, line_spacing=1.2)
# ── Diagram: etcd Architecture (right column) ──
# Client at top
_dbox(s, 8.55, 1.55, 2.4, 0.52, "CLIENT", BLUE_BOX, ON_DARK, size=12, bold=True)
_a0 = _dline(s, 9.75, 2.07, 9.75, 2.72, ORANGE)
_a0.line.width = Pt(1)
add_text(s, em(9.82), em(2.20), em(0.5), em(0.32), "①", size=10, color=ORANGE, bold=True)

# Leader outline (drawn first so sub-boxes layer on top)
_arch_ldr = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, em(7.35), em(2.72), em(4.80), em(2.48))
_arch_ldr.fill.solid()
_arch_ldr.fill.fore_color.rgb = RGBColor(0x0D, 0x16, 0x28)
_arch_ldr.line.fill.solid()
_arch_ldr.line.fill.fore_color.rgb = ORANGE
_arch_ldr.line.width = Pt(_spt_code(2))
add_text(s, em(7.45), em(2.80), em(4.60), em(0.38), "LEADER", size=12, color=ORANGE, bold=True, align=PP_ALIGN.CENTER)

# Leader internals
_dbox(s, 7.60, 3.22, 4.30, 0.50, "WAL  (fdatasync)", DARK_ORANGE, ON_DARK, size=11)
_dbox(s, 7.60, 3.82, 4.30, 0.50, "BoltDB  (B+ tree)", DARK_GREEN, ON_CODE, size=11)
_dbox(s, 7.60, 4.42, 4.30, 0.50, "In-Memory Index", BLUE_BOX, ON_DARK, size=11)

# Raft replication label (drawn BEFORE arrows so it's behind them, with bg)
add_text(s, em(7.40), em(5.20), em(4.70), em(0.35), "Raft replication ↓", size=11, color=ORANGE, bold=True, align=PP_ALIGN.CENTER)

# Leader → followers arrows (start below the label)
_al = _dline(s, 9.75, 5.52, 8.40, 5.85, ORANGE)
_al.line.width = Pt(1)
_ar = _dline(s, 9.75, 5.52, 11.10, 5.85, ORANGE)
_ar.line.width = Pt(1)

# Follower nodes
_dbox(s, 7.35, 5.85, 2.10, 0.50, "FOLLOWER A", BLUE_BOX, ON_DARK, size=11, bold=True)
_dbox(s, 10.05, 5.85, 2.10, 0.50, "FOLLOWER B", BLUE_BOX, ON_DARK, size=11, bold=True)
add_notes(s, """Three layers. Each one will get its own slide — for now let's just name them and understand the relationship.

The WAL is durability: writes go here first, before anything else. BoltDB is persistence: the actual stored data. The in-memory index is speed: fast key lookups without hitting the disk on every read.

Together, orchestrated by Raft across multiple nodes, they give you a consistent, durable, high-throughput key-value store. The diagram on the right shows the topology: a leader with all three layers, follower nodes that mirror the log.

We'll go deep on each component in the next three slides.""")

# Raft in 60 seconds
s = std_slide("Raft in 60 seconds", section_num=1)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(5.0), [
    ("Leader Election", ORANGE, True),
    ("One leader per term (term = election epoch)", LIGHT_GRAY, False),
    ("Leader sends heartbeats to followers", LIGHT_GRAY, False),
    ("No heartbeat for election-timeout → new election", GRAY, False),
    ("", WHITE, False),
    ("Log Replication", ORANGE, True),
    ("Client write → leader appends to WAL", LIGHT_GRAY, False),
    ("Leader replicates entry to all followers", LIGHT_GRAY, False),
    ("Majority ack → entry is committed", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Safety guarantee", ORANGE, True),
    ("Never two leaders in the same term", LIGHT_GRAY, False),
    ("Committed entries are never lost or overwritten", LIGHT_GRAY, False),
], size=16, line_spacing=1.15)
add_multiline(s, em(7.0), em(1.6), em(5.5), em(4.7), [
    ("The heartbeat cycle:", ORANGE, True),
    ("Leader sends heartbeat every 100ms (default)", LIGHT_GRAY, False),
    ("Followers reset their election timer on each one", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("If a follower doesn't hear from the leader", WHITE, True),
    ("for 1000ms (election-timeout, default):", WHITE, False),
    ("→ it assumes the leader is dead", YELLOW, False),
    ("→ starts a new election", YELLOW, False),
    ("→ Raft term increments by 1", YELLOW, False),
    ("", WHITE, False),
    ("Why disk latency matters here:", ORANGE, True),
    ("The leader must WAL-fsync + replicate", LIGHT_GRAY, False),
    ("within the heartbeat interval.", LIGHT_GRAY, False),
    ("Slow fsync → late heartbeat → false election", RED, False),
], size=16, line_spacing=1.1)
add_notes(s, """Raft keeps all nodes synchronized. Three things matter operationally.

One leader at a time. The term number increments with every election. In endpoint status, a rising term means instability — usually disk latency causing the leader to miss heartbeats, or network issues between peers.

The Raft index is the total count of committed log entries. All nodes should converge to the same index. If one node's index is significantly behind, it's catching up — either replaying from the leader's log or receiving a snapshot.

All writes go through the leader. The leader appends to its WAL, replicates the entry to followers, and commits once a majority acknowledge. This is why more nodes means slower writes (more round-trips to reach quorum), and why the leader's disk latency is the cluster's throughput ceiling — every write waits for the leader's WAL fdatasync.

The safety guarantee: no two leaders in the same term, and committed entries are never lost or overwritten. This is what enables linearizable reads and makes split-brain impossible.""")

# BoltDB in 60 seconds
s = std_slide("BoltDB in 60 seconds", section_num=1)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(4.7), [
    ("Embedded B+ tree", ORANGE, True),
    ("Pure Go · single file on disk", LIGHT_GRAY, False),
    ("Backup etcd = copy this file", GRAY, False),
    ("", WHITE, False),
    ("Memory-mapped I/O", ORANGE, True),
    ("Reads from OS page cache — no syscall overhead", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Serialized writes", ORANGE, True),
    ("One write tx at a time (Raft already serializes)", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Buckets", ORANGE, True),
    ("Namespaces: keys, revisions, leases in separate buckets", LIGHT_GRAY, False),
], size=16, line_spacing=1.15)
add_code_block(s, em(7.0), em(1.6), em(5.5), em(2.8),
"""# The db file on disk
/var/lib/etcd/member/snap/db

# Inside the container:
$ docker exec etcd1 sh -c \\
  'ls -lh /etcd-data/member/snap/db'

-rw------- 1 root root 20.0K db""", size=13)
# B+ tree image
s.shapes.add_picture('b-plus-tree.png', em(7.0), em(4.5), em(5.5))
add_notes(s, """BoltDB is the component that causes most of the operational surprises in production.

It's embedded in the etcd process — no external server, single file on disk. That file IS your database. When you take a snapshot, you're copying this file. When you restore, you're replacing this file.

Reads use memory-mapped I/O. The OS maps the file into virtual address space — once a page is in the page cache, reads don't hit the storage device. This is why etcd's memory footprint should ideally cover the entire database: evicted pages become disk reads.

Writes are serialized, one transaction at a time. In practice this is not a constraint: Raft already serializes writes through the leader, so BoltDB never sees concurrent writes.""")

# BoltDB crash safety: meta pages
s = std_slide("How BoltDB stays crash-safe", section_num=1)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(5.0), [
    ("DB file layout:", ORANGE, True),
    ("  Page 0: meta page A", LIGHT_GRAY, False),
    ("  Page 1: meta page B", LIGHT_GRAY, False),
    ("  Page 2+: freelist, branch, leaf pages", GRAY, False),
    ("", WHITE, False),
    ("Copy-on-Write (COW):", ORANGE, True),
    ("Modified pages → written to NEW allocations", LIGHT_GRAY, False),
    ("Originals stay untouched until commit", GRAY, False),
    ("", WHITE, False),
    ("Commit sequence:", ORANGE, True),
    ("① Spill dirty nodes to new pages + fdatasync", LIGHT_GRAY, False),
    ("② Write meta to the inactive slot + fsync", YELLOW, True),
    ("   ↑ this is the atomic commit point", GRAY, False),
    ("Crash before ②? New pages are just orphans.", GREEN, False),
], size=16, line_spacing=1.15)
add_multiline(s, em(7.0), em(1.6), em(5.5), em(3.0), [
    ("Why this matters for operations:", ORANGE, True),
    ("", WHITE, False),
    ("The write hot path:", WHITE, True),
    ("  WAL fdatasync  ← 1 fsync per write", YELLOW, False),
    ("", WHITE, False),
    ("BoltDB commits in batches (~100ms):", WHITE, True),
    ("  COW pages + meta fsync, amortized", LIGHT_GRAY, False),
    ("  across many writes in the batch", GRAY, False),
    ("", WHITE, False),
    ("WAL fsync latency = etcd write latency.", RED, True),
], size=17, line_spacing=1.2)
add_notes(s, """BoltDB's crash safety relies on Copy-on-Write and dual meta pages.

The DB file starts with two meta pages (page 0 and page 1), then a freelist page tracking available pages, then the actual B+ tree data in branch pages (internal nodes, keys only) and leaf pages (key-value pairs).

Copy-on-Write: when a write transaction modifies data, BoltDB never mutates existing pages in-place. It allocates new pages, writes the modified data there, and only updates the meta page pointer at the very end. The old pages remain intact and readable by concurrent read transactions.

The commit sequence: (1) rebalance undersized nodes, (2) spill dirty nodes bottom-up to newly allocated pages + fdatasync, (3) write the meta page to the inactive slot (page 0 or page 1, whichever wasn't current) + fsync. Step 3 is the atomic commit point — everything before it is already safely on disk.

If a crash happens before the meta page write completes, the previous meta page still points to the old consistent state. The newly written pages become unreachable orphans — they're simply ignored on next open.

Important: BoltDB does NOT fsync on every individual etcd write. It batches commits on a configurable interval (--backend-batch-interval, default ~100ms). The per-write hot path is 1 fsync: the WAL fdatasync. BoltDB's COW + meta fsync is amortized across the batch. This is what backend_commit_duration_seconds tracks.

This is why wal_fsync_duration_seconds is THE metric — it's the per-write latency bottleneck.

Deep dive (Chinese): frankma.me/posts/database/boltdb/""")
add_text(s, em(0.8), em(6.5), em(5.8), em(0.3),
         "Deep dive: frankma.me/posts/database/boltdb", size=12, color=GRAY)

# BoltDB: data layout
s = std_slide("BoltDB: how etcd uses it", section_num=1)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(5.2), [
    ("BoltDB is keyed by revision, not key name", ORANGE, True),
    ("", WHITE, False),
    ("A GET /mykey does two lookups:", WHITE, False),
    ("", WHITE, False),
    ("  1.  In-memory index (treeIndex)", GREEN, True),
    ("       key name  →  current revision", LIGHT_GRAY, False),
    ("       (in-memory B-tree, not in BoltDB)", GRAY, False),
    ("       rebuilt by scanning leaf pages on startup", GRAY, False),
    ("", WHITE, False),
    ("  2.  BoltDB leaf page lookup", GREEN, True),
    ("       revision  →  serialized KV protobuf", LIGHT_GRAY, False),
    ("", WHITE, False),
], size=17, line_spacing=1.2)
# ── Small diagram: two-step lookup ──
_dbox(s, 7.2, 1.8, 2.5, 0.55, "GET /mykey", BLUE_BOX, ON_DARK, size=12, bold=True)
_dline(s, 8.45, 2.35, 8.45, 2.85, ORANGE)
_dbox(s, 7.2, 2.85, 2.5, 0.75, "In-memory index\n/mykey → rev 102", RGBColor(0x1A, 0x3A, 0x1A), ON_CODE, size=11)
_dline(s, 8.45, 3.60, 8.45, 4.10, ORANGE)
_dbox(s, 7.2, 4.10, 2.5, 0.75, "BoltDB\nrev 102 → value", DARK_GREEN, ON_CODE, size=11)
add_text(s, em(9.85), em(3.15), em(2.8), em(0.4), "→  rev 102", size=12, color=ORANGE)
add_notes(s, """This is the insight that resolves the architecture.

BoltDB does not store data keyed by key name. It stores data keyed by revision number. When you PUT /mykey at revision 102, BoltDB stores: key=102, value=serialized KV pair. The key name "/mykey" is not in BoltDB's key space at all.

So how does `etcdctl get /mykey` work? Two lookups. The in-memory index — treeIndex — maps "/mykey" to its current revision, 102. Then BoltDB fetches the value for revision 102. A fast point lookup on a B+ tree.

This revision-based layout has some important consequences for how etcd behaves over time. That's exactly what Section 2 is about.""")

# ═══════════════════════════════════════════════════════
#  SLIDE — The in-memory index
# ═══════════════════════════════════════════════════════
s = std_slide("The in-memory index (treeIndex)", section_num=1)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(4.7), [
    ("What it is", ORANGE, True),
    ("A B-tree living entirely in RAM", LIGHT_GRAY, False),
    ("Maps key name → full revision history", LIGHT_GRAY, False),
    ("Rebuilt by scanning BoltDB on startup", GRAY, False),
    ("", WHITE, False),
    ("What it enables", ORANGE, True),
    ("▸ Fast key lookups without scanning BoltDB", LIGHT_GRAY, False),
    ("▸ Prefix queries (all /registry/ keys)", LIGHT_GRAY, False),
    ("▸ Historical reads and Watch streams", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Operational implication", ORANGE, True),
    ("Lives in process memory — grows with key count", LIGHT_GRAY, False),
    ("Not persisted; rebuilt from BoltDB on restart", GRAY, False),
], size=16, line_spacing=1.15)
add_code_block(s, em(7.0), em(1.6), em(5.5), em(3.2),
"""# The fields exposed via etcdctl get -w json
$ etcdctl get /mykey -w json | jq .kvs[0]
{
  "key": "L215a2V5",        # base64
  "create_revision": 98,
  "mod_revision": 102,
  "version": 3,             # times written
  "value": "dGVzdA==",      # base64
  "lease": 0
}
# lease stored in BoltDB, not in the index""", size=12)
add_notes(s, """The in-memory index is the layer that makes fast reads and watches possible.

It's called treeIndex in the etcd source — `server/mvcc/keyindex.go`. It uses Google's btree library. For every key, it stores a keyIndex struct: current revision, creation revision, write count, and the full revision history as a slice of generations.

It lives entirely in RAM. A cluster with a million keys has a million entries in this tree in memory. Size for it. And the index is not persisted to disk — etcd reconstructs it by replaying the WAL on every startup, which is why startup time scales with database size.

The code block on the right shows what you can observe via `etcdctl get -w json`: create_revision, mod_revision, version — these map directly to the keyIndex struct. Note that the lease field is stored in BoltDB, not in the treeIndex.

Now let's see how this connects to the revision model.""")

# ═══════════════════════════════════════════════════════
#  SECTION 2 — Revisions and Compaction
# ═══════════════════════════════════════════════════════
s = section_slide("Revisions and Compaction", 2, "The problem nobody explains")
add_notes(s, """Section 2: Revisions and Compaction.

This is the section where most etcd production incidents originate. The 2GB alarm that makes a Kubernetes cluster stop accepting changes. The etcd that grows silently until it refuses all writes.

The root cause is always the same: not understanding how etcd actually stores data.""")

# Revision model
s = std_slide("The revision model", section_num=2)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(5), [
    ("Every write → global revision +1", ORANGE, True),
    ("", WHITE, False),
    ("etcd is an MVCC store:", WHITE, False),
    ("it keeps ALL versions", WHITE, True),
    ("of every key until compaction", WHITE, False),
    ("", WHITE, False),
    ("PUT /mykey \"v1\"  → rev 100", GREEN, False),
    ("PUT /mykey \"v2\"  → rev 101", GREEN, False),
    ("PUT /mykey \"v3\"  → rev 102", GREEN, False),
    ("", WHITE, False),
    ("All 3 versions exist!", RED, True),
], size=18, line_spacing=1.2)
# ── Diagram: Revision timeline (right column) ──
_OLD_BG = RGBColor(0x25, 0x25, 0x38)

# BoltDB container (drawn first)
_rev_bdb = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, em(7.10), em(1.80), em(5.20), em(3.00))
_rev_bdb.fill.solid()
_rev_bdb.fill.fore_color.rgb = CODE_BG
_rev_bdb.line.fill.solid()
_rev_bdb.line.fill.fore_color.rgb = ORANGE
_rev_bdb.line.width = Pt(_spt_code(2))
add_text(s, em(7.15), em(1.87), em(5.10), em(0.40), "BoltDB  —  /mykey", size=12, color=ORANGE, bold=True, align=PP_ALIGN.CENTER)

# Revision rows
_dbox(s, 7.30, 2.36, 4.80, 0.60, "rev 100     \"v1\"", _OLD_BG, GRAY, size=12)
_dbox(s, 7.30, 3.06, 4.80, 0.60, "rev 101     \"v2\"", _OLD_BG, GRAY, size=12)

# Compaction boundary line
_cl = _dline(s, 6.90, 3.78, 12.50, 3.78, YELLOW)
_cl.line.width = Pt(_spt_code(2.5))

# Current revision row — centered between the compaction line and the container bottom
_dbox(s, 7.30, 4.00, 4.80, 0.60, "rev 102     \"v3\"   ★", DARK_GREEN, ON_CODE, size=12)

# Annotations below
add_multiline(s, em(7.10), em(5.00), em(5.20), em(1.50), [
    ("All 3 exist until compacted", YELLOW, True),
    ("yellow line = compact(102) boundary", LIGHT_GRAY, False),
    ("etcdctl defrag  reclaims disk after compact", LIGHT_GRAY, False),
], size=13, line_spacing=1.4)
add_notes(s, """Here's the core concept that surprises nearly everyone the first time.

etcd is not a conventional key-value store. It's an MVCC store — Multi-Version Concurrency Control. Every write increments a global revision counter, and etcd retains every historical version of every key until explicitly compacted.

Writing the same key three times doesn't overwrite the previous values. It creates three entries: revision 100, 101, 102. All three exist simultaneously in BoltDB. You can query any of them. This is what makes catch-up watches work — "give me all changes to this prefix since revision 50" is answered by replaying the history.

But the operational implication is direct: those writes accumulate. The database grows with every write, forever, until you compact it.

In Kubernetes that means hundreds of controllers writing status updates, annotation changes, resource version bumps — every one of those /registry/ keys you saw earlier, updated constantly. All creating revision entries that pile up in BoltDB. Let's see what that did to our lab cluster.""")

# Demo: DB growth
s = std_slide("Watch the DB grow", section_num=2, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(11.5), em(4.5),
"""# Remember: we launched 6,000 writes at the start
# Same key, ~256-byte value, every write = new revision

# Before (fresh cluster):  20 KB

# Now:
$ etcdctl endpoint status --write-out=json | jq '.[] | .Status.dbSize'
2883584   # ~2.8 MB for ONE key!

# Only ONE key exists:
$ etcdctl get /demo/key --count-only
1

# But 6,000 revisions are all retained""", size=13)
add_notes(s, """Remember the write loop we launched at the start? Let's see what it did.

[Run: etcdctl endpoint status --write-out=json | jq '.[] | .Status.dbSize']

Two point eight megabytes. For one key. Five thousand revisions, all retained.

[Run: etcdctl get /demo/key --count-only — shows "1", confirming a single key]

This is MVCC in action. Every write increments a global revision counter. etcd keeps every version until explicitly compacted.

Scale that to production: hundreds of objects reconciled per second, indefinitely. Without compaction, etcd grows until it hits its quota. That quota is 2 GB by default.

We're at 2.8 MB. Our lab quota is 3 MB. What happens if we keep writing?""")


# Real scenario: 2GB limit
s = std_slide("Real scenario: the 2 GB limit", section_num=2, is_demo=True)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(4.7), [
    ("--quota-backend-bytes", ORANGE, True),
    ("Default: 2 GB  |  This demo: 3 MB", GRAY, False),
    ("", WHITE, False),
    ("When the quota is hit:", WHITE, False),
    ("1.  NOSPACE alarm fires", YELLOW, False),
    ("2.  Cluster goes READ-ONLY instantly", RED, True),
    ("3.  All writes rejected", LIGHT_GRAY, False),
    ("4.  Kubernetes stops reconciling", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Recovery:", ORANGE, True),
    ("compact → defrag → alarm disarm", LIGHT_GRAY, False),
], size=17, line_spacing=1.25)
add_code_block(s, em(6.9), em(1.6), em(5.9), em(4.8),
"""# quota: 3 MB — DB currently at ~2.8 MB
# VALUE still set — keep writing...

$ for i in $(seq 6001 8000); do
    etcdctl put /demo/key "${VALUE}-${i}"
  done
# Error: mvcc: database space exceeded

# Alarm is set:
$ etcdctl alarm list
memberID:... alarm:NOSPACE

# All writes now blocked:
$ etcdctl put /demo/key "blocked"
# Error: mvcc: database space exceeded""", size=12)
add_notes(s, """This is not hypothetical. It has brought down production clusters.

We're at 2.8 MB with a 3 MB quota — same failure mode as production, just reachable in seconds instead of weeks. VALUE is still set from the previous demo.

[Continue the for loop from seq 6001 — it will error partway through with "mvcc: database space exceeded"]

That error is what every client sees the moment the quota is hit. Not a graceful degradation — an immediate hard stop on all writes.

[Run: etcdctl alarm list — show NOSPACE]

[Try: etcdctl put /demo/key "blocked" — confirm rejected]

Now let's recover.""")

# Compaction + Defrag
s = std_slide("Compaction ≠ Defragmentation", section_num=2, is_demo=True)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(3.2), [
    ("Compaction", ORANGE, True),
    ("Removes old revisions from the logical DB", LIGHT_GRAY, False),
    ("BUT does not free disk space", RED, True),
    ("", WHITE, False),
    ("Defragmentation", ORANGE, True),
    ("Rewrites the BoltDB file from scratch", LIGHT_GRAY, False),
    ("Frees the actual disk space", GREEN, True),
    ("", WHITE, False),
    ("Prevention:", ORANGE, True),
    ("--auto-compaction-mode=periodic", GREEN, False),
    ("--auto-compaction-retention=5m", GREEN, False),
], size=17, line_spacing=1.2)
add_code_block(s, em(7), em(1.6), em(5.5), em(4.7),
"""# 1. Compact up to current revision
$ REV=$(etcdctl endpoint status \\
  --write-out=json | \\
  jq '.[0].Status.header.revision')
$ etcdctl compact $REV

# DB size: still ~3 MB!

# 2. Defrag (reclaims disk)
$ etcdctl defrag

# DB size: ~20 KB ✓

# 3. Disarm the NOSPACE alarm
$ etcdctl alarm disarm
# Writes enabled again ✓""", size=13)
add_notes(s, """Two operations. Both required. Many people run the first and think they're done.

Compaction tells etcd "forget everything before this revision." The logical history is gone. But BoltDB marks those pages as free space — available for reuse — without shrinking the file. The OS still sees the same file size.

Defragmentation rewrites the BoltDB file from scratch, containing only live data. That's when disk is actually reclaimed.

[Run: REV=$(etcdctl endpoint status ...) && etcdctl compact $REV]
[Check size — still ~3 MB]
[Run: etcdctl defrag]
[Check size — ~20 KB]
[Run: etcdctl alarm disarm]
[Try a write — confirm it works again]

Three megabytes down to 20 kilobytes, and writes are back.

For production: --auto-compaction-mode=periodic --auto-compaction-retention=5m handles compaction automatically. Then schedule periodic defrag — weekly is usually enough — and monitor the gap between dbSize and dbSizeInUse in endpoint status.

We fixed the symptom. But who handles this in production?""")

# How K8s handles compaction and defrag (immediate payoff)
s = std_slide("Compaction and defrag in K8s", section_num=2, is_k8s=True)
add_multiline(s, em(0.8), em(1.6), em(11.5), em(4.7), [
    ("Compaction: automatic  ✓", GREEN, True),
    ("kube-apiserver calls compact() every 5 min", LIGHT_GRAY, False),
    ("Flag: --etcd-compaction-interval", GREEN, False),
    ("", WHITE, False),
    ("Defragmentation: NOT automatic  ✕", RED, True),
    ("Nobody does it for you.", LIGHT_GRAY, False),
    ("Automate it: github.com/ahrtr/etcd-defrag", ORANGE, False),
    ("", WHITE, False),
    ("Safe defrag order: followers first, leader last", YELLOW, False),
], size=18, line_spacing=1.25)
add_notes(s, """Immediate Kubernetes payoff for what we just learned.

Compaction: kube-apiserver handles it. --etcd-compaction-interval defaults to 5 minutes. You don't need to configure etcd-side auto-compaction separately.

Defragmentation: your responsibility. No managed provider guarantees it — check your SLA. The etcd-defrag project by ahrtr adds pre-flight health checks.

Safe order: followers first, leader last. Defragging the leader may trigger a re-election if it exceeds the election timeout.

Now — why did the database grow so fast in the first place? The answer is in how etcd writes to disk.""")

# ═══════════════════════════════════════════════════════
#  SECTION 3 — Write Amplification
# ═══════════════════════════════════════════════════════
s = section_slide("Write Amplification and Performance", 3, "Where latency hides")
add_notes(s, """Section 3: Write Amplification and Performance.

We fixed the quota alarm, but the real question is: why does etcd write so much to disk in the first place? The answer involves fsyncs, write amplification, and the direct link between your disk and your cluster's throughput ceiling.""")

# Write path
s = std_slide("The write path", section_num=3)
add_multiline(s, em(0.8), em(1.6), em(11), em(1.5), [
    ("Client → Leader → WAL fsync → Replica → BoltDB commit", ORANGE, True),
], size=20, line_spacing=1.2)
# ── Diagram: Full write path (full width) ──
# CLIENT
_dbox(s, 0.90, 3.70, 1.60, 0.75, "CLIENT", BLUE_BOX, ON_DARK, size=12, bold=True)

# ① arrow: client → leader
_dline(s, 2.50, 4.075, 3.15, 4.075, ORANGE)
add_text(s, em(2.51), em(3.70), em(0.55), em(0.35), "①", size=11, color=ORANGE, bold=True)

# Leader outline (drawn first)
_wp_ldr = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, em(3.15), em(2.65), em(4.60), em(3.40))
_wp_ldr.fill.solid()
_wp_ldr.fill.fore_color.rgb = RGBColor(0x0D, 0x16, 0x28)
_wp_ldr.line.fill.solid()
_wp_ldr.line.fill.fore_color.rgb = ORANGE
_wp_ldr.line.width = Pt(_spt_code(2))
add_text(s, em(3.25), em(2.72), em(4.40), em(0.40), "LEADER", size=13, color=ORANGE, bold=True, align=PP_ALIGN.CENTER)

# WAL sub-box
_dbox(s, 3.40, 3.20, 4.10, 0.65, "② WAL  —  fdatasync", DARK_ORANGE, ON_DARK, size=12)

# Raft zone labels (inside leader, middle)
add_text(s, em(3.45), em(4.02), em(3.80), em(0.40), "③  Raft   →", size=13, color=YELLOW, bold=True)
add_text(s, em(3.45), em(4.50), em(3.80), em(0.40), "④  ← majority ack", size=12, color=GRAY)

# BoltDB sub-box
_dbox(s, 3.40, 5.02, 4.10, 0.65, "⑤ BoltDB  —  commit", DARK_GREEN, ON_CODE, size=12)

# FOLLOWERS
_dbox(s, 9.00, 3.20, 2.90, 0.72, "FOLLOWER A", BLUE_BOX, ON_DARK, size=12, bold=True)
_dbox(s, 9.00, 5.02, 2.90, 0.72, "FOLLOWER B", BLUE_BOX, ON_DARK, size=12, bold=True)

# ③ Raft arrows: leader right → followers
_dline(s, 7.75, 4.075, 9.00, 3.56, YELLOW)
_dline(s, 7.75, 4.075, 9.00, 5.38, YELLOW)

# Bottom insight
add_multiline(s, em(0.80), em(6.25), em(11.50), em(0.55), [
    ("Hot path: 1 WAL fdatasync per write  ·  BoltDB commits in batches (~100ms)  —  WAL latency IS your write latency", YELLOW, True),
], size=13, line_spacing=1.2)
add_notes(s, """Let's trace a single write, step by step.

The client sends the request to the leader. If it hits a follower, the follower proxies it.

The leader appends the entry to the WAL and calls fdatasync. Blocking. It waits for the OS to confirm the data is on disk — not in the page cache, not in a buffer.

While waiting, the leader sends the same entry to all followers in parallel.

Once a majority have written the entry to their own WALs and acknowledged, the entry is committed.

The committed entry is applied to BoltDB. But BoltDB does NOT fsync per write — it uses Copy-on-Write and batches commits on a configurable interval (--backend-batch-interval, default ~100ms). When the batch commits, BoltDB spills dirty nodes to new pages (COW), fdatasyncs them, then writes the meta page to the inactive slot and fsyncs. This is what backend_commit_duration_seconds tracks.

So per individual write, the hot path is 1 fsync: the WAL fdatasync. The BoltDB fsyncs are amortized across the batch. This is why wal_fsync_duration_seconds is THE metric to watch.

If your P99 WAL fsync is 50ms, your P99 write latency is at least 50ms. If it stretches to 500ms, the leader misses its heartbeat window and followers call an election.""")

# Benchmark
s = std_slide("Benchmark and disk health", section_num=3, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(5.8), em(4.2),
"""# 1. Purpose-built WAL fsync benchmark
$ docker run \\
    --volume /var/lib/etcd:/var/lib/etcd:Z \\
    quay.io/openshift-scale/etcd-perf

# 2. etcd's built-in perf check
$ etcdctl check perf --load="s"
PASS: Throughput is 150 writes/s

# 3. Quick fsync probe (run anywhere)
$ time etcdctl put /test "probe"
real    0m0.008s   # < 10ms = healthy""", size=11)
add_multiline(s, em(6.8), em(1.6), em(5.8), em(1.0), [
    ("p99 WAL fsync target: < 10ms", ORANGE, True),
    ("Sweet spot: < 1ms (NVMe, DRBD, Ceph RBD)", GREEN, False),
], size=16, line_spacing=1.3)
add_multiline(s, em(6.8), em(2.4), em(5.8), em(2.3), [
    ("Storage backend       p99 fsync", ORANGE, True),
    ("DRBD / LINSTOR         ~0.5 ms", GREEN, False),
    ("Ceph RBD               ~0.6 ms", GREEN, False),
    ("Local NVMe          0.1 –  1 ms", GREEN, False),
    ("GCP PD SSD          0.5 –  1 ms", GREEN, False),
    ("EBS gp3               1 –  9 ms", YELLOW, False),
    ("Longhorn              2 – 10 ms", YELLOW, False),
    ("GlusterFS/NFS/Lustre      FAIL", RED, False),
], size=15, line_spacing=1.2, font_name="Cascadia Code")
add_text(s, em(0.8), em(6.0), em(5.8), em(0.3),
         "kubedo.com/fsync-latency-etcd-benchmark", size=12, color=GRAY)
add_multiline(s, em(6.8), em(5.2), em(5.8), em(1.2), [
    ("Never run etcd on:", RED, True),
    ("▸ MicroSD cards (etcd docs warn explicitly)", LIGHT_GRAY, False),
    ("▸ EBS gp2 (burst credits drain → fsync spikes)", LIGHT_GRAY, False),
    ("▸ HDD with less than 10,000 RPM", LIGHT_GRAY, False),
], size=14, line_spacing=1.2)
add_notes(s, """Two benchmark tools:

1. etcd-perf (docker run quay.io/openshift-scale/etcd-perf) — purpose-built to test WAL fsync latency. Runs actual fdatasync calls against the storage device. This is the honest benchmark — many marketing numbers use throughput tests that don't exercise fsync.

2. etcdctl check perf — measures end-to-end write throughput and tail latency on a live cluster.

The etcd-perf results across 240 VMs (kubedo.com) show the reality of storage backends for etcd:
- DRBD/LINSTOR: ~515μs p99 — near-native, excellent
- Ceph RBD: ~618μs p99 — consistent, solid
- Mayastor: ~561μs p99 — container-native, competitive
- Longhorn: ~2.3ms p99 — borderline, latency spikes under load
- GlusterFS: ~4.9ms p99 — fails etcd thresholds
- Lustre: ~1.7ms p99 — optimized for HPC, not small sync writes

Critical: disable write cache when benchmarking. Marketing numbers with write cache on mask real fsync costs.

The practical sweet spot is sub-1ms p99 fsync. The hard ceiling is 10ms — above that, the leader is at risk of missing heartbeats.

Quick habit: `time etcdctl put /test probe` on any live cluster. Under 10ms = healthy. Over 100ms = investigate immediately.

EBS gp2 is the most common trap: performs fine until burst credits drain, then fsync spikes silently.

Disk isn't the only hidden performance tax. There's another one that catches people by surprise.""")

# Auth and RBAC
s = std_slide("Auth and RBAC: the hidden latency tax", section_num=3)
add_multiline(s, em(0.8), em(1.6), em(11.5), em(3.2), [
    ("etcd has built-in RBAC: users, roles, key-prefix permissions", LIGHT_GRAY, False),
    ("Two auth methods: password (bcrypt) or TLS client cert", LIGHT_GRAY, False),
    ("Two token types: simple (server-validated) or jwt (stateless)", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("The performance trap:", RED, True),
    ("▸ bcrypt: ~100 ms per hash — every token renewal", LIGHT_GRAY, False),
    ("▸ simple tokens: re-auth on every TTL expiry", RED, False),
    ("▸ jwt tokens: no etcd lookup → always prefer jwt", GREEN, False),
    ("▸ simple tokens can reduce throughput by 30–50%", YELLOW, True),
], size=16, line_spacing=1.2)
# Kubernetes callout box
_ab = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, em(0.8), em(5.3), em(11.5), em(1.2))
_ab.fill.solid()
_ab.fill.fore_color.rgb = BLUE_BOX
_ab.line.fill.solid()
_ab.line.fill.fore_color.rgb = ORANGE
_ab.line.width = Pt(_spt_code(1.5))
add_multiline(s, em(1.0), em(5.4), em(11.1), em(1.0), [
    ("Kubernetes does not enable etcd auth.", ORANGE, True),
    ("kube-apiserver connects via TLS client cert. Enabling auth adds latency for no gain.", LIGHT_GRAY, False),
    ("Shared etcd? Use jwt tokens + cert-based auth.", GREEN, False),
], size=14, line_spacing=1.1)
add_notes(s, """etcd has its own RBAC system, completely separate from Kubernetes RBAC.

The performance impact is what matters here. Password auth uses bcrypt — intentionally slow, ~100ms per hash. With simple tokens, every TTL expiry triggers a re-auth that hits etcd. Under load, this becomes a write bottleneck. jwt tokens are stateless: sign once, validate locally. Always use jwt in production.

Kubernetes does not enable etcd auth. The kube-apiserver authenticates users via its own auth stack and connects to etcd using a TLS client certificate as a privileged client. Enabling etcd auth on a Kubernetes cluster adds overhead to every request with no security improvement.

Where etcd auth is useful: shared etcd clusters serving multiple applications, where you need to isolate which app can write to which key prefix. In that case, use jwt tokens and certificate-based auth.

We've seen how disk latency threatens the leader. Now — what happens when the leader actually goes down?""")

# ═══════════════════════════════════════════════════════
#  SECTION 4 — Leader election and quorum
# ═══════════════════════════════════════════════════════
s = section_slide("Leader Election and Quorum", 4, "When the cluster \"freezes\"")
add_notes(s, """Section 4: Leader Election and Quorum.

We've seen what happens when the leader slows down. Now let's talk about what happens when nodes disappear entirely — and the math that determines whether your cluster survives it.""")

# Quorum
s = std_slide("Quorum: the math of fault tolerance", section_num=4)
add_multiline(s, em(0.8), em(1.6), em(5.5), em(1.0), [
    ("Quorum = ⌊n/2⌋ + 1", ORANGE, True),
    ("⌊ ⌋ = floor (round down)", GRAY, False),
], size=18, line_spacing=1.2)
# Table — three explicit columns
add_multiline(s, em(0.8), em(2.7), em(1.6), em(2.8), [
    ("Nodes", WHITE, True),
    ("2", RED, False),
    ("3", GREEN, False),
    ("4", YELLOW, False),
    ("5", GREEN, False),
], size=17, line_spacing=1.25)
add_multiline(s, em(2.5), em(2.7), em(1.6), em(2.8), [
    ("Quorum", WHITE, True),
    ("2", RED, False),
    ("2", GREEN, False),
    ("3", YELLOW, False),
    ("3", GREEN, False),
], size=17, line_spacing=1.25)
add_multiline(s, em(4.1), em(2.7), em(2.2), em(2.8), [
    ("Fault tolerance", WHITE, True),
    ("0", RED, False),
    ("1  ← sweet spot", GREEN, False),
    ("1  ← same as 3!", YELLOW, False),
    ("2", GREEN, False),
], size=17, line_spacing=1.25)
add_multiline(s, em(0.8), em(5.4), em(5.5), em(1.4), [
    ("Why not 4 or 6 nodes?", YELLOW, True),
    ("Same tolerance as 3 and 5,", LIGHT_GRAY, False),
    ("but more replication overhead", LIGHT_GRAY, False),
], size=16, line_spacing=1.2)
# ── Diagram: 3 nodes with quorum (right column, triangle layout) ──
# Connections first (so node boxes render on top)
_dline(s, 9.75, 3.10, 8.15, 4.30, GRAY)   # etcd1 → etcd2
_dline(s, 9.75, 3.10, 11.35, 4.30, GRAY)  # etcd1 → etcd3
_dline(s, 9.05, 4.60, 10.45, 4.60, GRAY)  # etcd2 — etcd3

# Leader node (top of triangle)
add_text(s, em(8.80), em(2.10), em(1.90), em(0.35), "LEADER", size=10, color=ORANGE, bold=True, align=PP_ALIGN.CENTER)
_dbox(s, 8.85, 2.50, 1.80, 0.60, "etcd1", ORANGE, ON_DARK, size=13, bold=True)

# Follower nodes (bottom-left and bottom-right)
_dbox(s, 7.25, 4.30, 1.80, 0.60, "etcd2", BLUE_BOX, ON_DARK, size=13, bold=True)
_dbox(s, 10.45, 4.30, 1.80, 0.60, "etcd3", BLUE_BOX, ON_DARK, size=13, bold=True)

# Scenario annotations
add_multiline(s, em(7.10), em(5.15), em(5.30), em(1.50), [
    ("1 node down:", YELLOW, True),
    ("2 / 3 alive  ->  quorum  *  writes continue", GREEN, False),
    ("", WHITE, False),
    ("2 nodes down:", RED, True),
    ("1 / 3 alive  ->  no quorum  *  writes blocked", RED, False),
], size=14, line_spacing=1.3)
add_notes(s, """Quorum is the minimum number of nodes that must agree before etcd commits a write. Floor of n/2, plus 1.

Three nodes, quorum is 2. Lose one, you still have 2 out of 3 — quorum maintained. Writes continue. The cluster self-heals.

Five nodes, quorum is 3. Lose two, still operational.

The classic question: why not 4 nodes? With 4 nodes, quorum is still 3 — you can only tolerate losing 1. Same fault tolerance as a 3-node cluster, but you're paying to replicate to an extra node. Even numbers never give you better fault tolerance for the same quorum threshold.

Three nodes is right for most production deployments. It handles the most common failure — one node down: planned maintenance, rolling upgrade, bad disk, AZ outage — with minimal overhead.

Five nodes makes sense only if you genuinely need to survive two simultaneous failures, for example across three availability zones.

Now — what happens when the network splits?""")

# Network partition and split-brain
s = std_slide("Network partition and split-brain", section_num=4)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(5.2), [
    ("Split-brain:", RED, True),
    ("Two halves both accept writes → data diverges", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Why Raft prevents it:", GREEN, True),
    ("A leader needs a majority to be elected", LIGHT_GRAY, False),
    ("AND a majority to commit any write.", LIGHT_GRAY, False),
    ("You can't have two majorities at once.", WHITE, True),
    ("", WHITE, False),
    ("3 nodes, split 2 vs 1:", ORANGE, True),
    ("Side with 2 → quorum, elects leader, works", GREEN, False),
    ("Side with 1 → no quorum, stalls", RED, False),
    ("", WHITE, False),
    ("5 nodes, split 3 vs 2:", ORANGE, True),
    ("Side with 3 → quorum, elects leader, works", GREEN, False),
    ("Side with 2 → can't elect, can't commit, stalls", RED, False),
], size=15, line_spacing=1.15)
# Right: diagram — 5 nodes, 3-2 partition
# Majority side (3 nodes)
_dbox(s, 7.40, 1.80, 1.50, 0.55, "etcd2", GREEN, ON_DARK, size=12, bold=True)
_dbox(s, 7.40, 2.60, 1.50, 0.55, "etcd3", GREEN, ON_DARK, size=12, bold=True)
_dbox(s, 7.40, 3.40, 1.50, 0.55, "etcd4", GREEN, ON_DARK, size=12, bold=True)
add_text(s, em(7.20), em(4.10), em(1.90), em(0.35), "NEW LEADER", size=10, color=GREEN, bold=True, align=PP_ALIGN.CENTER)
add_text(s, em(7.20), em(4.45), em(1.90), em(0.35), "✓ quorum 3/5", size=11, color=GREEN, align=PP_ALIGN.CENTER)
# Partition line
_pl = _dline(s, 9.70, 1.50, 9.70, 4.80, RED)
_pl.line.width = Pt(_spt_code(3))
add_text(s, em(8.90), em(4.85), em(1.60), em(0.30), "PARTITION", size=9, color=RED, bold=True, align=PP_ALIGN.CENTER)
# Minority side (2 nodes)
_dbox(s, 10.50, 2.20, 1.50, 0.55, "etcd1", RGBColor(0x40, 0x20, 0x20), RED, size=12, bold=True)
add_text(s, em(10.30), em(2.85), em(1.90), em(0.30), "OLD LEADER", size=9, color=RED, bold=True, align=PP_ALIGN.CENTER)
_dbox(s, 10.50, 3.40, 1.50, 0.55, "etcd5", RGBColor(0x40, 0x20, 0x20), RED, size=12, bold=True)
add_text(s, em(10.30), em(4.10), em(1.90), em(0.35), "✕ no quorum", size=11, color=RED, align=PP_ALIGN.CENTER)
add_text(s, em(10.30), em(4.45), em(1.90), em(0.35), "can't elect or commit", size=10, color=GRAY, align=PP_ALIGN.CENTER)
# Bottom: what happens when healed
add_multiline(s, em(7.20), em(5.30), em(5.8), em(1.3), [
    ("When partition heals:", ORANGE, True),
    ("Old leader discovers higher term → steps down", LIGHT_GRAY, False),
    ("Catches up via Raft log. Uncommitted entries discarded.", GRAY, False),
], size=13, line_spacing=1.2)
add_notes(s, """Split-brain is the worst failure mode in distributed systems. Two halves of a cluster both accept writes, data diverges, and you can't merge it back.

Raft makes split-brain mathematically impossible. A leader needs a majority to be elected AND a majority to commit any write. You cannot have two disjoint majorities — that's arithmetic.

With 3 nodes, a partition always creates a 2-vs-1 split. The side with 2 has quorum, elects a leader, keeps working. The isolated node stalls.

With 5 nodes, a 3-vs-2 split is the interesting case. The side with 3 has quorum — it elects a new leader and keeps serving reads and writes. The side with 2 cannot elect a leader (needs 3 votes) and cannot commit writes (needs 3 acks). Even if the old leader is on the 2-node side, it can't do anything useful. Clients on that side get timeouts.

The subtle part: the old leader doesn't step down instantly. Until the election timeout fires, it still thinks it's the leader. But it can't commit — writes queue up and time out. With linearizable reads (the default), reads also fail because the leader can't confirm it's still current. Serializable reads can return stale data.

When the partition heals: the old leader discovers a higher Raft term from the new leader, steps down to follower, and catches up via Raft log. Any uncommitted entries are silently discarded — they were never committed, so no data was lost.

This is why odd-number clusters matter: in a 4-node cluster, a 2-vs-2 split means NO side has quorum, and the entire cluster stalls. With odd numbers, one side always wins.

Let's now see node failures in action on our lab cluster.""")

# Demo: kill a node
s = std_slide("Losing nodes: one, then two", section_num=4, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(5.5), em(4.7),
"""# Phase 1: lose one node
$ etcdctl endpoint health    # 3 healthy
$ docker stop etcd1          # kill the leader

$ etcdctl endpoint status --write-out=table
# → New leader, raft term incremented
$ etcdctl put /test "still working"
# OK — quorum is 2/3, writes work ✓

# Phase 2: lose a second node
$ docker stop etcd2

$ etcdctl put /test "hello"
# Error: request timed out

# Restore
$ docker start etcd1 etcd2""", size=12)
add_multiline(s, em(6.7), em(1.6), em(6.0), em(3.5), [
    ("1 node down (2/3 alive):", GREEN, True),
    ("▸ Election in ~1s, writes resume", LIGHT_GRAY, False),
    ("▸ Clients see a brief blip (~500ms)", GRAY, False),
    ("2 nodes down (1/3 alive):", RED, True),
    ("▸ No quorum → no writes, no linearizable reads", LIGHT_GRAY, False),
    ("▸ Cluster is alive but frozen", LIGHT_GRAY, False),
    ("▸ All watchers stop receiving events", LIGHT_GRAY, False),
], size=16, line_spacing=1.25)
add_multiline(s, em(6.7), em(4.3), em(6.0), em(1.5), [
    ("Serializable reads still work", YELLOW, True),
    ("(local state, possibly stale)", GRAY, False),
    ("Kubernetes always uses linearizable.", GRAY, False),
], size=15, line_spacing=1.2)
add_notes(s, """Two phases, one demo.

Phase 1: kill the leader.

[Run: etcdctl endpoint health — confirm all 3 healthy]
[Run: docker stop etcd1]
[Run: etcdctl endpoint status --write-out=table]

Within about one second, one of the remaining nodes calls an election, gets a vote from the other, and becomes the new leader. The Raft term increments by 1.

[Run: etcdctl put /test "still working"]

Writes work. Two out of three nodes is enough for quorum. This is Raft working exactly as designed.

Phase 2: cross the quorum threshold.

[Run: docker stop etcd2]

One surviving node. No quorum.

[Run: etcdctl put /test "hello" — timeout]

The surviving node is running but cannot reach a majority, so it refuses to commit. It doesn't know if the other two crashed or if it's partitioned. By refusing writes, it prevents diverging state. Correct behavior, not a bug.

One nuance: linearizable reads (the default) also fail — they route through the leader. Serializable reads answer from local state, so they still work but may be stale. Kubernetes always uses linearizable.

[Run: docker start etcd1 etcd2]

Quorum restored. Writes resume immediately.""")

# Demo: node can't reconcile
s = std_slide("When a restarted node can't reconcile", section_num=4, is_demo=True)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(2.8), [
    ("Data intact  (docker stop / start)", GREEN, True),
    ("", WHITE, False),
    ("Node catches up automatically:", LIGHT_GRAY, False),
    ("▸ Short outage: leader replays missing log entries", LIGHT_GRAY, False),
    ("▸ Long outage (log compacted): leader sends", LIGHT_GRAY, False),
    ("  a full snapshot instead", LIGHT_GRAY, False),
    ("▸ Either way: no operator action needed", GREEN, False),
], size=16, line_spacing=1.3)
add_multiline(s, em(0.8), em(4.8), em(5.8), em(1.5), [
    ("Data directory wiped or corrupted", RED, True),
    ("Does NOT self-heal:", LIGHT_GRAY, False),
    ("▸ No Raft state — can't prove identity", LIGHT_GRAY, False),
    ("▸ Cluster waits for it — writes may hang", LIGHT_GRAY, False),
], size=15, line_spacing=1.2)
add_code_block(s, em(6.9), em(1.6), em(6.0), em(4.7),
"""# 1. Wipe etcd2's data dir
$ docker compose rm -sv etcd2
$ docker compose up -d etcd2

# member list shows config, not process health
# broken node still shows as "started"
$ etcdctl --endpoints=http://localhost:2379 \\
    member list
# abc123, started, etcd2, ...

# 2. Remove the ghost member
$ etcdctl member remove abc123

# 3. Re-add as a fresh member
$ etcdctl member add etcd2 \\
    --peer-urls=http://etcd2:2380

# 4. Restart (--initial-cluster-state=existing)
$ docker compose up -d etcd2""", size=12)
add_notes(s, """In our previous demos, nodes kept their data directories. That's the easy case — Raft replays missing entries, or if too much has been compacted, the leader sends a full snapshot. Fully automatic, no operator action needed.

The harder case: the data directory is gone. docker compose down -v, a failed disk, an accidental rm -rf. The node comes back with an empty directory — it doesn't know its own member ID, it can't prove its identity to the cluster.

From the cluster's perspective, this is an existing member that's not responding — not a new node trying to join. The cluster keeps waiting for it. If it was a quorum member, writes hang.

Important: etcdctl member list shows cluster membership configuration, not process health. A stopped or broken node still appears as "started" — that field means "this member was started at some point and has a known data directory", not "the process is running right now". To check actual health, use etcdctl endpoint health.

The "unstarted" status only appears after a member remove + member add cycle — meaning the cluster knows about the member but it has never been started in that registration.

The fix: treat it as a new member. Remove the dead member with etcdctl member remove — the cluster immediately adjusts quorum to the remaining nodes. Re-add with etcdctl member add, which generates a fresh member ID. Restart with --initial-cluster-state=existing, not "new" — "new" would try to bootstrap a conflicting cluster and get rejected. "existing" means "join the running cluster."

The node syncs from a snapshot and rejoins.

One expansion note: when adding new nodes — going from 3 to 5, for example — always add them as learners first with --learner. Learners receive the Raft log but don't count toward quorum, so the cluster stays safe while they catch up. Promote once in sync.""")

# ═══════════════════════════════════════════════════════
#  SECTION 5 — Operations
# ═══════════════════════════════════════════════════════
s = section_slide("Running etcd in Production", 5, "Backup, tuning, monitoring")
add_notes(s, """Section 5: Running etcd in production.

Everything you need to keep etcd healthy: backups, tuning, upgrades, metrics, and emergency procedures. The question is not whether you'll ever need to restore etcd — it's whether you'll have a valid, tested snapshot when that moment comes.""")

# Snapshot save/restore + automation
s = std_slide("Snapshot: backup and restore", section_num=5, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(11.5), em(4.7),
"""# 1. BACKUP
$ etcdctl --endpoints=http://localhost:2379 \\
    snapshot save etcd-snap.db
Snapshot saved at etcd-snap.db

$ etcdutl snapshot status \\
    etcd-snap.db --write-out=table
# hash, revision, total keys, total size

# 2. SIMULATE DISASTER
$ docker compose down -v   # wipe all data

# 3. RESTORE
$ etcdutl snapshot restore etcd-snap.db \\
    --data-dir=./etcd1-data

# ⚠️  WARNING:
# - New cluster ID generated
# - All members must be restored
#   from the same snapshot""", size=12)
add_notes(s, """A snapshot is a consistent point-in-time copy of the entire etcd database. One command.

[Run: etcdctl --endpoints=http://localhost:2379 snapshot save etcd-snap.db]
[Run: etcdutl snapshot status --write-out=table]

Hash for integrity verification, revision at backup time, total keys, file size. These numbers tell you whether the snapshot is complete before you ever need to restore from it.

Now let's simulate a complete disaster.

[Run: docker compose down -v — destroys all data volumes]

Everything gone. Let's restore.

[Run: etcdutl snapshot restore etcd-snap.db --data-dir=./etcd1-data]

Three things to know about restore. First: a new cluster ID is generated — the restored cluster is a new cluster from etcd's perspective. Second: every member must be restored from the same snapshot — you cannot mix a restored member with a live one. Third: any writes after the snapshot point are permanently lost.

Your recovery point objective is directly tied to backup frequency. The cronjob on the right gives 30-minute intervals and 7 days of history.

The hardest part, and the part most teams skip, is testing the restore. A backup you've never restored from is not a backup — it's a file. Automate restore verification, at minimum monthly, ideally in CI.""")

# Rolling upgrades
s = std_slide("Rolling upgrades: safe procedure", section_num=5)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(5.0), [
    ("Golden rules:", ORANGE, True),
    ("", WHITE, False),
    ("1.  Snapshot before you start", RED, True),
    ("2.  One member at a time", LIGHT_GRAY, False),
    ("3.  Never skip minor versions", YELLOW, False),
    ("    3.4 → 3.5 → 3.6  (not 3.4 → 3.6)", GRAY, False),
    ("4.  Upgrade followers first, leader last", LIGHT_GRAY, False),
    ("5.  Health-check between each step", LIGHT_GRAY, False),
], size=18, line_spacing=1.35)
add_code_block(s, em(7.0), em(1.6), em(5.5), em(5.0),
"""# Per-member procedure:

# 1. Snapshot
$ etcdctl --endpoints=http://localhost:2379 \\
    snapshot save pre-upgrade.db

# 2. Health check
$ etcdctl endpoint health --cluster

# 3. Transfer leadership (leader only)
$ etcdctl move-leader <follower-id>
# ↑ picks when the ~1s write blip happens

# 4. Restart the member
$ systemctl restart etcd

# Repeat from 2 for each member""", size=12)
add_notes(s, """Rolling upgrades are routine, but a mistake here means the control plane is down.

Two rules that aren't obvious. Never skip minor versions — on-disk format changes happen between them. Jumping from 3.4 directly to 3.6 risks a data format incompatibility that the upgrade guide explicitly warns against.

Upgrade followers first, leader last. The only real downtime moment is the leader election that happens when you take down the current leader. If followers are upgraded first, you've already validated the new binary works on those nodes. etcdctl move-leader lets you choose exactly when that election happens — hand off to an already-upgraded follower, then take down the old leader. One second of disruption, at a moment you control.

One node at a time. Health check between each step. Never proceed if the cluster isn't fully healthy.

Ten minutes of careful work. One brief write blip at the very end. The full procedure with exact commands is at etcd.io/docs — no need to memorize the steps, just know the rules.""")

# Metrics + checklist (merged)
s = std_slide("Metrics & emergency checklist", section_num=5)

add_text(s, em(0.8), em(1.6), em(5.8), em(0.40), "Alert on these:", size=16, color=ORANGE, bold=True)
critical = [
    ("etcd_server_has_leader", "= 0  →  no leader, writes failing", RED),
    ("etcd_disk_wal_fsync_duration_seconds", "p99 > 10ms  →  disk problem, leader at risk", YELLOW),
    ("etcd_server_leader_changes_seen_total", "rising rate  →  instability (disk or network)", YELLOW),
    ("etcd_server_proposals_failed_total", "> 0  →  can't reach quorum", RED),
]
y = em(2.05)
for metric, desc, color in critical:
    add_text(s, em(0.8), y, em(5.8), em(0.42), metric, size=15, color=GREEN, font_name="Cascadia Code")
    add_text(s, em(1.2), y + em(0.42), em(5.4), em(0.38), desc, size=14, color=color)
    y += em(0.92)

add_text(s, em(7.0), em(1.6), em(5.8), em(0.40), "Emergency checklist:", size=16, color=ORANGE, bold=True)
add_multiline(s, em(7.0), em(2.05), em(5.8), em(4.6), [
    ("1.  etcdctl endpoint health --cluster", LIGHT_GRAY, False),
    ("    Are all nodes reachable?", GRAY, False),
    ("2.  etcdctl endpoint status --write-out=table", LIGHT_GRAY, False),
    ("    Leader? db size? index diverging?", GRAY, False),
    ("3.  etcdctl alarm list", LIGHT_GRAY, False),
    ("    NOSPACE? → compact + defrag + disarm", GRAY, False),
    ("4.  etcdctl endpoint hashkv", LIGHT_GRAY, False),
    ("    Hashes differ? → node diverged", GRAY, False),
    ("5.  p99 WAL fsync latency high?", LIGHT_GRAY, False),
    ("6.  Restore from snapshot  ← last resort", RED, True),
], size=14, line_spacing=1.2)

add_multiline(s, em(0.8), em(6.4), em(11.5), em(0.40), [
    ("kube-prometheus-stack ships etcd alerts out of the box  ·  github.com/prometheus-community/helm-charts", GRAY, False),
], size=13, line_spacing=1.2)
add_notes(s, """Four metrics that should have alerts before anything else.

etcd_server_has_leader at zero means no leader — every write is failing. Alert with no grace period.

etcd_disk_wal_fsync_duration_seconds p99 above 10ms means the leader is at risk of missing its heartbeat window. Alert before it causes elections, not after.

etcd_server_leader_changes_seen_total should be a flat line. A rising rate means instability — almost always disk or network.

etcd_server_proposals_failed_total above zero means the cluster can't reach quorum.

The checklist is the order I work through when something feels wrong. Health first — know which nodes are reachable. Status next — identify the leader, spot db size anomalies or index divergence. Alarm list — check for NOSPACE (quota hit, cluster goes read-only; clear it with etcdctl alarm disarm after compact and defrag). hashkv — after a partition, verify all nodes agree on data. Then latency. Restore only as a last resort.

Each step narrows the problem space. Usually you find it at step 2 or 3.

If you're on kube-prometheus-stack, etcd alert rules are included — just make sure the etcd endpoints are scraped.""")

# Tuning etcd for slow disks and networks
s = std_slide("Tuning etcd for slow disks and networks", section_num=5)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(5.2), [
    ("Slow disk?", ORANGE, True),
    ("", WHITE, False),
    ("--heartbeat-interval", GREEN, False),
    ("  Default: 100ms. Increase to 250-500ms", LIGHT_GRAY, False),
    ("  if p99 WAL fsync > 10ms", GRAY, False),
    ("", WHITE, False),
    ("--election-timeout", GREEN, False),
    ("  Default: 1000ms. Set to 5-10× heartbeat", LIGHT_GRAY, False),
    ("  Rule: election-timeout > round-trip + fsync", GRAY, False),
    ("", WHITE, False),
    ("--snapshot-count", GREEN, False),
    ("  Default: 10,000. Lower = more frequent snapshots", LIGHT_GRAY, False),
    ("  = faster catch-up, but more disk I/O", GRAY, False),
    ("", WHITE, False),
    ("--backend-batch-interval", GREEN, False),
    ("  Default: 100ms. BoltDB batches commits", LIGHT_GRAY, False),
    ("  Lower = less latency, more fsyncs", GRAY, False),
], size=15, line_spacing=1.1)
add_multiline(s, em(7.0), em(1.6), em(5.8), em(5.2), [
    ("Slow / unreliable network?", ORANGE, True),
    ("", WHITE, False),
    ("Same heartbeat + election tuning applies:", LIGHT_GRAY, False),
    ("high RTT between peers ≈ slow disk from", LIGHT_GRAY, False),
    ("Raft's perspective", GRAY, False),
    ("", WHITE, False),
    ("--max-request-bytes", GREEN, False),
    ("  Default: 1.5 MB. Cap per-request size", LIGHT_GRAY, False),
    ("  to avoid large values blocking replication", GRAY, False),
    ("", WHITE, False),
    ("Golden rule:", YELLOW, True),
    ("Measure first, tune second.", YELLOW, False),
    ("", WHITE, False),
    ("1. Check p99 WAL fsync (disk)", LIGHT_GRAY, False),
    ("2. Check peer round-trip time (network)", LIGHT_GRAY, False),
    ("3. Set heartbeat > worst-case latency", LIGHT_GRAY, False),
    ("4. Set election-timeout = 10× heartbeat", LIGHT_GRAY, False),
], size=15, line_spacing=1.1)
add_notes(s, """The default tuning works for local NVMe and low-latency networks. When it doesn't, these are the knobs.

Heartbeat interval: how often the leader pings followers. Default 100ms. If your WAL fsync p99 is 15ms and peer RTT is 5ms, the leader spends 20ms per heartbeat just on I/O. At 100ms interval, that's 20% of the budget. Increase to 250-500ms to give the leader breathing room.

Election timeout: how long a follower waits before calling an election. Must be greater than heartbeat interval + worst-case round-trip + worst-case fsync. Default 1000ms. The etcd documentation recommends 10× the heartbeat. On slow networks (cross-region), 2500-5000ms is common.

The danger of tuning too aggressively: large election timeouts mean slower failure detection. A crashed leader won't be replaced for 5 seconds instead of 1. This is a trade-off, not a free improvement.

Snapshot count: how many Raft log entries to accumulate before triggering a snapshot. Lower means more frequent snapshots = faster catch-up for lagging nodes, but more disk I/O during the snapshot. On fast disks, default is fine. On slow disks, consider increasing to reduce I/O pressure.

Quota backend bytes: the hard limit. 2 GB default. Can increase to 8 GB but etcd needs enough memory to mmap the entire DB file. Going beyond 8 GB is unsupported and risks OOM.

Network: high peer RTT has the same effect as slow disk from Raft's perspective — the leader can't get acknowledgments fast enough. Same heartbeat/election tuning applies. Also cap max-request-bytes to prevent large values from blocking replication.

Golden rule: measure first (p99 WAL fsync, peer RTT), then tune. Never tune blind.""")

# ═══════════════════════════════════════════════════════
#  SLIDE — Advanced troubleshooting tips
# ═══════════════════════════════════════════════════════
s = std_slide("Useful commands — take this home", section_num=5)
add_code_block(s, em(0.8), em(1.6), em(11.5), em(3.2),
"""# Full cluster health in one shot
$ etcdctl endpoint status --write-out=table
# DB SIZE, IS LEADER, RAFT TERM, RAFT INDEX
# Large index divergence → a node is lagging

# Are all nodes consistent? (run after a partition)
$ etcdctl endpoint hashkv --write-out=table
# Differing hashes → a node has diverged

# Instant disk health probe (run from anywhere)
$ time etcdctl put /probe x   # < 10ms = healthy""", size=13)
add_multiline(s, em(0.8), em(5.0), em(11.5), em(1.9), [
    ("Projects:", ORANGE, True),
    ("github.com/ahrtr/etcd-defrag  ·  safe defrag with pre-flight health checks", LIGHT_GRAY, False),
    ("github.com/openshift/etcdhelper  ·  decode protobuf values stored by Kubernetes", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Docs:", ORANGE, True),
    ("etcd.io/docs/v3.6/op-guide/maintenance  ·  etcd.io/docs/v3.6/op-guide/recovery", LIGHT_GRAY, False),
], size=14, line_spacing=1.3)
add_notes(s, """This is the slide to photograph — three commands you should run regularly.

endpoint status: the single most informative command. DB size tells you if compaction is working. IS LEADER tells you who's leading. RAFT INDEX tells you if all nodes are in sync — a large divergence means a node is lagging and may need attention. RAFT TERM tells you how many elections have happened — a rising term in production means instability.

hashkv: post-incident consistency check. After any network partition, run this to confirm all nodes agree on data. Differing hashes mean one node has diverged and needs resyncing.

The time probe: zero-dependency disk health check you can run from your laptop against any live cluster right now. Under 10ms means the disk is healthy. Over 100ms means the leader is at risk.

etcd-defrag adds pre-flight checks before defrag runs — cluster health, quorum, minimum free space. Much safer than calling etcdctl defrag directly in automation.

etcdhelper decodes the protobuf values Kubernetes stores in etcd — useful when you need to inspect what's actually in there.""")



# ═══════════════════════════════════════════════════════
#  FINAL SLIDE — Closing claim
# ═══════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[_LAYOUT_CONTENT])
for ph in list(s.placeholders):
    if ph.placeholder_format.idx in (0, 1):
        sp = ph._element
        sp.getparent().remove(sp)
add_text(s, em(0.8), em(2.5), em(11.5), em(2.5),
         "etcd is not magic.\nIt's engineering.\nTreat it like the critical\ndatabase it is.",
         size=40, color=YELLOW, bold=True)
add_accent_bar(s, em(0.8), em(5.5), em(3), em(0.06))
add_text(s, em(0.8), em(5.8), em(11), em(0.5),
         "github.com/etcd-io/etcd  ·  etcd.io/docs",
         size=16, color=GRAY)
add_notes(s, """[Pause. Let the slide sit.]

Remember the 200-node cluster from the opening? Compaction wasn't configured. Disk latency wasn't monitored. The backup had never been tested. Every one of those failures, you now know how to prevent.

etcd is not magic. It's a well-engineered distributed system with well-understood failure modes. Now you understand them.

Thank you.""")

# ═══════════════════════════════════════════════════════
#  SLIDE Q&A
# ═══════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[_LAYOUT_CONTENT])
for ph in list(s.placeholders):
    if ph.placeholder_format.idx in (0, 1):
        sp = ph._element
        sp.getparent().remove(sp)
add_text(s, em(0.8), em(2.5), em(11.5), em(1.5),
         "Questions?", size=60, color=WHITE, bold=True)
add_accent_bar(s, em(0.8), em(4.0), em(2), em(0.06))
add_multiline(s, em(0.8), em(4.4), em(11.5), em(1.0), [
    ("Nicola Racco", WHITE, True),
    ("nicola@condense.tech  ·  linkedin.com/in/nicolaracco", GRAY, False),
], size=16, line_spacing=1.3)
s.shapes.add_picture('logo-black-16-9.png', em(0.4), em(0.3), em(1.3))
add_notes(s, """Thank you! Happy to take questions.

nicola@condense.tech · linkedin.com/in/nicolaracco

[Prepared questions:]

Q: What version should I run?
A: Latest stable in the 3.6.x line. Always read the migration notes before a minor version upgrade.

Q: Can I run etcd in a pod?
A: Possible, but not recommended for production. etcd needs predictable disk and network latency. Static pods on dedicated nodes, or external etcd on dedicated VMs, are the production patterns.

Q: How does this relate to managed Kubernetes?
A: With EKS, GKE, AKS — the control plane etcd is managed by the cloud provider. The failure modes still exist; they're just someone else's problem to respond to.

Q: Is there a managed etcd service outside Kubernetes?
A: Not a widely used one. For strongly consistent distributed KV, etcd works well, but Consul and cloud-native equivalents are also worth evaluating.""")

# Re-add template ending slides
_sp = prs.slides.add_slide(prs.slide_layouts[_LAYOUT_ENDING_PEN])
for shape in _keep_pen.shapes:
    _el = _copy.deepcopy(shape._element)
    _sp.shapes._spTree.append(_el)

_sl = prs.slides.add_slide(prs.slide_layouts[_LAYOUT_ENDING_LAST])
for shape in _keep_last.shapes:
    _el = _copy.deepcopy(shape._element)
    _sl.shapes._spTree.append(_el)


# ═══════════════════════════════════════════════════════
#  SAVE
# ═══════════════════════════════════════════════════════
output = "etcd101_codemotion_2026.pptx"
prs.save(output)
print(f"✅ Presentation saved: {output}")
print(f"   {len(prs.slides)} slides generated")
