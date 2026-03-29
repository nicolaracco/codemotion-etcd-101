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

# ── Colors ──────────────────────────────────────────────
BG_DARK    = RGBColor(0x1A, 0x1A, 0x2E)
BG_SECTION = RGBColor(0x16, 0x16, 0x28)
ORANGE     = RGBColor(0xFF, 0x6B, 0x35)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
GRAY       = RGBColor(0xAA, 0xAA, 0xBB)
LIGHT_GRAY = RGBColor(0xCC, 0xCC, 0xDD)
CODE_BG    = RGBColor(0x0D, 0x0D, 0x1A)
GREEN      = RGBColor(0x4E, 0xC9, 0xB0)
YELLOW     = RGBColor(0xFF, 0xD7, 0x00)
RED        = RGBColor(0xFF, 0x44, 0x44)
DARK_ORANGE = RGBColor(0xB3, 0x40, 0x00)
DARK_GREEN  = RGBColor(0x1A, 0x5C, 0x47)
BLUE_BOX    = RGBColor(0x1A, 0x2E, 0x50)

# ── Syntax-highlight helpers ─────────────────────────────
_BASH_LEXER = BashLexer(stripnl=False, stripall=False)
_NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'

def _token_color(ttype, value=''):
    if ttype in Comment:      return GRAY
    if ttype in Name.Builtin: return RGBColor(0x56, 0x9C, 0xD6)
    if ttype in Name.Variable: return ORANGE
    if ttype in String:       return YELLOW
    if ttype in Number:       return RGBColor(0xB5, 0xCE, 0xA8)
    if ttype in Operator or ttype in Punctuation: return WHITE
    if value.startswith('-'): return LIGHT_GRAY
    return GREEN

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

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
W = prs.slide_width
H = prs.slide_height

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
    p.font.size = Pt(size)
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
        p.font.size = Pt(size)
        p.font.color.rgb = clr
        p.font.bold = bld
        p.font.name = font_name
        p.space_after = Pt(size * (line_spacing - 1))
    return txBox

def add_code_block(slide, left, top, width, height, code_text, size=14):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Emu(left), Emu(top), Emu(width), Emu(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = CODE_BG
    shape.line.fill.background()
    shape.shadow.inherit = False
    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_left = Pt(16)
    tf.margin_top = Pt(12)
    tf.margin_right = Pt(16)
    tf.margin_bottom = Pt(12)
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
            _add_run(p._p, value, _token_color(ttype, value), size)
    return shape

def add_accent_bar(slide, left, top, width, height):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(left), Emu(top), Emu(width), Emu(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = ORANGE
    shape.line.fill.background()
    return shape

def add_demo_banner(slide):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(9.5), Inches(0.4), Inches(3.2), Inches(0.55))
    shape.fill.solid()
    shape.fill.fore_color.rgb = ORANGE
    shape.line.fill.background()
    tf = shape.text_frame
    tf.margin_left = Pt(8)
    tf.margin_top = Pt(4)
    p = tf.paragraphs[0]
    p.text = "⬤  LIVE DEMO"
    p.font.size = Pt(20)
    p.font.color.rgb = WHITE
    p.font.bold = True
    p.font.name = "Segoe UI"
    p.alignment = PP_ALIGN.CENTER

def add_section_number(slide, number):
    add_text(slide, Inches(0.8), Inches(0.35), Inches(1), Inches(0.6),
             f"{number:02d}", size=14, color=ORANGE, bold=True)

def add_notes(slide, text):
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = text

def em(inches):
    return Emu(int(inches * 914400))

def _dbox(slide, left, top, w, h, text, bg, fg=WHITE, size=14, bold=False):
    """Filled rectangle for diagram slides."""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, em(left), em(top), em(w), em(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = bg
    shape.line.fill.background()
    tf = shape.text_frame
    tf.margin_left = Pt(6)
    tf.margin_top = Pt(4)
    tf.margin_bottom = Pt(4)
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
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
    conn.line.width = Pt(1.5)
    return conn

def std_slide(title_text, section_num=None, is_demo=False):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_bg(slide, BG_DARK)
    add_accent_bar(slide, em(0), em(0), em(13.333), em(0.06))
    if section_num is not None:
        add_section_number(slide, section_num)
    add_text(slide, em(0.8), em(0.55), em(11), em(0.8), title_text, size=32, color=WHITE, bold=True)
    if is_demo:
        add_demo_banner(slide)
    return slide

def section_slide(section_title, section_num, subtitle=""):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, BG_SECTION)
    add_accent_bar(slide, em(0.8), em(3.2), em(2), em(0.08))
    add_text(slide, em(0.8), em(1.8), em(11), em(1.2),
             f"SECTION {section_num}", size=16, color=ORANGE, bold=True)
    add_text(slide, em(0.8), em(2.3), em(11), em(1.2),
             section_title, size=40, color=WHITE, bold=True)
    if subtitle:
        add_text(slide, em(0.8), em(3.6), em(11), em(1),
                 subtitle, size=20, color=GRAY)
    return slide


# ═══════════════════════════════════════════════════════
#  SLIDE 1 — Title
# ═══════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(s, BG_DARK)
add_accent_bar(s, em(0), em(0), em(13.333), em(0.08))
add_text(s, em(0.8), em(1.5), em(11.5), em(1.5),
         "Etcd 101", size=60, color=WHITE, bold=True)
add_text(s, em(0.8), em(2.8), em(11.5), em(1),
         "The parts they don't teach you", size=36, color=ORANGE, bold=False)
add_accent_bar(s, em(0.8), em(4.0), em(3), em(0.06))
add_text(s, em(0.8), em(4.4), em(11.5), em(0.6),
         "Codemotion 2026", size=20, color=GRAY)
add_text(s, em(0.8), em(5.0), em(11.5), em(0.6),
         "Nicola Racco  ·  Cloud Native Architect & CTO  ·  CoNDENSE.tech", size=18, color=LIGHT_GRAY)
add_notes(s, """Good morning everyone. My name is Nicola Racco, I'm Cloud Native Architect and CTO at CoNDENSE.tech.

Most of you are here because you've seen etcd listed as a Kubernetes dependency and wondered what it actually does — or because etcd has surprised you in production at 3am.

I want to be explicit about what this talk is and isn't. This is a talk about etcd itself: its architecture, its failure modes, its performance characteristics. We'll treat it as a database in its own right, not just as Kubernetes plumbing. Kubernetes will appear at the very end as a case study — the world's most successful etcd user. But the goal is that you leave understanding etcd well enough to operate it, reason about it, and potentially use it in your own systems.

Live demos throughout. Everything runs on a three-node cluster in Docker. You can reproduce it tonight.

Let's go.""")

# ═══════════════════════════════════════════════════════
#  SLIDE 2 — What is etcd?
# ═══════════════════════════════════════════════════════
s = std_slide("What is etcd?", section_num=0)
add_multiline(s, em(0.8), em(1.6), em(6), em(5), [
    ("A distributed, reliable key-value store", ORANGE, True),
    ("written in Go  ·  open source  ·  CNCF graduated", GRAY, False),
    ("", WHITE, False),
    ("▸ Strong consistency", WHITE, True),
    ("  Every read reflects the latest committed write", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("▸ Watch", WHITE, True),
    ("  Real-time notifications on key changes", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("▸ Leases", WHITE, True),
    ("  TTL-based key expiration and distributed locks", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("▸ Transactions", WHITE, True),
    ("  Atomic compare-and-swap operations", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Used by: Kubernetes, Patroni, Vitess…", GRAY, False),
], size=17, line_spacing=1.15)
add_code_block(s, em(7.2), em(1.6), em(5.3), em(3),
"""# The etcd data model
$ etcdctl put /config/db "postgres"
OK

$ etcdctl get /config/db
/config/db
postgres

$ etcdctl watch /config/db
# streams every change in real time""", size=13)
add_notes(s, """Let's start with a shared definition, because "distributed key-value store" doesn't tell you much.

Four properties define etcd. Strong consistency means there's no such thing as a stale read — every read returns the latest committed write, or it fails. No eventual consistency mode, no read replicas. This is a deliberate trade-off: simplicity of reasoning over maximum throughput.

Watch is not polling. You subscribe to a key or prefix and etcd pushes events over a long-lived gRPC stream. This is the mechanism that makes Kubernetes controllers reactive rather than polling loops.

Leases are TTL-based keys. Attach a TTL, and the key disappears if nobody renews it before it expires. This is how distributed locks and heartbeats are implemented.

Transactions give you atomic compare-and-swap: "set this key to X, but only if it currently holds value Y". One round trip, no locks.

These four primitives make etcd a natural fit for: distributed configuration, service discovery, distributed locking, and leader election in any clustered system. Kubernetes is the most prominent user, but Patroni uses it for Postgres HA, Vitess for topology metadata. Even CockroachDB uses etcd's Raft library — not etcd itself, but a testament to how foundational the project's components are. The code on the right shows a completely non-Kubernetes example — a plain config key. We'll use the same model throughout.""")

# ═══════════════════════════════════════════════════════
#  SLIDE — Lab Setup: Install tools
# ═══════════════════════════════════════════════════════
s = std_slide("Lab Setup — Install tools (macOS)", section_num=0)
add_multiline(s, em(0.8), em(1.6), em(5.5), em(2.5), [
    ("No Kubernetes needed for this lab!", ORANGE, True),
    ("Just Docker Desktop and etcdctl", LIGHT_GRAY, False),
], size=20, line_spacing=1.5)
add_code_block(s, em(0.8), em(3.2), em(11.5), em(1.5),
"""$ brew install etcd   # ships etcdctl — the etcd CLI""", size=14)
add_multiline(s, em(0.8), em(5.0), em(3), em(0.5), [
    ("Verify:", ORANGE, True),
], size=16)
add_code_block(s, em(0.8), em(5.5), em(11.5), em(1.3),
"""$ etcdctl version   # API version: 3.x""", size=14)
add_notes(s, """Before any theory, let's get our hands on a real cluster.

No Kubernetes, no cloud account. Just Docker Desktop and etcdctl.

[Run: etcdctl version]

API version 3. That's all we need.""")

# ═══════════════════════════════════════════════════════
#  SLIDE — Lab Setup: Docker Compose cluster
# ═══════════════════════════════════════════════════════
s = std_slide("Lab Setup — 3-node etcd cluster", section_num=0)
add_code_block(s, em(0.8), em(1.5), em(6.3), em(5.2),
"""# docker-compose.yaml (same block × 3)
services:
  etcd1:
    image: gcr.io/etcd-development/etcd:v3.6.8
    command:
      - etcd
      - --name=etcd1
      - --listen-client-urls=http://0.0.0.0:2379
      - --advertise-client-urls=http://etcd1:2379
      - --listen-peer-urls=http://0.0.0.0:2380
      - --initial-advertise-peer-urls=http://etcd1:2380
      - --initial-cluster=etcd1=http://etcd1:2380,
                           etcd2=http://etcd2:2380,
                           etcd3=http://etcd3:2380
      - --initial-cluster-state=new
    ports: ["2379:2379"]
  etcd2: ...  # ports: ["2381:2379"]
  etcd3: ...  # ports: ["2383:2379"]""", size=12)
add_code_block(s, em(7.2), em(1.5), em(5.3), em(5.2),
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

Three healthy. Let's explore.""")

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
add_code_block(s, em(0.8), em(4.4), em(11.5), em(2.4),
"""# While we talk theory, let's stress the cluster in the background:
$ VALUE=$(head -c 256 /dev/urandom | base64)
$ for i in $(seq 1 5000); do
    etcdctl put /demo/key "${VALUE}-${i}"
  done &
# ↑ writing the same key 5,000 times — we'll check the result later""", size=13)
add_notes(s, """etcdctl endpoint status with table output gives us a complete picture in one command.

Endpoint, member ID, version, database size, who is the leader — and in the full output, the Raft term and Raft index.

The term starts at 1 and increments with every leader election. A rising term in production means instability. The index is the Raft log length — how many operations have committed. A large divergence between nodes means one is lagging.

[Run: etcdctl endpoint status --write-out=table]

Notice the DB SIZE column — about 20KB for a fresh cluster.

Now launch the write loop in the background. We're going to write the same key 5,000 times with a ~256 byte value. By the time we reach the revision model slides, it'll be done and we can see what happened to the DB size.

[Run: VALUE=$(head -c 256 /dev/urandom | base64)]
[Run: for i in $(seq 1 5000); do etcdctl put /demo/key "${VALUE}-${i}"; done &]

Let it run. Now let's bust some myths.""")

# ═══════════════════════════════════════════════════════
#  SLIDE — The parts they teach you
# ═══════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(s, BG_DARK)
add_accent_bar(s, em(0), em(0), em(13.333), em(0.06))
add_text(s, em(0.8), em(0.2), em(11), em(0.8),
         "The parts they teach you", size=32, color=WHITE, bold=True)
add_text(s, em(0.8), em(0.9), em(11), em(0.4),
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

add_notes(s, """So that's what etcd is on paper. Let's see what the internet has made of it.

[Pause on each one. Let the audience read it before you comment.]

"Kubernetes handles etcd for you." True for managed clusters, until it isn't. When etcd goes down, the expectation is that you know what to do. If you self-host, you're fully responsible. This myth is behind the majority of etcd production outages — teams discover they have no valid backup only when they need to restore.

"More etcd nodes = more performance." Actually the opposite. Every write must be acknowledged by a quorum. Going from 3 to 5 nodes slows write throughput by about 5%. This is in the official etcd FAQ and still surprises engineers who come from systems where adding replicas helps.

"Just bump --quota-backend-bytes to 8 GB." The most common Stack Overflow answer when someone hits the space alarm. It treats the symptom. The database is growing because compaction isn't running. Making the bucket bigger just delays the explosion.

"Disk I/O doesn't matter — it's mostly reads." etcd is far more sensitive to disk performance than people expect — and the consequences go beyond slow writes. We'll see exactly why in Section 3.

These aren't edge cases. Each one has caused real production incidents. Let's now understand why — starting from the architecture.""")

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
_v_bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, em(9.0), em(1.5), em(4.1), em(5.1))
_v_bg.fill.solid()
_v_bg.fill.fore_color.rgb = RGBColor(0x1A, 0x2A, 0x1A)
_v_bg.line.fill.solid()
_v_bg.line.fill.fore_color.rgb = ORANGE
_v_bg.line.width = Pt(1.5)
_v_bg.shadow.inherit = False
add_text(s, em(9.2), em(1.8), em(3.7), em(0.5), "The answer:", size=14, color=GRAY)
add_text(s, em(9.2), em(2.4), em(3.7), em(1.5), "No.", size=52, color=ORANGE, bold=True)
add_multiline(s, em(9.2), em(4.1), em(3.7), em(2.4), [
    ("Every kubeadm, EKS, GKE,", WHITE, False),
    ("and AKS control plane runs etcd.", WHITE, False),
    ("", WHITE, False),
    ("Kine covers edge and dev.", GRAY, False),
    ("Not production clusters.", GRAY, False),
], size=16, line_spacing=1.3)
add_notes(s, """Before we go deeper, let's address the question I get every time I give a talk about etcd.

The Kubernetes steering committee has had a public discussion about whether etcd should remain the mandatory storage backend. The core question isn't "is etcd bad" — it's "should Kubernetes be storage-backend-agnostic?" etcd was the right choice in 2014. But the ecosystem has matured, and operators have asked for more flexibility.

Kine is the concrete result of that discussion. It implements the etcd gRPC API and translates calls to SQL. k3s uses it with SQLite in single-server mode — useful for edge devices, single-node clusters, CI environments where operational simplicity matters more than consistency guarantees. In HA mode, k3s uses embedded etcd.

But here's the reality: every kubeadm cluster, every EKS, GKE, and AKS control plane, every RKE deployment — etcd. The steering committee discussion is about long-term architectural flexibility, not an active migration. Kine-based deployments are designed for scenarios where etcd's operational requirements would be disproportionate — not production workloads.

So: no, etcd is not being replaced in any meaningful timeframe for production Kubernetes. That's why we're here. Let's open it up.""")

# ═══════════════════════════════════════════════════════
#  SECTION 1 — The right mental model
# ═══════════════════════════════════════════════════════
s = section_slide("Etcd: the right mental model", 1, "It's not \"just a key-value store\"")
add_notes(s, """Section 1: The right mental model.

Most engineers who work with Kubernetes have a vague understanding of etcd — "it's the thing that stores cluster state." That mental model will fail you in production.

Let's open the box.""")

# Architecture
s = std_slide("etcd Architecture", section_num=1)
add_multiline(s, em(0.8), em(1.6), em(5.5), em(5), [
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
_dbox(s, 8.55, 1.70, 2.4, 0.58, "CLIENT", BLUE_BOX, WHITE, size=12, bold=True)
_dline(s, 9.75, 2.28, 9.75, 2.62, ORANGE)
add_text(s, em(9.82), em(2.27), em(0.5), em(0.32), "①", size=10, color=ORANGE, bold=True)

# Leader outline (drawn first so sub-boxes layer on top)
_arch_ldr = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, em(7.35), em(2.62), em(4.80), em(2.58))
_arch_ldr.fill.solid()
_arch_ldr.fill.fore_color.rgb = RGBColor(0x0D, 0x16, 0x28)
_arch_ldr.line.fill.solid()
_arch_ldr.line.fill.fore_color.rgb = ORANGE
_arch_ldr.line.width = Pt(2)
add_text(s, em(7.45), em(2.70), em(4.60), em(0.38), "LEADER", size=12, color=ORANGE, bold=True, align=PP_ALIGN.CENTER)

# Leader internals
_dbox(s, 7.60, 3.15, 4.30, 0.52, "WAL  (fdatasync)", DARK_ORANGE, WHITE, size=11)
_dbox(s, 7.60, 3.82, 4.30, 0.52, "BoltDB  (B+ tree)", DARK_GREEN, GREEN, size=11)
_dbox(s, 7.60, 4.49, 4.30, 0.52, "In-Memory Index", RGBColor(0x22, 0x22, 0x44), LIGHT_GRAY, size=11)

# Raft replication label
add_text(s, em(7.40), em(5.27), em(4.70), em(0.32), "Raft replication ↓", size=11, color=YELLOW, align=PP_ALIGN.CENTER)

# Follower nodes
_dbox(s, 7.35, 5.62, 2.10, 0.50, "FOLLOWER A", BLUE_BOX, WHITE, size=11, bold=True)
_dbox(s, 10.05, 5.62, 2.10, 0.50, "FOLLOWER B", BLUE_BOX, WHITE, size=11, bold=True)

# Leader → followers arrows
_dline(s, 9.75, 5.20, 8.40, 5.62, YELLOW)
_dline(s, 9.75, 5.20, 11.10, 5.62, YELLOW)
add_notes(s, """Three layers. Each one will get its own slide — for now let's just name them and understand the relationship.

The WAL is durability: writes go here first, before anything else. BoltDB is persistence: the actual stored data. The in-memory index is speed: fast key lookups without hitting the disk on every read.

Together, orchestrated by Raft across multiple nodes, they give you a consistent, durable, high-throughput key-value store. The diagram on the right shows the topology: a leader with all three layers, follower nodes that mirror the log.

We'll go deep on each component in the next three slides.""")

# Raft in 60 seconds
s = std_slide("Raft in 60 seconds", section_num=1)
add_multiline(s, em(0.8), em(1.6), em(11), em(5), [
    ("Leader Election", ORANGE, True),
    ("Single leader per term · heartbeat to followers · timeout → new election", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Log Replication", ORANGE, True),
    ("Leader receives write → appends to log → replicates to followers → commits on majority", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Safety", ORANGE, True),
    ("Never two leaders in the same term · log consistency guaranteed", LIGHT_GRAY, False),
], size=18, line_spacing=1.3)
add_notes(s, """Raft keeps all nodes synchronized. Three things matter operationally.

One leader at a time. The term number in endpoint status tells you how many leader elections have happened since the cluster started. A rising term in production means instability — disk issues, network issues, or both.

All writes go through the leader and commit once a majority of nodes acknowledge. This is why more nodes means slower writes, and why the leader's disk latency is the cluster's throughput ceiling.

The consistency guarantee — no two leaders in the same term — is what gives etcd strong reads. It also has an important performance implication we'll unpack in Section 3.""")

# BoltDB in 60 seconds
s = std_slide("BoltDB in 60 seconds", section_num=1)
add_multiline(s, em(0.8), em(1.6), em(6.5), em(5), [
    ("Embedded B+ tree", ORANGE, True),
    ("Pure Go · no external process · single file on disk", LIGHT_GRAY, False),
    ("Backup etcd = copy this file", GRAY, False),
    ("", WHITE, False),
    ("Memory-mapped I/O", ORANGE, True),
    ("DB file mapped directly into virtual memory via mmap", LIGHT_GRAY, False),
    ("Reads served from OS page cache — no syscall overhead", GRAY, False),
    ("", WHITE, False),
    ("Serialized writes", ORANGE, True),
    ("One write transaction at a time", LIGHT_GRAY, False),
    ("Not a real constraint: Raft already serializes writes through the leader", GRAY, False),
    ("", WHITE, False),
    ("Buckets", ORANGE, True),
    ("Namespaces for keys · etcd uses separate buckets for keys, revisions, leases", LIGHT_GRAY, False),
], size=17, line_spacing=1.2)
add_code_block(s, em(7.4), em(1.6), em(5.1), em(2.8),
"""# The db file on disk
/var/lib/etcd/member/snap/db

# Inside the container:
$ docker exec etcd1 sh -c \\
  'ls -lh /etcd-data/member/snap/db'

-rw------- 1 root root 20.0K db""", size=13)
add_multiline(s, em(7.4), em(4.6), em(5.1), em(2.2), [
    ("Meta pages  (crash safety)", ORANGE, True),
    ("2 meta pages alternate on each commit", LIGHT_GRAY, False),
    ("Each holds: B+ tree root, freelist, txn ID", GRAY, False),
    ("", WHITE, False),
    ("Two-phase commit:", LIGHT_GRAY, False),
    ("① Data pages + fdatasync", LIGHT_GRAY, False),
    ("② Meta page + fsync  ← commit point", YELLOW, False),
    ("Crash? Other meta page → last valid state", GRAY, False),
], size=13, line_spacing=1.2)
add_notes(s, """BoltDB is the component that causes most of the operational surprises in production.

It's embedded in the etcd process — no external server, single file on disk. That file IS your database. When you take a snapshot, you're copying this file. When you restore, you're replacing this file.

Reads use memory-mapped I/O. The OS maps the file into virtual address space — once a page is in the page cache, reads don't hit the storage device. This is why etcd's memory footprint should ideally cover the entire database: evicted pages become disk reads.

Writes are serialized, one transaction at a time. In practice this is not a constraint: Raft already serializes writes through the leader, so BoltDB never sees concurrent writes.

Meta pages are how BoltDB achieves crash safety. The db file has two meta pages — page 0 and page 1 — each containing a pointer to the root of the B+ tree, the freelist location, and the current transaction ID. On every commit, BoltDB writes to whichever meta page wasn't used last. The two-phase commit is: first, write all dirty data pages and fdatasync. Second, write the new meta page and fsync. That second fsync is the commit point. If the process crashes between the two, the previous meta page still points to a fully consistent state. This is why etcd does ≥ 3 fsyncs per write: one for WAL, one for BoltDB data pages, one for BoltDB meta page.

In a moment you'll see this file in our lab cluster. But before we spin it up — let me show you how BoltDB actually stores etcd's data, because it's not what most people expect.""")

# BoltDB: data layout
s = std_slide("BoltDB: how etcd uses it", section_num=1)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(5.2), [
    ("BoltDB is keyed by revision, not key name", ORANGE, True),
    ("", WHITE, False),
    ("A GET /mykey does two lookups:", WHITE, False),
    ("", WHITE, False),
    ("  1.  In-memory index", GREEN, True),
    ("       key name  →  current revision", LIGHT_GRAY, False),
    ("       (a separate B-tree,", GRAY, False),
    ("        rebuilt by scanning BoltDB on startup)", GRAY, False),
    ("", WHITE, False),
    ("  2.  BoltDB", GREEN, True),
    ("       revision  →  serialized value  (on disk)", LIGHT_GRAY, False),
    ("", WHITE, False),
], size=17, line_spacing=1.2)
# ── Small diagram: two-step lookup ──
_dbox(s, 7.2, 1.8, 2.5, 0.55, "GET /mykey", BLUE_BOX, WHITE, size=12, bold=True)
_dline(s, 8.45, 2.35, 8.45, 2.85, ORANGE)
_dbox(s, 7.2, 2.85, 2.5, 0.75, "In-memory index\n/mykey → rev 102", RGBColor(0x1A, 0x3A, 0x1A), GREEN, size=11)
_dline(s, 8.45, 3.60, 8.45, 4.10, ORANGE)
_dbox(s, 7.2, 4.10, 2.5, 0.75, "BoltDB\nrev 102 → value", DARK_GREEN, GREEN, size=11)
add_text(s, em(9.85), em(3.15), em(2.8), em(0.4), "→  rev 102", size=12, color=ORANGE)
add_notes(s, """This is the insight that resolves the architecture.

BoltDB does not store data keyed by key name. It stores data keyed by revision number. When you PUT /mykey at revision 102, BoltDB stores: key=102, value=serialized KV pair. The key name "/mykey" is not in BoltDB's key space at all.

So how does `etcdctl get /mykey` work? Two lookups. The in-memory index — treeIndex — maps "/mykey" to its current revision, 102. Then BoltDB fetches the value for revision 102. A fast point lookup on a B+ tree.

This revision-based layout has some important consequences for how etcd behaves over time. That's exactly what Section 2 is about.""")

# ═══════════════════════════════════════════════════════
#  SLIDE — The in-memory index
# ═══════════════════════════════════════════════════════
s = std_slide("The in-memory index (treeIndex)", section_num=1)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(5.2), [
    ("What it is", ORANGE, True),
    ("A B-tree living entirely in RAM", LIGHT_GRAY, False),
    ("Maps every key name → full revision history", LIGHT_GRAY, False),
    ("Rebuilt by scanning BoltDB on every etcd startup", GRAY, False),
    ("", WHITE, False),
    ("What it enables", ORANGE, True),
    ("▸ Fast key-name lookups without scanning BoltDB", LIGHT_GRAY, False),
    ("▸ Efficient prefix queries: all /registry/ keys in one range scan", LIGHT_GRAY, False),
    ("▸ Historical reads: 'give me /mykey at revision 50'", LIGHT_GRAY, False),
    ("▸ Watch: 'stream all changes to /mykey since revision 80'", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Operational implication", ORANGE, True),
    ("Index lives in process memory — size grows with number of keys", LIGHT_GRAY, False),
    ("Not persisted directly; WAL replay is the recovery path", GRAY, False),
], size=16, line_spacing=1.15)
add_code_block(s, em(7.0), em(1.6), em(5.8), em(3.2),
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
s = section_slide("Revisions and Compaction", 2, "The problem nobody explains to you")
add_notes(s, """Section 2: Revisions and Compaction.

This is the section where most etcd production incidents originate. The 2GB alarm that makes a Kubernetes cluster stop accepting changes. The etcd that grows silently until it refuses all writes.

The root cause is always the same: not understanding how etcd actually stores data.""")

# Revision model
s = std_slide("The revision model", section_num=2)
add_multiline(s, em(0.8), em(1.6), em(5.5), em(5), [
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
_rev_bdb.line.width = Pt(2)
add_text(s, em(7.15), em(1.87), em(5.10), em(0.40), "BoltDB  —  /mykey", size=12, color=ORANGE, bold=True, align=PP_ALIGN.CENTER)

# Revision rows
_dbox(s, 7.30, 2.36, 4.80, 0.60, "rev 100     \"v1\"", _OLD_BG, GRAY, size=12)
_dbox(s, 7.30, 3.06, 4.80, 0.60, "rev 101     \"v2\"", _OLD_BG, GRAY, size=12)

# Compaction boundary line
_cl = _dline(s, 6.90, 3.78, 12.50, 3.78, YELLOW)
_cl.line.width = Pt(2.5)

# Current revision row — centered between the compaction line and the container bottom
_dbox(s, 7.30, 4.00, 4.80, 0.60, "rev 102     \"v3\"   ★", DARK_GREEN, GREEN, size=12)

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

In Kubernetes that means hundreds of controllers writing status updates, annotation changes, resource version bumps — all creating revision entries that pile up in BoltDB. Let me make that visceral.""")

# Demo: DB growth
s = std_slide("Watch the DB grow", section_num=2, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(11.5), em(4.5),
"""# Remember: we launched 5,000 writes at the start
# Same key, ~256-byte value, every write = new revision

# Before (fresh cluster):  20 KB

# Now:
$ etcdctl endpoint status --write-out=json | jq '.[] | .Status.dbSize'
2392064   # ~2.3 MB for ONE key!

# Only ONE key exists:
$ etcdctl get /demo/key --count-only
1

# But 5,000 revisions are all retained""", size=13)
add_notes(s, """Remember the write loop we launched at the start? Let's see what it did.

[Run: etcdctl endpoint status --write-out=json | jq '.[] | .Status.dbSize']

Two point three megabytes. For one key. Five thousand revisions, all retained.

[Run: etcdctl get /demo/key --count-only — shows "1", confirming a single key]

This is MVCC in action. Every write increments a global revision counter. etcd keeps every version until explicitly compacted.

Scale that to production: hundreds of objects reconciled per second, indefinitely. Without compaction, etcd grows until it hits its quota. That quota is 2 GB by default.

We're at 2.3 MB. Our lab quota is 3 MB. What happens if we keep writing?""")


# Real scenario: 2GB limit
s = std_slide("Real scenario: the 2 GB limit", section_num=2, is_demo=True)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(5.2), [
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
add_code_block(s, em(6.9), em(1.6), em(5.9), em(5.2),
"""# quota: 3 MB — DB currently at ~2.3 MB
# VALUE still set — keep writing...

$ for i in $(seq 5001 7000); do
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

We're at 2.3 MB with a 3 MB quota — same failure mode as production, just reachable in seconds instead of weeks. VALUE is still set from the previous demo.

[Continue the for loop from seq 5001 — it will error partway through with "mvcc: database space exceeded"]

That error is what every client sees the moment the quota is hit. Not a graceful degradation — an immediate hard stop on all writes.

[Run: etcdctl alarm list — show NOSPACE]

[Try: etcdctl put /demo/key "blocked" — confirm rejected]

Now let's recover.""")

# Compaction + Defrag
s = std_slide("Compaction ≠ Defragmentation", section_num=2, is_demo=True)
add_multiline(s, em(0.8), em(1.6), em(5.5), em(3.2), [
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
add_code_block(s, em(7), em(1.6), em(5.5), em(5.0),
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

For production: --auto-compaction-mode=periodic --auto-compaction-retention=5m handles compaction automatically. Then schedule periodic defrag — weekly is usually enough — and monitor the gap between dbSize and dbSizeInUse in endpoint status.""")

# ═══════════════════════════════════════════════════════
#  SECTION 3 — Write Amplification
# ═══════════════════════════════════════════════════════
s = section_slide("Write Amplification and Performance", 3, "Where latency hides")
add_notes(s, """Section 3: Write Amplification and Performance.

We've referenced disk I/O several times already. Now let's understand exactly why — down to the number of fsyncs per write — and what numbers to watch in your monitoring.""")

# Write path
s = std_slide("The write path", section_num=3)
add_multiline(s, em(0.8), em(1.6), em(11), em(1.5), [
    ("Client → Leader → WAL fsync → Replica → BoltDB commit", ORANGE, True),
], size=20, line_spacing=1.2)
# ── Diagram: Full write path (full width) ──
# CLIENT
_dbox(s, 0.90, 3.70, 1.60, 0.75, "CLIENT", BLUE_BOX, WHITE, size=12, bold=True)

# ① arrow: client → leader
_dline(s, 2.50, 4.075, 3.15, 4.075, ORANGE)
add_text(s, em(2.51), em(3.70), em(0.55), em(0.35), "①", size=11, color=ORANGE, bold=True)

# Leader outline (drawn first)
_wp_ldr = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, em(3.15), em(2.65), em(4.60), em(3.40))
_wp_ldr.fill.solid()
_wp_ldr.fill.fore_color.rgb = RGBColor(0x0D, 0x16, 0x28)
_wp_ldr.line.fill.solid()
_wp_ldr.line.fill.fore_color.rgb = ORANGE
_wp_ldr.line.width = Pt(2)
add_text(s, em(3.25), em(2.72), em(4.40), em(0.40), "LEADER", size=13, color=ORANGE, bold=True, align=PP_ALIGN.CENTER)

# WAL sub-box
_dbox(s, 3.40, 3.20, 4.10, 0.65, "② WAL  —  fdatasync", DARK_ORANGE, WHITE, size=12)

# Raft zone labels (inside leader, middle)
add_text(s, em(3.45), em(4.02), em(3.80), em(0.40), "③  Raft   →", size=13, color=YELLOW, bold=True)
add_text(s, em(3.45), em(4.50), em(3.80), em(0.40), "④  ← majority ack", size=12, color=GRAY)

# BoltDB sub-box
_dbox(s, 3.40, 5.02, 4.10, 0.65, "⑤ BoltDB  —  commit", DARK_GREEN, GREEN, size=12)

# FOLLOWERS
_dbox(s, 9.00, 3.20, 2.90, 0.72, "FOLLOWER A", BLUE_BOX, WHITE, size=12, bold=True)
_dbox(s, 9.00, 5.02, 2.90, 0.72, "FOLLOWER B", BLUE_BOX, WHITE, size=12, bold=True)

# ③ Raft arrows: leader right → followers
_dline(s, 7.75, 4.075, 9.00, 3.56, YELLOW)
_dline(s, 7.75, 4.075, 9.00, 5.38, YELLOW)

# Bottom insight
add_multiline(s, em(0.80), em(6.25), em(11.50), em(0.55), [
    ("≥ 3 fsyncs per write: ② WAL fdatasync + ⑤ BoltDB commit (data pages) + meta page  —  disk latency is paid EVERY time", YELLOW, True),
], size=13, line_spacing=1.2)
add_notes(s, """Let's trace a single write, step by step. Count the disk operations.

The client sends the request to the leader. If it hits a follower, the follower proxies it.

The leader appends the entry to the WAL and calls fdatasync. Blocking. It waits for the OS to confirm the data is physically on the storage device — not in the page cache, not in a buffer. On disk.

While waiting, the leader sends the same entry to all followers in parallel.

Once a majority have written the entry to their own WALs and acknowledged, the entry is committed.

The committed entry is applied to BoltDB. BoltDB writes its pages and calls its own fsync.

Count: at least 3 syncs per write. WAL fdatasync on step two (1 sync). BoltDB commit on step five is actually two syncs: one fdatasync for the dirty data pages, then one fsync for the meta page — bbolt's two-phase commit. Disk latency is paid at least 3 times on every single write.

If your P99 fsync is 50ms, your P99 write latency is at least 150ms. If that 50ms stretches to 500ms, the leader misses its heartbeat window and followers call an election.""")

# Benchmark
s = std_slide("Benchmark and disk health", section_num=3, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(5.8), em(5.2),
"""# Benchmark write throughput + tail latency
$ etcdctl check perf --load="s"
PASS: Throughput is 150 writes/s
PASS: Slowest request took 0.05s

# What a degraded cluster looks like:
# FAIL: Throughput is 12 writes/s
# FAIL: Slowest request took 1.23s

# Quick fsync proxy — run on any live cluster:
$ time etcdctl put /test "probe"
real    0m0.008s   # < 10ms = healthy

# If latency is high, check:
$ etcdctl endpoint status \\
    --write-out=table
# look at DB SIZE and RAFT TERM churn""", size=12)
add_multiline(s, em(6.8), em(1.6), em(6.0), em(2.3), [
    ("Disk type             Typical fsync", ORANGE, True),
    ("Local NVMe            0.1 –   1 ms", GREEN,  False),
    ("Local SSD               1 –   5 ms", GREEN,  False),
    ("EBS gp3 / PD SSD        5 –  15 ms", YELLOW, False),
    ("EBS gp2 / HDD          15 – 100 ms", RED,    False),
], size=16, line_spacing=1.3, font_name="Cascadia Code")
add_multiline(s, em(6.8), em(4.1), em(6.0), em(2.8), [
    ("Never run etcd on:", RED, True),
    ("▸ Network-attached storage (NFS, iSCSI)", LIGHT_GRAY, False),
    ("▸ EBS gp2 — unpredictable burst credits", LIGHT_GRAY, False),
    ("▸ Any HDD (fsync latency too high)", LIGHT_GRAY, False),
    ("▸ A shared disk with other high-I/O workloads", LIGHT_GRAY, False),
], size=15, line_spacing=1.3)
add_notes(s, """etcdctl check perf measures write throughput and tail latency. Run this before and after any infrastructure change — disk upgrade, VM resize, storage migration.

[Run: etcdctl check perf --load="s"]

On Docker we won't get NVMe numbers, but the shape matters. A healthy cluster passes both checks. A degraded one fails throughput and shows a slowest request in the hundreds of milliseconds.

The "FAIL: Slowest request took 1.23s" output is what you see on a cluster with disk pressure — the kind of numbers that appear quietly at 3am when EBS burst credits drain.

Two habits: check perf as a smoke test after any change, and `time etcdctl put /test probe` as a quick fsync proxy on any live cluster. Under 10ms means disk is healthy. Over 100ms means the leader is at risk.

EBS gp2 is the most common production trap: performs fine until burst credits drain, then fsync spikes, the leader gets deposed, debugging takes hours.""")

# Auth and RBAC
s = std_slide("Auth and RBAC: the hidden latency tax", section_num=3)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(5.0), [
    ("How it works:", ORANGE, True),
    ("", WHITE, False),
    ("▸ Users, roles, permissions per key prefix", LIGHT_GRAY, False),
    ("▸ Auth methods: password or TLS client cert", LIGHT_GRAY, False),
    ("▸ Token types:", LIGHT_GRAY, False),
    ("  simple  — server-side, validated per TTL", LIGHT_GRAY, False),
    ("  jwt     — stateless, validated locally", GREEN, False),
    ("", WHITE, False),
    ("$ etcdctl auth enable", GREEN, False),
    ("$ etcdctl user add alice", GREEN, False),
    ("$ etcdctl role grant-permission r \\", GREEN, False),
    ("    readwrite /app/ --prefix", GREEN, False),
    ("$ etcdctl user grant-role alice r", GREEN, False),
], size=15, line_spacing=1.25, font_name="Cascadia Code")
add_multiline(s, em(7.0), em(1.6), em(5.8), em(3.2), [
    ("Performance impact:", ORANGE, True),
    ("", WHITE, False),
    ("▸ bcrypt is slow by design: ~100 ms per", LIGHT_GRAY, False),
    ("  password hash on token renewal", LIGHT_GRAY, False),
    ("▸ simple tokens: re-auth hits etcd on every", LIGHT_GRAY, False),
    ("  TTL expiry — bottleneck under load", RED, False),
    ("▸ jwt tokens: no etcd lookup on renewal", GREEN, False),
    ("  → always prefer jwt in production", GREEN, False),
], size=15, line_spacing=1.25)
_ab = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, em(7.0), em(4.9), em(5.8), em(1.8))
_ab.fill.solid()
_ab.fill.fore_color.rgb = RGBColor(0x1A, 0x0A, 0x00)
_ab.line.fill.solid()
_ab.line.fill.fore_color.rgb = ORANGE
_ab.line.width = Pt(1.5)
add_multiline(s, em(7.2), em(5.0), em(5.4), em(1.6), [
    ("Kubernetes does not enable etcd auth.", ORANGE, True),
    ("kube-apiserver is the auth boundary —", LIGHT_GRAY, False),
    ("it connects via TLS client cert, not password.", LIGHT_GRAY, False),
    ("Enabling auth adds latency for no gain.", GRAY, False),
], size=14, line_spacing=1.25)
add_notes(s, """etcd has its own built-in RBAC system, completely separate from Kubernetes RBAC.

Two auth methods: password-based (bcrypt) or TLS client certificate. Certificate auth has no per-request cost beyond the TLS handshake. Password auth hits bcrypt on every token renewal — bcrypt is intentionally slow to resist brute force, ~100ms per hash. Under any meaningful request churn, this becomes a bottleneck.

Two token types matter enormously. simple tokens are validated server-side on each TTL expiry — every renewal is an etcd read, and if the TTL is short, renewals pile up. jwt tokens are stateless: the server signs a JWT at login and clients validate it locally, with no etcd lookup on each request. For any production workload, use jwt.

The key insight for this audience: Kubernetes does not enable etcd auth. The kube-apiserver authenticates users via its own auth stack (OIDC, client certs, service account tokens) and connects to etcd using a TLS client certificate as a privileged client. etcd trusts that certificate unconditionally. If you enable etcd auth on a Kubernetes cluster, every kube-apiserver request to etcd adds auth overhead — and you get no security improvement, because the apiserver already has unrestricted access.

Where etcd auth is actually useful: shared etcd clusters serving multiple applications, where you want to isolate which app can write to which key prefix.""")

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
    ("1", RED, False),
    ("2", RED, False),
    ("3", GREEN, False),
    ("5", GREEN, False),
    ("7", LIGHT_GRAY, False),
], size=17, line_spacing=1.25)
add_multiline(s, em(2.5), em(2.7), em(1.6), em(2.8), [
    ("Quorum", WHITE, True),
    ("1", RED, False),
    ("2", RED, False),
    ("2", GREEN, False),
    ("3", GREEN, False),
    ("4", LIGHT_GRAY, False),
], size=17, line_spacing=1.25)
add_multiline(s, em(4.1), em(2.7), em(2.2), em(2.8), [
    ("Fault tolerance", WHITE, True),
    ("0", RED, False),
    ("0", RED, False),
    ("1  ← sweet spot", GREEN, False),
    ("2", GREEN, False),
    ("3", LIGHT_GRAY, False),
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
_dbox(s, 8.85, 2.50, 1.80, 0.60, "etcd1", ORANGE, WHITE, size=13, bold=True)

# Follower nodes (bottom-left and bottom-right)
_dbox(s, 7.25, 4.30, 1.80, 0.60, "etcd2", BLUE_BOX, WHITE, size=13, bold=True)
_dbox(s, 10.45, 4.30, 1.80, 0.60, "etcd3", BLUE_BOX, WHITE, size=13, bold=True)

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
_dbox(s, 7.40, 1.80, 1.50, 0.55, "etcd2", GREEN, WHITE, size=12, bold=True)
_dbox(s, 7.40, 2.60, 1.50, 0.55, "etcd3", GREEN, WHITE, size=12, bold=True)
_dbox(s, 7.40, 3.40, 1.50, 0.55, "etcd4", GREEN, WHITE, size=12, bold=True)
add_text(s, em(7.20), em(4.10), em(1.90), em(0.35), "NEW LEADER", size=10, color=GREEN, bold=True, align=PP_ALIGN.CENTER)
add_text(s, em(7.20), em(4.45), em(1.90), em(0.35), "✓ quorum 3/5", size=11, color=GREEN, align=PP_ALIGN.CENTER)
# Partition line
_pl = _dline(s, 9.70, 1.50, 9.70, 4.80, RED)
_pl.line.width = Pt(3)
add_text(s, em(9.30), em(4.85), em(1.20), em(0.30), "PARTITION", size=9, color=RED, bold=True, align=PP_ALIGN.CENTER)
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
s = std_slide("Losing a node", section_num=4, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(11.5), em(4.5),
"""# Initial state: 3 healthy nodes
$ etcdctl endpoint health
http://localhost:2379 is healthy
http://localhost:2381 is healthy
http://localhost:2383 is healthy

# Kill the leader!
$ docker stop etcd1

# Observe:
# 1. Election timeout fires (~1s)
# 2. New leader elected
# 3. Writes continue working

$ etcdctl endpoint status --write-out=table
# → New leader, raft term incremented
# → etcd_server_leader_changes_seen_total + 1""", size=13)
add_notes(s, """Let's kill the leader and watch the cluster recover.

[Run: etcdctl endpoint health — confirm all 3 healthy]
[Run: docker stop etcd1]
[Run: etcdctl endpoint status --write-out=table, repeat]

Within about one second — the election timeout — one of the remaining nodes calls an election, gets a vote from the other, and becomes the new leader. The Raft term increments by 1.

[Run: etcdctl put /test "still working"]

Writes work. Two out of three nodes is enough for quorum. Clients see a brief blip during the election — typically 500ms — then everything resumes normally.

This is Raft working exactly as designed. Now let's cross the quorum threshold.""")

# Demo: lose quorum
s = std_slide("Losing quorum", section_num=4, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(11.5), em(2.5),
"""# Kill 2 out of 3 nodes
$ docker stop etcd1 etcd2

# Attempt a write
$ etcdctl put /test "hello"
# Error: etcdserver: request timed out

# The cluster is ALIVE but read-only

# Restore before the next demo
$ docker start etcd1 etcd2""", size=13)
add_multiline(s, em(0.8), em(4.5), em(11), em(2.5), [
    ("Without quorum:", RED, True),
    ("▸ Linearizable reads fail", LIGHT_GRAY, False),
    ("▸ Writes are impossible", LIGHT_GRAY, False),
    ("▸ Every client depending on etcd gets errors", LIGHT_GRAY, False),
    ("▸ All watchers stop receiving events", LIGHT_GRAY, False),
], size=18, line_spacing=1.2)
add_notes(s, """etcd1 is still down. Let's also kill etcd2.

[Run: docker stop etcd2]

One surviving node. No quorum.

[Run: etcdctl put /test "hello"]

Request timed out. The cluster refuses to commit writes.

The surviving node is running — the process is alive. But it cannot reach a majority, so it refuses to commit anything. It doesn't know if the other two crashed, or if it's the one that's network-partitioned. By refusing writes, it prevents diverging state. This is correct behavior, not a bug.

One important nuance: there are two read modes. Linearizable reads — the default — route through the leader and guarantee the latest value. They fail without quorum. Serializable reads answer directly from local state, so they still work on the surviving node, but the data might be stale. Kubernetes always uses linearizable.

[Run: docker start etcd1 etcd2]

Quorum restored. Writes resume immediately.""")

# Demo: node can't reconcile
s = std_slide("When a restarted node can't reconcile", section_num=4, is_demo=True)
add_multiline(s, em(0.8), em(1.6), em(5.6), em(2.8), [
    ("Data intact  (docker stop / start)", GREEN, True),
    ("", WHITE, False),
    ("Node catches up automatically:", LIGHT_GRAY, False),
    ("▸ Short outage: leader replays missing log entries", LIGHT_GRAY, False),
    ("▸ Long outage (log compacted): leader sends", LIGHT_GRAY, False),
    ("  a full snapshot instead", LIGHT_GRAY, False),
    ("▸ Either way: no operator action needed", GREEN, False),
], size=16, line_spacing=1.3)
add_multiline(s, em(0.8), em(4.6), em(5.6), em(2.2), [
    ("Data directory wiped or corrupted", RED, True),
    ("", WHITE, False),
    ("Does NOT self-heal:", LIGHT_GRAY, False),
    ("▸ Node has no Raft state — can't prove its identity", LIGHT_GRAY, False),
    ("▸ Cluster sees it as an unresponsive existing member", LIGHT_GRAY, False),
    ("▸ Writes may appear to hang while the cluster waits", LIGHT_GRAY, False),
], size=16, line_spacing=1.3)
add_code_block(s, em(6.9), em(1.6), em(6.0), em(5.0),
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
#  SECTION 5 — Backup & DR
# ═══════════════════════════════════════════════════════
s = section_slide("Backup, Restore and Disaster Recovery", 5, "The only backup that matters")
add_notes(s, """Section 5: Backup, Restore, and Disaster Recovery.

The question is not whether you'll ever need to restore etcd. The question is whether you'll have a valid, tested snapshot when that moment comes.

Let's make sure the answer is yes.""")

# Snapshot save/restore + automation
s = std_slide("Snapshot: backup and restore", section_num=5, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(11.8), em(5.0),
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

# ═══════════════════════════════════════════════════════
#  SECTION 6 — Troubleshooting
# ═══════════════════════════════════════════════════════
s = section_slide("Troubleshooting Toolkit", 6, "The metrics and alarms that matter")
add_notes(s, """Section 6: Troubleshooting Toolkit.

You now have the full mental model. Let's talk about how to diagnose problems quickly when they surface in production.""")

# Rolling upgrades
s = std_slide("Rolling upgrades: safe procedure", section_num=6)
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
add_code_block(s, em(7.0), em(1.6), em(5.9), em(5.0),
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
s = std_slide("Metrics & emergency checklist", section_num=6)

add_text(s, em(0.8), em(1.5), em(5.8), em(0.40), "Alert on these:", size=16, color=ORANGE, bold=True)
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

add_text(s, em(7.0), em(1.5), em(5.8), em(0.40), "Emergency checklist:", size=16, color=ORANGE, bold=True)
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

# ═══════════════════════════════════════════════════════
#  SLIDE — Advanced troubleshooting tips
# ═══════════════════════════════════════════════════════
s = std_slide("Useful commands — take this home", section_num=6)
add_code_block(s, em(0.8), em(1.55), em(11.5), em(3.2),
"""# Which prefix is eating the most space?
$ etcdctl get "" --prefix --keys-only \\
    | sed 's|/[^/]*$||' | sort | uniq -c | sort -rn | head -20

# Are all nodes consistent? (run after a partition)
$ etcdctl endpoint hashkv --write-out=table

# Instant disk health probe on any live cluster
$ time etcdctl put /probe x   # should complete in < 10ms""", size=13)
add_multiline(s, em(0.8), em(5.0), em(11.5), em(1.9), [
    ("Projects:", ORANGE, True),
    ("github.com/ahrtr/etcd-defrag  ·  safe defrag with pre-flight health checks", LIGHT_GRAY, False),
    ("github.com/openshift/etcdhelper  ·  decode protobuf values stored by Kubernetes", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Docs:", ORANGE, True),
    ("etcd.io/docs/v3.6/op-guide/maintenance  ·  etcd.io/docs/v3.6/op-guide/recovery", LIGHT_GRAY, False),
], size=14, line_spacing=1.3)
add_notes(s, """This is the slide to photograph — three commands that are genuinely hard to find in the docs.

The prefix space analysis: when etcd is growing unexpectedly, this tells you which key prefix is responsible in about two seconds. In Kubernetes it usually surfaces a noisy CRD or a controller not cleaning up.

hashkv: post-incident consistency check. After any network partition, run this to confirm all nodes agree on data. Differing hashes mean one node needs resyncing.

The time probe: zero-dependency disk health check you can run from your laptop against any live cluster right now.

etcd-defrag adds pre-flight checks before defrag runs — cluster health, quorum, minimum free space. Much safer than calling etcdctl defrag directly in automation.

etcdhelper decodes the protobuf values Kubernetes stores in etcd — useful when you need to inspect what's actually in there.""")

# ═══════════════════════════════════════════════════════
#  SECTION 7 — How Kubernetes uses etcd
# ═══════════════════════════════════════════════════════
s = section_slide("How Kubernetes uses etcd", 7, "Case study: the world's most successful etcd user")
add_notes(s, """Section 7: How Kubernetes uses etcd.

This is the case study. Everything we've covered so far — we're now going to see it in the wild, in the most widely deployed etcd user in the world.

The point isn't just "this is how Kubernetes works." It's the other direction: now that you understand etcd deeply, you can look at Kubernetes and see exactly why it's designed the way it is.

Note: the demos in this section target a Kubernetes cluster with etcd access. A kind single-control-plane cluster works perfectly — just point ETCDCTL_ENDPOINTS at the etcd pod's hostPort.""")

# ═══════════════════════════════════════════════════════
#  SLIDE — Connecting to etcd in Kubernetes
# ═══════════════════════════════════════════════════════
s = std_slide("Connecting to etcd in Kubernetes", section_num=7)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(5.0), [
    ("Static pod in kube-system", ORANGE, True),
    ("Managed directly by kubelet, not the scheduler", LIGHT_GRAY, False),
    ("Protected by mTLS — no unauthenticated access", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("The image is distroless", ORANGE, True),
    ("No shell. kubectl exec -- sh won't work.", RED, False),
    ("Pass etcdctl commands directly.", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Cert paths on the control-plane node", ORANGE, True),
    ("/etc/kubernetes/pki/etcd/ca.crt", GREEN, False),
    ("/etc/kubernetes/pki/etcd/healthcheck-client.crt", GREEN, False),
    ("/etc/kubernetes/pki/etcd/healthcheck-client.key", GREEN, False),
    ("", WHITE, False),
    ("healthcheck-client is created by kubeadm", GRAY, False),
    ("specifically for operator access", GRAY, False),
], size=16, line_spacing=1.2)
add_code_block(s, em(7.0), em(1.6), em(6.0), em(5.0),
"""# Option A: kubectl exec (no shell needed)
$ kubectl -n kube-system exec \\
    etcd-<control-plane-node> -- \\
    etcdctl \\
    --cacert=/etc/kubernetes/pki/etcd/ca.crt \\
    --cert=/etc/kubernetes/pki/etcd/healthcheck-client.crt \\
    --key=/etc/kubernetes/pki/etcd/healthcheck-client.key \\
    endpoint health

# Option B: SSH to the control-plane node
$ export ETCDCTL_CACERT=/etc/kubernetes/pki/etcd/ca.crt
$ export ETCDCTL_CERT=/etc/kubernetes/pki/etcd/healthcheck-client.crt
$ export ETCDCTL_KEY=/etc/kubernetes/pki/etcd/healthcheck-client.key
$ export ETCDCTL_ENDPOINTS=https://127.0.0.1:2379
$ etcdctl endpoint health""", size=12)
add_notes(s, """Before we explore Kubernetes keys and watches, we need to actually get in.

etcd in a kubeadm cluster is a static pod — kubelet reads the manifest from /etc/kubernetes/manifests/etcd.yaml and manages it directly. It won't appear in kubectl get pods without explicitly filtering by -l component=etcd because it's a mirror pod.

Important: modern etcd images are distroless. There is no sh, no bash, no busybox. kubectl exec -- sh will return "executable not found". You have to pass the etcdctl command directly after --.

Two approaches that actually work:

Option A: kubectl exec — pass etcdctl and its flags directly on the command line. The certificates are mounted inside the pod at /etc/kubernetes/pki/etcd/, so you can reference them as absolute paths. Use healthcheck-client.crt — it's the cert kubeadm generates specifically for client access to etcd, and it works from both inside and outside the pod.

Option B: SSH to the control-plane node and run etcdctl from there. Use the healthcheck-client cert — kubeadm generates it specifically for this purpose. It has the right CN to authenticate as a client against etcd's mTLS setup. Point to https://127.0.0.1:2379. Export the four env vars once and all subsequent etcdctl commands pick them up.

For managed clusters (GKE, EKS, AKS): you don't have direct access — the control plane is opaque. This is a self-hosted / kubeadm scenario.""")

# Kubernetes keys
s = std_slide("Exploring /registry/", section_num=7)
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

[Run: etcdctl get /registry/ --prefix --keys-only | head -20]

The path encodes the complete object identity: resource type, namespace, name. /registry/deployments/kube-system/coredns is the CoreDNS Deployment. /registry/pods/kube-system lists all system pods. /registry/secrets is where Secrets land — which is why etcd encryption at rest matters.

No magic. No separate database. No relational schema. Every kubectl get reads from one of these paths. Every kubectl apply writes to one. The API server is a rich, validating HTTP interface on top of etcd keys — with RBAC, admission webhooks, and conversion webhooks on top.

The values are serialized protobufs. If you need to decode them, etcdhelper and auger are the tools.

And now consider what we know about revisions: every kubectl patch, every controller status update, every annotation change — all revision entries accumulating in BoltDB. This is why kube-apiserver drives compaction every 5 minutes.""")

# Watch
s = std_slide("Watch: the controller engine", section_num=7)
add_multiline(s, em(0.8), em(1.6), em(5), em(2), [
    ("No polling!", ORANGE, True),
    ("Controllers receive push events", LIGHT_GRAY, False),
    ("via gRPC stream", LIGHT_GRAY, False),
], size=18, line_spacing=1.4)
add_code_block(s, em(0.8), em(3.5), em(11.5), em(2.6),
"""# Terminal 1: watch
$ etcdctl watch /registry/pods --prefix

# Terminal 2: create a pod
$ kubectl run nginx --image=nginx

# → The watch shows the PUT event in real time
# This is exactly what kubelet does""", size=13)
add_multiline(s, em(0.8), em(6.15), em(11.5), em(0.8), [
    ("⚠  ErrCompacted:", YELLOW, True),
    ("If a watcher lags behind the compaction point, etcd closes the stream with ErrCompacted.", LIGHT_GRAY, False),
    ("You must re-list all keys (GET /prefix) and resume watching from the current revision.", LIGHT_GRAY, False),
], size=13, line_spacing=1.15)
add_notes(s, """Every Kubernetes controller is an infinite loop that watches etcd and reconciles state. The scheduler watches /registry/pods for unscheduled pods. The deployment controller watches deployments. kubelet watches pods assigned to its node.

They don't poll — they watch. A gRPC stream that etcd pushes events onto as they happen. This is why Kubernetes reacts in milliseconds, not seconds.

And this is where revision history matters: if a controller restarts, it reconnects and says "give me all events from revision 5000." It catches up on everything it missed — as long as compaction hasn't removed that revision.

[Terminal 1: etcdctl watch /registry/pods --prefix]
[Terminal 2: kubectl run nginx --image=nginx]

There's the PUT event — the serialized Pod protobuf landing in etcd. That's the same event the scheduler is watching for right now. This is exactly how pod scheduling is triggered.

If a controller lags behind the compaction point, etcd closes the stream with ErrCompacted. The controller must then re-list all resources and resume watching from the current revision. Every well-implemented Kubernetes controller handles this case.""")

# Kubernetes compaction and defrag
s = std_slide("How Kubernetes handles compaction and defrag", section_num=7)
add_multiline(s, em(0.8), em(1.6), em(5.6), em(2.5), [
    ("Compaction: automatic", GREEN, True),
    ("kube-apiserver sends compact() calls on a timer", LIGHT_GRAY, False),
    ("Flag: --etcd-compaction-interval (default: 5m)", GREEN, False),
    ("", WHITE, False),
    ("Defragmentation: NOT automatic", RED, True),
    ("You must run it. Nobody does it for you.", LIGHT_GRAY, False),
], size=17, line_spacing=1.3)
add_code_block(s, em(0.8), em(4.3), em(5.6), em(2.5),
"""# Check kube-apiserver compaction setting
$ kubectl -n kube-system get pod \\
    kube-apiserver-<node> -o yaml \\
    | grep compaction
# --etcd-compaction-interval=5m0s

# Check db size gap (compact but not defragged)
$ etcdctl endpoint status --write-out=table
# compare dbSize vs dbSizeInUse""", size=12)
add_multiline(s, em(6.7), em(1.6), em(6.0), em(2.5), [
    ("What managed K8s does for you:", ORANGE, True),
    ("▸ GKE / EKS / AKS: compaction is automatic", LIGHT_GRAY, False),
    ("▸ Most providers run periodic defrag too", LIGHT_GRAY, False),
    ("▸ But SLAs differ — read the docs", YELLOW, False),
    ("", WHITE, False),
    ("If you self-host (kubeadm, k3s…):", ORANGE, True),
    ("▸ Compaction: handled by kube-apiserver", LIGHT_GRAY, False),
    ("▸ Defrag: your responsibility", RED, False),
    ("", WHITE, False),
    ("Safe defrag order:", ORANGE, True),
    ("Followers first · leader last", YELLOW, False),
    ("(if defrag exceeds election timeout, a re-election may occur)", GRAY, False),
], size=16, line_spacing=1.2)
add_code_block(s, em(6.7), em(4.3), em(6.0), em(2.5),
"""# Defrag all members (run periodically)
$ etcdctl defrag \\
    --endpoints=\\
      http://localhost:2379,\\
      http://localhost:2381,\\
      http://localhost:2383

# Automate with a CronJob or
# github.com/ahrtr/etcd-defrag""", size=12)
add_notes(s, """Compaction: automatic. kube-apiserver has a built-in compaction loop — --etcd-compaction-interval, defaulting to 5 minutes. It calls etcd's compact endpoint on a timer. If you're running etcd with Kubernetes, you don't need to configure etcd-side auto-compaction — the API server handles it.

Defragmentation: not automatic. Compaction marks pages as free; defrag reclaims the disk. Nobody does it for you. The endpoint status table shows both dbSize and dbSizeInUse — a large gap between them means fragmentation has accumulated and defrag would recover significant space.

For managed Kubernetes — GKE, EKS, AKS — the cloud provider typically handles both. But verify: SLAs and behavior differ between providers.

For self-hosted Kubernetes — kubeadm, k3s, RKE — compaction is driven by kube-apiserver, defrag is yours. Follow the safe order: followers first, leader last. Defragging the leader causes a brief re-election; doing it last minimizes impact.

The etcd-defrag project by ahrtr adds pre-flight health checks before running, making automated defrag safer in production.""")

# Lease
s = std_slide("Lease: distributed locks", section_num=7)
add_multiline(s, em(0.8), em(1.6), em(11), em(4.5), [
    ("How do Kubernetes leaders work?", WHITE, True),
    ("", WHITE, False),
    ("kube-scheduler and controller-manager use etcd leases", LIGHT_GRAY, False),
    ("to elect a single active leader at a time.", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("▸ Lease = TTL-based lock", ORANGE, False),
    ("▸ If the leader doesn't renew → lease expires → new leader", LIGHT_GRAY, False),
    ("▸ Namespace: kube-system / Object: Lease", LIGHT_GRAY, False),
], size=18, line_spacing=1.3)
add_notes(s, """kube-scheduler and kube-controller-manager both run as multiple replicas for HA. But you only want one scheduler making decisions at a time. How do they coordinate?

Via etcd leases. The replica that acquires the lease is the active leader. It attempts to renew every 2 seconds (retryPeriod). If it cannot renew within 10 seconds (renewDeadline), it voluntarily releases leadership. A standby waits up to 15 seconds (leaseDuration) before forcing an acquisition. Standard distributed lock pattern.

Observe it live: kubectl get leases -n kube-system.

And this pattern is directly available to you in your own systems. If you're building a clustered Go service and need leader election, etcd gives you exactly this: create a lease, hold it, renew it, watch it expire. No external lock manager, no ZooKeeper, no Redis. The etcd client library has a built-in concurrency package that wraps this into a few lines of code. Same thing for distributed locks — acquire a lease, attach a key to it, and the key disappears automatically when you disconnect.

Here's the connection that ties everything back. That lease renewal is an etcd write. It goes through Raft, it fsyncs to WAL. If WAL fsync latency is high, lease renewals are slow. If they're slow enough, the active scheduler loses its lease even though it's completely healthy. You get a spurious control plane leader re-election, caused by a slow disk.

etcd performance affects every layer above it. Whether that layer is Kubernetes or your own application.

That's the full picture.""")

# ═══════════════════════════════════════════════════════
#  FINAL SLIDE — Takeaway
# ═══════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(s, BG_SECTION)
add_accent_bar(s, em(0), em(0), em(13.333), em(0.08))
add_text(s, em(0.8), em(0.8), em(11), em(1),
         "Takeaway", size=44, color=WHITE, bold=True)
add_accent_bar(s, em(0.8), em(1.7), em(2), em(0.06))
add_multiline(s, em(0.8), em(2.2), em(11), em(3.5), [
    ("Three things to do on Monday morning:", ORANGE, True),
    ("", WHITE, False),
    ("1.  Check compaction: is --auto-compaction configured?", WHITE, False),
    ("", WHITE, False),
    ("2.  Measure disk latency: p99 WAL fsync < 10ms?", WHITE, False),
    ("", WHITE, False),
    ("3.  Test the restore: is the last snapshot valid?", WHITE, False),
], size=22, line_spacing=1.3)
add_text(s, em(0.8), em(5.8), em(11), em(0.5),
         "etcd is not magic. It's engineering. Treat it like the critical database it is.",
         size=20, color=YELLOW, bold=True)
add_text(s, em(0.8), em(6.5), em(11), em(0.5),
         "github.com/etcd-io/etcd  ·  etcd.io/docs",
         size=16, color=GRAY)
add_notes(s, """Three concrete actions. Monday morning.

One: check whether --auto-compaction-mode and --auto-compaction-retention are set on your etcd cluster. This is the single highest-leverage change you can make today. If they're not there, add them.

Two: pull up etcd_disk_wal_fsync_duration_seconds p99 in your monitoring right now. Is it under 10ms? If it's above, you have an active problem — disk pressure that is silently degrading your cluster's stability.

Three: restore a snapshot. Not "verify backups are running" — actually restore one to a test environment and confirm the data is there. If you've never done it, you don't have a disaster recovery plan.

And if you're building distributed systems: etcd is not just Kubernetes plumbing. A strongly consistent watch-based store with leases and transactions solves a class of coordination problems that's very hard to get right from scratch — distributed config, leader election, service discovery. The client library is excellent, the API is simple, and you now know how it works under the hood.

etcd is not magic. It's a well-engineered distributed system with well-understood failure modes. Now you understand them.

Thank you.""")

# ═══════════════════════════════════════════════════════
#  SLIDE Q&A
# ═══════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(s, BG_DARK)
add_text(s, em(0.8), em(2.5), em(11.5), em(1.5),
         "Questions?", size=60, color=WHITE, bold=True)
add_accent_bar(s, em(0.8), em(4.0), em(2), em(0.06))
add_text(s, em(0.8), em(4.4), em(11.5), em(0.6),
         "Nicola Racco  ·  CoNDENSE.tech",
         size=18, color=GRAY)
add_notes(s, """Thank you! Happy to take questions.

Slides and demo code — including the docker-compose.yaml — are at the link on screen. You can also find me at condense.tech or look up CoNDENSE.tech.

[Prepared questions:]

Q: What version should I run?
A: Latest stable in the 3.6.x line. 3.6 has significant stability and performance improvements over 3.5. Always read the migration notes before a minor version upgrade.

Q: Can I run etcd in a pod?
A: Possible, but not recommended for production. etcd needs predictable disk and network latency. Pods can be rescheduled, resource-contended, or move between nodes. Static pods on dedicated nodes, or external etcd on dedicated VMs, are the production patterns.

Q: How does this relate to managed Kubernetes?
A: With EKS, GKE, AKS — the control plane etcd is managed by the cloud provider. The failure modes still exist; they're just someone else's problem to respond to. Understanding them helps you read provider incident post-mortems intelligently, and evaluate managed vs self-hosted.

Q: Is there a managed etcd service outside Kubernetes?
A: Not a widely used one. etcd's adoption is almost entirely driven by Kubernetes. For strongly consistent distributed KV in your own application, etcd works well, but Consul and cloud-native equivalents are also worth evaluating.""")

# ═══════════════════════════════════════════════════════
#  SAVE
# ═══════════════════════════════════════════════════════
output = "etcd101_codemotion_2026.pptx"
prs.save(output)
print(f"✅ Presentation saved: {output}")
print(f"   {len(prs.slides)} slides generated")
