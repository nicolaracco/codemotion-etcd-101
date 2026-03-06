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
        p.text = line
        p.font.size = Pt(size)
        p.font.color.rgb = GREEN
        p.font.name = "Cascadia Code"
        p.font.bold = False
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
         "[Your name]  ·  [Your role]  ·  [Company]", size=18, color=LIGHT_GRAY)
add_notes(s, """Good morning everyone, welcome to Etcd 101: the parts they don't teach you. My name is [name], I'm [role] at [company].

Today we're going to go deep on etcd — not the happy path you find in tutorials, but the real operational knowledge you need when things get hard in production.

This talk has live demos throughout. We'll be running real commands against a real etcd cluster, and everything you see here you can reproduce on your laptop tonight.

By the end you'll have the mental model and the toolkit to treat etcd like the critical database it is. Let's go.""")

# ═══════════════════════════════════════════════════════
#  SLIDE 2 — Icebreaker: misconceptions
# ═══════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(s, BG_DARK)
add_accent_bar(s, em(0), em(0), em(13.333), em(0.06))
add_text(s, em(0.8), em(0.2), em(11), em(0.8),
         "The parts they teach you", size=32, color=WHITE, bold=True)
add_text(s, em(0.8), em(0.9), em(11), em(0.4),
         "a quick tour of the internet's etcd wisdom", size=16, color=GRAY)

myths = [
    '"Don\'t use etcd. Just use Postgres."',
    '"etcd is just a distributed key-value store — how hard can it be?"',
    '"3 replicas means 3 backups. You don\'t need snapshots."',
    '"Kubernetes handles etcd for you."',
    '"Just bump --quota-backend-bytes to 8 GB. Problem solved."',
    '"etcd is slow. Put Redis in front of it."',
    '"More etcd nodes = more performance."',
]
y = em(1.55)
row_h = em(0.72)
for myth in myths:
    # Red cross
    add_text(s, em(0.55), y, em(0.45), row_h, "✕", size=18, color=RED, bold=True)
    # Myth text
    add_text(s, em(1.1), y, em(11.8), row_h, myth, size=17, color=LIGHT_GRAY)
    y += row_h

add_notes(s, """Before we dive in, let's do a quick poll of the collective wisdom the internet has to offer on etcd.

[Read each one out loud, pause for effect.]

"Don't use etcd, just use Postgres." — I've seen this on Hacker News, Reddit, and various blog posts. It usually comes from someone who hit the 2GB limit, didn't understand compaction, and decided the tool was broken.

"It's just a distributed key-value store, how hard can it be?" — Famous last words. We'll be answering this for the next 45 minutes.

"3 replicas means 3 backups. You don't need snapshots." — This one is dangerous. Replication protects against node failures. It does NOT protect against data corruption, accidental deletes, or human error. The corrupted data replicates perfectly to all 3 nodes.

"Kubernetes handles etcd for you." — True for managed clusters, to an extent. But when managed etcd is unavailable, you're expected to know what to do. And if you self-host, you're fully on your own.

"Just bump the quota to 8 GB." — Treating a symptom. The database is growing because compaction isn't configured. Making the bucket bigger just delays the explosion.

"etcd is slow, put Redis in front of it." — Redis gives no durability or consistency guarantees. etcd's job is exactly to be the authoritative source of truth. You can't cache that.

"More nodes = more performance." — Actually the opposite. Every write must be acknowledged by a majority. Adding nodes means more nodes must acknowledge each write. More nodes = more latency per write for the Raft round trip.

All of these are things we'll fix today. Let's build the real mental model.""")

# ═══════════════════════════════════════════════════════
#  SLIDE 2 — Agenda
# ═══════════════════════════════════════════════════════
s = std_slide("Agenda", section_num=0)
items = [
    "01  Etcd: the right mental model",
    "02  Revisions and compaction",
    "03  Write amplification and performance",
    "04  Leader election and quorum",
    "05  Backup, Restore and Disaster Recovery",
    "06  Troubleshooting toolkit",
    "07  How Kubernetes uses etcd",
]
add_multiline(s, em(0.8), em(1.6), em(8), em(5),
              [(item, LIGHT_GRAY, False) for item in items],
              size=22, line_spacing=1.8)
add_text(s, em(9), em(5.5), em(4), em(0.6),
         "45 min  ·  Live Coding  ·  Advanced", size=14, color=ORANGE)
add_notes(s, """Here's our roadmap for the next 45 minutes.

We start by building the right mental model of what etcd actually is under the hood — Raft, BoltDB, the WAL. Then we cover the operational topics that bite people in production: revisions and compaction, write amplification, quorum and failure modes, backup and disaster recovery, and a troubleshooting toolkit you can use immediately.

We close with how Kubernetes specifically uses etcd — and it will make much more sense once you understand the fundamentals.

Every section has live demos. We'll be running real commands, not watching screenshots.""")

# ═══════════════════════════════════════════════════════
#  SLIDE 3 — What is etcd?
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
], size=18, line_spacing=1.2)
add_code_block(s, em(7.2), em(1.6), em(5.3), em(3),
"""# The etcd data model
$ etcdctl put /config/db "postgres"
OK

$ etcdctl get /config/db
/config/db
postgres

$ etcdctl watch /config/db
# streams every change in real time""", size=13)
add_notes(s, """Before we get into the internals, let's make sure we have a shared definition.

etcd is a distributed, reliable key-value store. But what does that actually mean? Four things are fundamental.

Strong consistency: when you read a key, you always get the latest committed value. No stale reads, no eventual consistency. This is a deliberate design choice that costs performance but makes reasoning about state simple.

Watch: you can subscribe to any key or key prefix and receive real-time push notifications when something changes. This is not polling — it's a gRPC stream.

Leases: you can attach a TTL to a key. If nobody renews the lease before it expires, the key disappears. This is how distributed locks work.

Transactions: compare-and-swap semantics. You can say "set this key to X, but only if it currently has value Y". Atomic and safe across a distributed cluster.

On the right you can see the three most important operations: put, get, and watch. Simple API, powerful guarantees.""")


# ═══════════════════════════════════════════════════════
#  SECTION 1 — The right mental model
# ═══════════════════════════════════════════════════════
s = section_slide("Etcd: the right mental model", 1, "It's not \"just a key-value store\"")
add_notes(s, """Section 1: The right mental model.

This is the foundation everything else builds on today. I've talked to many engineers who treat etcd as a black box — "it's just the thing Kubernetes uses to store stuff". That mental model will fail you in production.

So let's open the box and understand what's actually inside.""")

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
add_notes(s, """Inside etcd there are three layers that work together.

First, the Write-Ahead Log — the WAL. Every write operation is first appended to this log and flushed to disk with fsync before anything else happens. This is what makes etcd durable. If the process crashes immediately after a write, the WAL ensures nothing is lost.

Second, BoltDB — the persistent storage backend. This is a B+ tree embedded database that stores the actual key-value data, with full revision history. We'll dedicate a slide to BoltDB in a moment.

Third, an in-memory index — a sorted tree structure that maps each key to its current revision, enabling fast lookups without hitting disk for every read.

These three components, orchestrated by Raft consensus across multiple nodes, are what make etcd both fast and reliable. The flow is: client request arrives at the leader, gets written to WAL, replicated to followers via Raft, then committed to BoltDB once a majority acknowledges it.""")

# Resource sizing
s = std_slide("Resource sizing for etcd", section_num=1)
add_multiline(s, em(0.8), em(1.6), em(11.5), em(5.2), [
    ("CPU  ·  2–4 cores", ORANGE, True),
    ("etcd is not CPU-bound — invest the budget in disk quality instead", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Memory  ·  RAM ≥ DB size", ORANGE, True),
    ("BoltDB uses mmap — the whole DB should fit in the OS page cache", LIGHT_GRAY, False),
    ("8 GB minimum · 16 GB for busy clusters", GRAY, False),
    ("", WHITE, False),
    ("Disk  ·  Local SSD or NVMe only", ORANGE, True),
    ("No NFS, no shared volumes, no EBS gp2 — variable latency kills heartbeats", RED, True),
    ("p99 WAL fsync < 10ms  ·  run  etcdctl check perf  before going to prod", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Network  ·  latency matters more than bandwidth", ORANGE, True),
    ("Raft entries are small — minimize round-trip time between members", LIGHT_GRAY, False),
    ("Cross-AZ: tune  --heartbeat-interval  and  --election-timeout", GRAY, False),
], size=17, line_spacing=1.3)
add_notes(s, """Under-provisioning etcd is one of the most common sources of subtle production problems. Let's go through each resource.

CPU: etcd is not CPU-bound. 2 to 4 cores is plenty even for very active clusters. Don't over-spend here — put the budget into disk quality instead.

Memory: BoltDB uses memory-mapped I/O. Reads are served from the OS page cache without system calls — fast and efficient, as long as the database fits in RAM. The rule of thumb: RAM should be at least the size of your BoltDB file. If your DB is 2 GB and you have 4 GB of RAM, the OS will start evicting pages under load and reads become disk reads. 8 GB is a safe floor.

Disk: this is where you must not compromise. Local SSD or NVMe only. Network-attached storage — NFS, iSCSI, or cloud block storage with variable latency like EBS gp2 — will periodically spike to 50–100ms fsync times. That's enough to miss a heartbeat and trigger a leader election. The WAL fsync p99 must stay under 10ms. Run etcdctl check perf on every new cluster before you put load on it.

Network: Raft log entries are small, so raw bandwidth isn't the concern. Round-trip latency between members must be predictable. Co-locate etcd nodes in the same data center or availability zone when possible. Cross-AZ deployments are supported, but you need to increase the heartbeat interval and election timeout to account for the higher round-trip — otherwise you'll see spurious elections.""")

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
add_notes(s, """Raft is the consensus algorithm that keeps all etcd nodes in sync. You don't need to know every implementation detail, but you need this mental model.

Leader Election: at any moment, exactly one node is the leader. The leader sends heartbeats to all followers at regular intervals. If a follower doesn't hear a heartbeat within the election timeout — typically 100 to 500 milliseconds — it assumes the leader is dead and starts a new election. Whoever wins the election becomes the leader for a new "term".

Log Replication: all writes go through the leader. The leader appends the operation to its local log, broadcasts it to all followers, and only commits the operation once a majority — the quorum — has acknowledged receipt. This is what guarantees consistency.

Safety: the design guarantees there can never be two leaders active in the same term. The log is always consistent across the majority of nodes. Even if a leader crashes mid-write, the cluster will converge on a consistent state.

This is what makes etcd's strong consistency guarantees possible. Every operation is serialized through a single leader, validated by a majority.""")

# BoltDB in 60 seconds
s = std_slide("BoltDB in 60 seconds", section_num=1)
add_multiline(s, em(0.8), em(1.6), em(6.5), em(5), [
    ("Embedded B+ tree", ORANGE, True),
    ("Pure Go · no external process · lives inside etcd as a single file", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Memory-mapped I/O", ORANGE, True),
    ("Pages read directly from disk via mmap · OS manages the page cache", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Serialized writes", ORANGE, True),
    ("One write transaction at a time · concurrent reads never block writes", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Buckets", ORANGE, True),
    ("Namespaces for keys · etcd uses separate buckets for keys, revisions, leases", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Range scan efficiency", ORANGE, True),
    ("Leaf nodes are sorted and linked → /prefix queries walk linearly after O(log n) lookup", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Page-split fragmentation", ORANGE, True),
    ("B+ tree self-balances on insert; freed pages don't shrink the file → defrag needed", LIGHT_GRAY, False),
], size=16, line_spacing=1.2)
add_code_block(s, em(7.4), em(1.6), em(5.1), em(3),
"""# The db file on disk
/var/lib/etcd/member/snap/db

# Inside the container:
$ docker exec etcd1 sh -c \\
  'ls -lh /etcd-data/member/snap/db'

-rw------- 1 root root 20.0K db""", size=13)
add_notes(s, """Now let's talk about BoltDB, because it's the component that causes most of the operational surprises in production.

BoltDB is an embedded B+ tree database, written in pure Go. It runs inside the etcd process — no separate database server, no TCP socket. It stores everything in a single file on disk. This is important: when you back up etcd, you're essentially backing up this file.

It uses memory-mapped I/O: the OS maps the database file directly into virtual memory, so read operations can happen without system calls once pages are cached. The OS manages what's in memory and what's on disk.

Writes are serialized. Only one write transaction can be in flight at a time. This isn't a limitation in practice because Raft already serializes all writes through the leader anyway.

Buckets are namespaces for keys. etcd uses different buckets to organize data internally — keys, revisions, leases.

In a moment we'll spin up our cluster and you'll be able to see this file live. But first — let's set up the lab.""")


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
add_code_block(s, em(0.8), em(5.5), em(11.5), em(1.6),
"""$ etcdctl version   # API version: 3.x""", size=14)
add_notes(s, """Now that you have the mental model, let's build the cluster we'll use for all the demos.

You do not need a Kubernetes cluster. You don't need cloud infrastructure. Everything runs on your laptop with two tools: Docker Desktop and etcdctl.

If you have Homebrew, one command installs etcdctl: brew install etcd.

[Run: etcdctl version]

Good. API version 3. That's all we need on the tools side.""")

# ═══════════════════════════════════════════════════════
#  SLIDE — Lab Setup: Docker Compose cluster
# ═══════════════════════════════════════════════════════
s = std_slide("Lab Setup — 3-node etcd cluster", section_num=0)
add_code_block(s, em(0.8), em(1.5), em(6.3), em(5.2),
"""# docker-compose.yaml (same block × 3)
services:
  etcd1:
    image: quay.io/coreos/etcd:v3.5.21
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
$ export ETCDCTL_API=3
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
add_notes(s, """Three etcd nodes, three Docker containers, three exposed ports. Each node knows about the other two via the --initial-cluster flag — this is how Raft peers bootstrap.

No TLS for the lab. In production you'd use mutual TLS, but HTTP keeps the demo commands clean.

[Run: docker compose up -d]

[Run: export ETCDCTL_API and ETCDCTL_ENDPOINTS]

[Run: etcdctl endpoint health]

Three healthy nodes. Now let's immediately connect what we just learned about Raft and BoltDB to what we can observe on this cluster.""")

# Demo: Getting to know our cluster
s = std_slide("Getting to know our cluster", section_num=1, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(11.5), em(4.5),
"""$ etcdctl endpoint status --write-out=table

+----------------+------------------+---------+---------+-----------+...
|    ENDPOINT    |        ID        | VERSION | DB SIZE | IS LEADER |...
+----------------+------------------+---------+---------+-----------+...
| 127.0.0.1:2379 | 8e9e05c52164694d |  3.5.x  |  20 kB  |   true    |...
| 127.0.0.1:2380 | ...              |  3.5.x  |  20 kB  |   false   |...
| 127.0.0.1:2381 | ...              |  3.5.x  |  20 kB  |   false   |...
+----------------+------------------+---------+---------+-----------+...

# Observe: leader, raft term, raft index, db size""", size=13)
add_notes(s, """Let's run our first real demo. etcdctl endpoint status with table output gives us a complete picture of the cluster state.

For each node we see: its unique member ID, the etcd version, the database size in bytes, and critically — which node is the current leader.

The full output also includes the Raft term and the Raft index. The term tells us how many leader elections have happened since the cluster was created — it starts at 1 and increments every time a new leader is elected. The index tells us how many entries are in the Raft log — how many operations have been committed.

These two numbers are your first diagnostic signals when something feels wrong. A rapidly incrementing term means frequent leadership changes. A large index divergence between nodes means one node is lagging.

[Run: etcdctl endpoint status --write-out=table]

Notice the DB SIZE column. Right now it's around 20KB — a fresh cluster. We're going to watch that number grow in a very surprising way in the next section.""")

# ═══════════════════════════════════════════════════════
#  SECTION 2 — Revisions and Compaction
# ═══════════════════════════════════════════════════════
s = section_slide("Revisions and Compaction", 2, "The problem nobody explains to you")
add_notes(s, """Section 2: Revisions and Compaction.

This is the section that has saved — or could have saved — many production incidents. The 2GB disk alarm that takes down a Kubernetes cluster. The etcd that silently grows until it stops accepting writes.

It all comes back to not understanding how etcd actually stores data. And it's not what most people think.""")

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
_dline(s, 7.10, 3.78, 12.30, 3.78, RED)

# Current revision row
_dbox(s, 7.30, 3.85, 4.80, 0.60, "rev 102     \"v3\"   ★", DARK_GREEN, GREEN, size=12)

# Annotations below
add_multiline(s, em(7.10), em(5.00), em(5.20), em(1.10), [
    ("All 3 exist until compacted", RED, True),
    ("red line = compact(102) boundary", RED, False),
    ("etcdctl defrag  reclaims disk after compact", LIGHT_GRAY, False),
], size=11, line_spacing=1.4)
add_notes(s, """Here's the core concept that surprises almost everyone: etcd is not a simple key-value store where writing a key overwrites the previous value.

etcd is an MVCC store — Multi-Version Concurrency Control. Every single write operation increments a global counter called the revision. And etcd retains every historical version of every key in BoltDB.

When you write the same key three times, all three versions exist simultaneously in the database. rev 100, rev 101, rev 102 — all present, all queryable. You can say "give me the value of /mykey as it was at revision 101" and etcd will answer.

This is what makes the Watch API so powerful — you can say "watch this prefix starting from revision 50" and catch up on every event you missed while your client was disconnected.

But here's the operational implication: those three writes don't overwrite each other. They accumulate. The database grows with every write, forever, until you compact it.

Think about Kubernetes: hundreds of controllers constantly reconciling objects, updating status fields, incrementing resource versions. The revision counter never stops. The database never stops growing.""")

# Demo: DB growth
s = std_slide("Watch the DB grow", section_num=2, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(11.5), em(4.5),
"""# Initial state
$ etcdctl endpoint status --write-out=json | jq '.[] | .Status.dbSize'
20480

# Write the same key 10,000 times
$ for i in $(seq 1 10000); do
    etcdctl put /demo/key "value-$i"
  done

# State after
$ etcdctl endpoint status --write-out=json | jq '.[] | .Status.dbSize'
2621440   # ~2.5 MB for ONE key!

# 10,000 revisions all retained""", size=13)
add_notes(s, """Let me make this visceral with a demo.

We start with our fresh cluster — database size is about 20 kilobytes.

Now I'm going to write the same single key ten thousand times. Same key, different values. Nothing exotic.

[Run the for loop — this takes about 30 seconds]

Now let's check the database size again.

[Run: etcdctl endpoint status]

Two and a half megabytes. For a single key. Ten thousand revisions, all retained.

Now scale this up to Kubernetes. A production cluster might have hundreds of objects being reconciled every second. Controllers updating status fields. Pods being scheduled. HPA adjusting replica counts. Each of those is another revision being appended to BoltDB.

Without compaction, etcd will grow until it hits its quota and refuses all writes. And that quota is 2 gigabytes by default.""")

# Compaction + Defrag
s = std_slide("Compaction ≠ Defragmentation", section_num=2, is_demo=True)
add_multiline(s, em(0.8), em(1.6), em(5.5), em(2.5), [
    ("Compaction", ORANGE, True),
    ("Removes old revisions from the logical DB", LIGHT_GRAY, False),
    ("BUT does not free disk space", RED, True),
    ("", WHITE, False),
    ("Defragmentation", ORANGE, True),
    ("Recompacts the BoltDB file", LIGHT_GRAY, False),
    ("Frees the actual space", GREEN, True),
], size=18, line_spacing=1.2)
add_code_block(s, em(7), em(1.6), em(5.5), em(4),
"""# 1. Compact up to current revision
$ REV=$(etcdctl endpoint status \\
  --write-out=json | \\
  jq '.[0].Status.header.revision')
$ etcdctl compact $REV

# DB size: still ~2.5 MB!

# 2. Defrag
$ etcdctl defrag

# DB size: ~25 KB ✓""", size=13)
add_notes(s, """This is one of the most common misconceptions I encounter. People run compaction expecting the disk usage to drop — and it doesn't. Let me explain why.

Compaction removes old revisions from etcd's logical view. After compaction, you can no longer query historical revisions below the compaction point. They're gone from etcd's perspective.

But BoltDB still holds the physical space on disk. It marks those pages as free — available for reuse — but the file on disk doesn't shrink. The OS still sees the same file size.

To actually reclaim the disk space, you need a second operation: defragmentation. Defrag rewrites the entire BoltDB file from scratch, only including the live data. The result is a compact file containing just the current state.

[Run: compact and then check size — still 2.5MB]
[Run: defrag and check size — drops to ~25KB]

Two separate operations, both required. Remember this. Many people run compaction and think they're done.

The production fix: set auto-compaction in your etcd flags. --auto-compaction-mode=periodic with --auto-compaction-retention=1h will automatically compact every hour, keeping your database size bounded.""")

# Real scenario: 2GB limit
s = std_slide("Real scenario: the 2 GB limit", section_num=2)
add_multiline(s, em(0.8), em(1.6), em(11), em(5), [
    ("etcd has a default hard limit: --quota-backend-bytes = 2 GB", RED, True),
    ("", WHITE, False),
    ("What happens when you reach it:", WHITE, False),
    ("", WHITE, False),
    ("1. etcd triggers the NOSPACE alarm", YELLOW, False),
    ("2. The cluster goes into READ-ONLY mode", RED, True),
    ("3. All writes are rejected — clients get an error", LIGHT_GRAY, False),
    ("4. Any system backed by etcd stops functioning", LIGHT_GRAY, False),
    ("5. General panic", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Prevention: --auto-compaction-mode=periodic", GREEN, False),
    ("                  --auto-compaction-retention=5m", GREEN, False),
], size=18, line_spacing=1.2)
add_notes(s, """This is a real incident scenario that has taken down production clusters. I want you to leave this room knowing exactly what happens.

etcd has a default storage quota of 2 gigabytes, controlled by the --quota-backend-bytes flag. When the BoltDB file reaches this size, etcd triggers an internal alarm called NOSPACE and immediately switches the entire cluster to read-only mode.

From that moment: no writes. Anywhere. Every PUT, every DELETE, every lease renewal — all rejected with an error. Any system that depends on etcd for writes stops working.

The recovery procedure — compact, defrag, disarm alarm, restart — takes time. Time you don't want to spend at 3am with a production system down.

The prevention is two lines in your etcd configuration:
--auto-compaction-mode=periodic
--auto-compaction-retention=5m

This tells etcd to automatically compact every 5 minutes, keeping only the last 5 minutes of revision history. Your database stays small. You never hit the quota. Add these flags today if they're not already there.""")

# ═══════════════════════════════════════════════════════
#  SECTION 3 — Write Amplification
# ═══════════════════════════════════════════════════════
s = section_slide("Write Amplification and Performance", 3, "Where latency hides")
add_notes(s, """Section 3: Write Amplification and Performance.

You've probably heard that etcd is sensitive to disk I/O. Now we're going to understand exactly why — down to the number of fsyncs — and what specific numbers to watch in your monitoring.""")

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
_wp_ldr = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, em(3.15), em(2.65), em(4.60), em(3.05))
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
_dbox(s, 9.00, 3.52, 2.90, 0.72, "FOLLOWER A", BLUE_BOX, WHITE, size=12, bold=True)
_dbox(s, 9.00, 5.02, 2.90, 0.72, "FOLLOWER B", BLUE_BOX, WHITE, size=12, bold=True)

# ③ Raft arrows: leader right → followers
_dline(s, 7.75, 4.075, 9.00, 3.88, YELLOW)
_dline(s, 7.75, 4.075, 9.00, 5.38, YELLOW)

# Bottom insight
add_multiline(s, em(0.80), em(6.10), em(11.50), em(0.55), [
    ("Two fsyncs per write: ② WAL fdatasync + ⑤ BoltDB commit  —  disk latency is paid TWICE", YELLOW, True),
], size=13, line_spacing=1.2)
add_notes(s, """Let's trace exactly what happens when a client writes a single key. I want you to count the disk operations.

Step one: the client sends the write request to the leader. If the client connects to a follower, the follower proxies it to the leader.

Step two: the leader appends the entry to its Write-Ahead Log and calls fdatasync. It waits — blocking — for the OS to confirm the data is physically written to disk. Not in the page cache. On the actual storage device.

Step three: while waiting for its own fsync, the leader also sends the log entry to all followers in parallel.

Step four: once a majority of nodes have written the entry to their own WALs and acknowledged it, the entry is committed.

Step five: the committed entry is applied to BoltDB. BoltDB writes its pages and calls its own fsync.

Count the fsyncs: two per write. The WAL sync, and the BoltDB backend commit sync. Disk latency is paid twice on every single write operation.

This is why etcd is extremely sensitive to disk performance, and why you should never run etcd on a shared disk with variable latency, or on a network-attached volume that can spike.""")

# Benchmark
s = std_slide("Cluster benchmark", section_num=3, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(5.8), em(4.5),
"""# 1. Baseline
$ etcdctl check perf --load="s"
PASS: Throughput is 150 writes/s
PASS: Slowest request took 0.05s

# 2. Simulate a slow disk on the leader:
#    saturate disk with continuous fsynced writes
$ docker exec -d etcd1 sh -c \\
  'while true; do dd if=/dev/zero \\
   of=/etcd-data/filler bs=1M \\
   count=50 conv=fdatasync 2>/dev/null; done'

# 3. Re-run benchmark under disk pressure
$ etcdctl check perf --load="s"
FAIL: Throughput is 12 writes/s
FAIL: Slowest request took 1.23s""", size=12)
add_code_block(s, em(6.8), em(1.6), em(5.8), em(2.0),
"""# 4. Clean up — restart leader
$ docker compose restart etcd1
# cluster stabilises in ~2s""", size=13)
add_multiline(s, em(6.8), em(3.9), em(5.8), em(2.5), [
    ("What you'll observe:", ORANGE, True),
    ("▸ WAL fsync p99 spikes above 10ms", LIGHT_GRAY, False),
    ("▸ Leader elections increase", LIGHT_GRAY, False),
    ("▸ Writes slow down or time out", LIGHT_GRAY, False),
    ("▸ Cluster recovers as soon as dd stops", GREEN, False),
], size=16, line_spacing=1.3)
add_notes(s, """etcdctl check perf is our first measurement tool. Let's run it clean first to establish a baseline.

[Run: etcdctl check perf --load="s"]

Small load, 50 concurrent clients, 60 seconds. On our Docker setup we won't get production NVMe numbers, but the shape of the output — throughput and tail latency — is what matters.

Now let's make the disk slow. We'll simulate disk pressure by running dd inside the leader container. The dd command writes zeros to a file on the same disk etcd uses, with conv=fdatasync — which forces an actual fsync after every 1MB block. This competes directly with etcd's WAL fsyncs for disk write throughput. No special tools, no kernel modules — just dd, which is always available in minimal containers.

[Run: docker exec -d etcd1 sh -c 'while true; do dd if=/dev/zero of=/etcd-data/filler bs=1M count=50 conv=fdatasync 2>/dev/null; done']

Now re-run the benchmark.

[Run: etcdctl check perf --load="s"]

Throughput collapses. Tail latency spikes. If you watch endpoint status while this runs, you'll see the raft term increment — the followers are timing out the leader and calling elections.

The moment you restart the leader container, the dd process dies, disk pressure vanishes, and the cluster stabilises. This is why every etcd runbook says: isolate etcd disk from everything else.

[Run: docker compose restart etcd1]""")


# Disk health
s = std_slide("Diagnosing disk health live", section_num=3, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(5.8), em(3.8),
"""# Quick write latency check
$ time etcdctl put /test "probe"
real    0m0.004s  # 4ms → disk OK

# Read fsync histogram from /metrics
$ curl -s http://localhost:2381/metrics \\
    | grep wal_fsync_duration_seconds_sum

# Simulate disk pressure (dd competes with fsyncs)
$ docker exec -d etcd1 sh -c \\
  'while true; do dd if=/dev/zero \\
   of=/etcd-data/filler bs=1M \\
   count=50 conv=fdatasync 2>/dev/null; done'
# → re-run time etcdctl put and observe spike
# → docker compose restart etcd1  to recover""", size=13)
add_multiline(s, em(6.8), em(1.6), em(6.0), em(2.3), [
    ("Disk type                  Typical fsync latency", ORANGE, True),
    ("Local NVMe               0.1 - 1 ms", GREEN, False),
    ("Local SSD                  1 - 5 ms", GREEN, False),
    ("EBS gp3 / PD SSD         5 - 15 ms", YELLOW, False),
    ("EBS gp2 / HDD            15 - 100 ms", RED, False),
], size=16, line_spacing=1.3, font_name="Cascadia Code")
add_multiline(s, em(6.8), em(4.1), em(6.0), em(2.8), [
    ("Never run etcd on:", RED, True),
    ("▸ Network-attached storage (NFS, iSCSI)", LIGHT_GRAY, False),
    ("▸ EBS gp2 — unpredictable burst credit system", LIGHT_GRAY, False),
    ("▸ Any HDD (fsync latency too high)", LIGHT_GRAY, False),
    ("▸ A shared disk with other high-I/O workloads", LIGHT_GRAY, False),
], size=15, line_spacing=1.3)
add_notes(s, """Let me show you how to check disk health on a live cluster — without injecting anything.

The /metrics endpoint on each etcd node exposes all Prometheus metrics directly over HTTP. You can curl it and grep for the WAL fsync duration histogram. In production you'd have Prometheus scraping this automatically and a Grafana dashboard showing the p99 trend over time.

A quick and dirty spot check: time a single write. If it takes under 10ms, your disk is responding correctly. If it takes 50ms or more, you have a problem.

etcdctl check perf runs a 60-second write load test and gives you a structured pass/fail with throughput and latency percentiles. Run this on every new cluster before you put workload on it.

The two critical thresholds to memorize: WAL fsync p99 below 10ms (above this → heartbeat risk → leader elections), backend commit p99 below 25ms.

The disk type table shows what you can realistically expect. NVMe: sub-millisecond, perfect. Local SSD: 1-5ms, fine. EBS gp3: 5-15ms, acceptable if conditions are good. EBS gp2: completely unpredictable due to the burst credit system. During a burst credit drain — which happens exactly when your cluster is under load — latency can spike to 100ms or more. This will cause a leader election. If you're running etcd on gp2 and seeing frequent leader changes, check the burst credit balance.

The biggest operational mistake: running etcd on network-attached storage. Any shared storage with variable latency will cause periodic heartbeat failures and cluster instability.""")

# ═══════════════════════════════════════════════════════
#  SECTION 4 — Leader election and quorum
# ═══════════════════════════════════════════════════════
s = section_slide("Leader Election and Quorum", 4, "When the cluster \"freezes\"")
add_notes(s, """Section 4: Leader Election and Quorum.

We've seen what happens when the leader slows down due to disk issues. Now let's talk about what happens when nodes disappear entirely — and the math that determines whether your cluster survives.""")

# Quorum
s = std_slide("Quorum: the math of fault tolerance", section_num=4)
add_multiline(s, em(0.8), em(1.6), em(5.5), em(5), [
    ("Quorum = ⌊n/2⌋ + 1", ORANGE, True),
    ("", WHITE, False),
    ("Nodes    Quorum    Fault Tolerance", WHITE, True),
    ("  1        1           0", RED, False),
    ("  2        2           0", RED, False),
    ("  3        2           1  ← sweet spot", GREEN, False),
    ("  5        3           2", GREEN, False),
    ("  7        4           3", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Why not 4 or 6 nodes?", YELLOW, True),
    ("Same tolerance as 3 and 5,", LIGHT_GRAY, False),
    ("but more replication overhead", LIGHT_GRAY, False),
], size=18, line_spacing=1.2)
# ── Diagram: 3 nodes with quorum (right column, triangle layout) ──
# Connections first (so node boxes render on top)
_dline(s, 9.75, 3.10, 8.15, 4.30, GRAY)   # etcd1 → etcd2
_dline(s, 9.75, 3.10, 11.35, 4.30, GRAY)  # etcd1 → etcd3
_dline(s, 9.05, 4.60, 10.45, 4.60, GRAY)  # etcd2 — etcd3

# Leader node (top of triangle)
_dbox(s, 8.85, 2.50, 1.80, 0.60, "etcd1", ORANGE, WHITE, size=13, bold=True)
add_text(s, em(8.80), em(3.12), em(1.90), em(0.32), "LEADER", size=10, color=ORANGE, bold=True, align=PP_ALIGN.CENTER)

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
add_notes(s, """Quorum is simple math: you need more than half the nodes to agree on any operation. Floor of n/2, plus 1.

For a 3-node cluster, quorum is 2. You can lose 1 node and still have 2 nodes that can agree. Writes continue.

For a 5-node cluster, quorum is 3. You can lose 2 nodes. Still operational.

The sweet spot for most production deployments is 3 nodes. You get fault tolerance against a single node failure — which covers most real-world scenarios: planned maintenance, rolling upgrades, a bad disk, a network partition. And you only pay the overhead of replicating to 2 other nodes.

The classic question: why not 4 nodes? Because with 4 nodes, quorum is still 3 — you can only lose 1 node. Same fault tolerance as 3 nodes, but you're paying to replicate to 3 additional nodes instead of 2. Even numbers don't give you better fault tolerance for the same quorum size.

5 nodes makes sense if you need to tolerate 2 simultaneous failures — for example, if you have nodes across 3 availability zones and you want to survive losing a whole AZ. But 3 is right for most use cases.""")

# Demo: kill a node
s = std_slide("Losing a node", section_num=4, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(11.5), em(4.5),
"""# Initial state: 3 healthy nodes
$ etcdctl endpoint health --cluster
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
add_notes(s, """Let's kill the leader and see what happens. This is the scenario you get with a rolling restart, a node crash, or an AZ failure.

[Run: etcdctl endpoint health — confirm all 3 healthy]

[Run: docker stop etcd1 — this is currently the leader]

Now let's immediately run endpoint status and watch what happens.

[Run: etcdctl endpoint status --write-out=table repeatedly]

Within about one second — the election timeout — one of the two remaining nodes calls an election, gets a vote from the other, and becomes the new leader. The Raft term increments by 1.

Let's verify writes still work.

[Run: etcdctl put /test "still working"]

The cluster self-healed. We still have quorum with 2 out of 3 nodes. Clients experience a brief blip during the election — maybe 500ms to 1 second — and then everything continues normally.

This is Raft working as designed. Now let's see what happens when we don't have quorum.""")

# Demo: lose quorum
s = std_slide("Losing quorum", section_num=4, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(11.5), em(2.5),
"""# Kill 2 out of 3 nodes
$ docker stop etcd1 etcd2

# Attempt a write
$ etcdctl put /test "hello"
# Error: etcdserver: request timed out

# The cluster is ALIVE but read-only""", size=13)
add_multiline(s, em(0.8), em(4.5), em(11), em(2.5), [
    ("Without quorum:", RED, True),
    ("▸ Linearizable reads fail", LIGHT_GRAY, False),
    ("▸ Writes are impossible", LIGHT_GRAY, False),
    ("▸ Every client depending on etcd gets errors", LIGHT_GRAY, False),
    ("▸ All watchers stop receiving events", LIGHT_GRAY, False),
], size=18, line_spacing=1.2)
add_notes(s, """Now let's do something more dramatic. We still have etcd1 down. Let's also kill etcd2.

[Run: docker stop etcd2]

We now have a single surviving node — etcd3 — with no quorum.

[Run: etcdctl put /test "hello"]

Request timed out. The cluster refuses to commit the write.

The surviving node is running. It's healthy in the sense that the process is alive. But it knows it cannot reach a majority of the cluster, so it refuses to commit any writes. It doesn't know whether the other nodes have crashed, or whether it's the one that's network-partitioned. By refusing writes, it prevents split-brain scenarios where two isolated groups of nodes could diverge.

Note that even reads fail when you request linearizable consistency — which is the default. If you use serializable reads they'll work on the surviving node, but you might get stale data.

The recovery is simple: start the stopped nodes.

[Run: docker start etcd1 etcd2]

The cluster recovers immediately. The surviving node was tracking the log, the restarted nodes catch up, quorum is restored, and writes work again.""")

# Linearizable vs serializable reads
s = std_slide("Linearizable vs serializable reads", section_num=4)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(5), [
    ("Linearizable  (default)", ORANGE, True),
    ("Read is routed through the leader", LIGHT_GRAY, False),
    ("Leader confirms with quorum before answering", LIGHT_GRAY, False),
    ("Always returns the latest committed value", GREEN, False),
    ("Costs one Raft round-trip per read", YELLOW, False),
    ("", WHITE, False),
    ("Serializable", ORANGE, True),
    ("Read served from local node state directly", LIGHT_GRAY, False),
    ("No quorum check — zero additional latency", GREEN, False),
    ("May return stale data if node is lagging", RED, False),
    ("", WHITE, False),
    ("When quorum is lost:", RED, True),
    ("Linearizable reads FAIL  ·  Serializable reads succeed", LIGHT_GRAY, False),
    ("(but data may be stale on the surviving node)", GRAY, False),
], size=17, line_spacing=1.2)
add_code_block(s, em(7.0), em(1.6), em(5.8), em(3.5),
"""# Default: linearizable (safe)
$ etcdctl get /mykey
# → always the latest committed value

# Serializable (fast, may be stale)
$ etcdctl get /mykey --consistency=s
# → answered from local state, no quorum

# Kubernetes uses linearizable for everything.
# Use serializable only when you explicitly
# accept stale data (e.g. metrics scraper).""", size=13)
add_notes(s, """After seeing what quorum loss does, it's worth clarifying the two read modes etcd supports.

Linearizable reads — the default — are routed through the leader. The leader does a quorum read: it confirms with a majority of nodes that it's still the current leader before answering. This guarantees you always see the most recently committed write. It's the strongest consistency guarantee available. The cost is one additional Raft round-trip per read.

Serializable reads bypass the quorum check entirely. The node you're connected to answers directly from its local state. No network round-trip. Much faster. But the node's local state might be slightly behind the leader if Raft replication is lagging. You might read a value that's already been superseded.

The key difference during quorum loss: linearizable reads fail — the cluster refuses to answer without majority acknowledgment. Serializable reads continue working on the surviving node, but the data might be stale.

Kubernetes kube-apiserver uses linearizable reads for all control plane operations. It cannot afford stale data — a controller acting on an outdated pod status could make harmful decisions. The only legitimate use case for serializable reads is a monitoring or auditing tool that needs low-latency access and can explicitly tolerate slightly stale data.""")

# Demo: node can't reconcile
s = std_slide("When a restarted node can't reconcile", section_num=4)
add_multiline(s, em(0.8), em(1.6), em(5.6), em(2.8), [
    ("Data intact  (docker stop / start)", GREEN, True),
    ("", WHITE, False),
    ("Node catches up automatically:", LIGHT_GRAY, False),
    ("▸ Short outage: leader replays missing log entries", LIGHT_GRAY, False),
    ("▸ Long outage (log compacted): leader sends", LIGHT_GRAY, False),
    ("  a full snapshot instead", LIGHT_GRAY, False),
    ("▸ Either way: no operator action needed", GREEN, False),
], size=16, line_spacing=1.3)
add_multiline(s, em(0.8), em(4.6), em(5.6), em(2.5), [
    ("Data directory wiped or corrupted", RED, True),
    ("", WHITE, False),
    ("Does NOT self-heal:", LIGHT_GRAY, False),
    ("▸ Node has no Raft state — can't prove its identity", LIGHT_GRAY, False),
    ("▸ Cluster sees it as an unresponsive existing member", LIGHT_GRAY, False),
    ("▸ Writes may appear to hang while the cluster waits", LIGHT_GRAY, False),
], size=16, line_spacing=1.3)
add_code_block(s, em(6.9), em(1.6), em(6.0), em(5.0),
"""# Recovery: treat it as a new member

# 1. Identify the ghost member
$ etcdctl member list
# abc123, unstarted, etcd2, ...

# 2. Remove the dead member
$ etcdctl member remove abc123

# 3. Re-add as a fresh member
$ etcdctl member add etcd2 \\
    --peer-urls=http://etcd2:2380

# 4. Restart node with:
#    --initial-cluster-state=existing
#    (not "new" — that creates a new cluster)

$ docker compose up -d etcd2""", size=12)
add_notes(s, """This is an important distinction that trips people up in production.

In our previous demo, we used docker stop and docker start. The node kept its data directory intact. When it came back, Raft just replayed the missing log entries — or if it had been down a very long time and those entries had been compacted, the leader sent a full snapshot. Either way, fully automatic. No operator action needed.

But what happens if the data directory is gone? This happens with docker compose down -v, a failed disk, a corrupt data volume, or an accidental rm -rf. Now the node comes back with an empty data directory. It doesn't know its own Raft member ID. It can't prove to the cluster that it's etcd2.

From the cluster's perspective, this is a live member that's simply not responding — not a new node trying to join. So the cluster keeps waiting for it to come back. Meanwhile, if it's one of the quorum nodes, writes may hang because the cluster is counting on it.

The fix is to treat the node as a fresh member. Four steps.

First, identify the dead member by listing members. You'll see it with no peer URLs or marked as unstarted.

Second, remove it from the membership list with etcdctl member remove. This tells the cluster "stop expecting this member to come back." The cluster immediately adjusts quorum calculation to the remaining members.

Third, add a new member with the same peer URLs using etcdctl member add. This generates a new member ID and returns the initial-cluster string you need.

Fourth, restart the node — but critically, with --initial-cluster-state=existing, not "new". Using "new" tells etcd to try to bootstrap a brand new cluster, which will conflict with the running one and get rejected. Using "existing" tells it to join an already-running cluster.

The node syncs from a snapshot and rejoins. Full recovery.""")

# ═══════════════════════════════════════════════════════
#  SLIDE — Learner members
# ═══════════════════════════════════════════════════════
s = std_slide("Learner members: safe cluster expansion", section_num=4)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(5), [
    ("The problem with adding a voting member:", RED, True),
    ("▸ Quorum recalculates immediately on join", LIGHT_GRAY, False),
    ("▸ New node starts empty — needs full sync", LIGHT_GRAY, False),
    ("▸ During sync: reduced effective fault tolerance", RED, False),
    ("", WHITE, False),
    ("Learner members  (etcd v3.4+)", ORANGE, True),
    ("▸ Non-voting observer — receives Raft log", LIGHT_GRAY, False),
    ("▸ Does NOT count toward quorum", GREEN, False),
    ("▸ Safe to add at any time, even under heavy writes", GREEN, False),
    ("▸ Promote to full member once caught up", LIGHT_GRAY, False),
], size=17, line_spacing=1.3)
add_code_block(s, em(7.0), em(1.6), em(5.8), em(3.8),
"""# Add as non-voting learner
$ etcdctl member add etcd4 \\
    --peer-urls=http://etcd4:2380 \\
    --learner

# Start the new node (receives log silently)
$ etcd --name=etcd4 \\
    --initial-cluster-state=existing

# Check it has caught up, then promote
$ etcdctl member list
$ etcdctl member promote <member-id>

# Verify full membership
$ etcdctl endpoint status --write-out=table""", size=12)
add_notes(s, """Learner members were introduced in etcd 3.4 to solve a real operational problem.

The naive approach to adding a new node: add it as a voting member. But when you do, quorum recalculates immediately. If you're going from 3 to 5 nodes, quorum jumps from 2 to 3. The new node has no data yet — it needs to sync from the leader, which can take minutes for a large database. During that sync period you have a member that counts toward quorum but can't yet vote intelligently. If something else goes wrong while the new node is syncing, you've reduced your fault tolerance window.

Learner members solve this elegantly. The new node joins as an observer: it receives all Raft log entries, applies them locally, and stays fully caught up — but it never votes and never counts toward quorum. The existing cluster continues operating with exactly the same quorum requirements. Zero risk.

Once the learner is caught up — etcdctl member list shows its progress — you promote it with etcdctl member promote. Only at that point does quorum recalculate and the new node become a full voting member. The timing of the quorum change is now under your control.

Always use learner mode when adding new members to a production cluster. This is the safe, correct procedure.""")

# ═══════════════════════════════════════════════════════
#  SECTION 5 — Backup & DR
# ═══════════════════════════════════════════════════════
s = section_slide("Backup, Restore and Disaster Recovery", 5, "The only backup that matters")
add_notes(s, """Section 5: Backup, Restore, and Disaster Recovery.

The question is not whether your etcd cluster will ever have an incident serious enough to require a restore. The question is whether you'll have a valid, tested snapshot when that moment arrives.

Let's make sure the answer is yes.""")

# Snapshot save/restore + automation
s = std_slide("Snapshot: backup, restore and automation", section_num=5, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(5.8), em(5.0),
"""# 1. BACKUP
$ etcdctl snapshot save /backup/etcd-snap.db
Snapshot saved at /backup/etcd-snap.db

$ etcdctl snapshot status \\
    /backup/etcd-snap.db --write-out=table
# hash, revision, total keys, total size

# 2. SIMULATE DISASTER
$ docker compose down -v   # wipe all data

# 3. RESTORE
$ etcdctl snapshot restore /backup/etcd-snap.db \\
    --data-dir=./etcd1-data

# ⚠️  WARNING:
# - New cluster ID generated
# - All members must be restored
#   from the same snapshot""", size=12)
add_code_block(s, em(7.0), em(1.6), em(5.9), em(2.2),
"""# Minimal cronjob (every 30 min)
*/30 * * * * etcdctl snapshot save \\
  /backup/etcd-$(date +\\%Y\\%m\\%d-\\%H\\%M).db \\
  && find /backup -mtime +7 -delete""", size=12)
add_multiline(s, em(7.0), em(4.0), em(5.9), em(2.8), [
    ("Best practices:", ORANGE, True),
    ("▸ Backup every 30 min (minimum)", LIGHT_GRAY, False),
    ("▸ 7 days retention minimum", LIGHT_GRAY, False),
    ("▸ Copy to off-cluster storage (S3, GCS)", LIGHT_GRAY, False),
    ("▸ Test restores regularly!", RED, True),
    ("▸ Automate restore verification in CI", LIGHT_GRAY, False),
], size=16, line_spacing=1.3)
add_notes(s, """etcdctl snapshot save creates a point-in-time consistent backup of the entire etcd database. It's a single command.

[Run: etcdctl snapshot save /tmp/etcd-snap.db]

Let's check what's in the snapshot.

[Run: etcdctl snapshot status --write-out=table]

We can see: the hash for integrity verification, the revision at backup time, the total number of keys, and the size.

Now let's simulate a complete disaster.

[Run: docker compose down -v — this destroys all data volumes]

The cluster is gone. All data is wiped. Now let's restore.

[Run: etcdctl snapshot restore]

A few critical things to understand about restore. It generates a new cluster ID — the restored cluster is a new cluster from etcd's perspective. Every single member must be restored from the same snapshot. You can't mix a restored member with a live member. And after restore, any controllers or clients that were watching etcd will reconnect, and they'll see the state from the snapshot point. Any writes that happened after the snapshot are lost.

In production, this means: the more recent your last snapshot, the less data you lose. The cronjob on the right gives you 30-minute recovery point objectives with 7 days of history.

The hardest part — and the part most teams skip — is testing the restore. A backup you've never restored from is not a backup. It's a file with unknown contents. Automate restore verification. At least weekly, restore a snapshot to a throwaway environment and verify the data. Run it in CI if you can.""")

# ═══════════════════════════════════════════════════════
#  SECTION 6 — Troubleshooting
# ═══════════════════════════════════════════════════════
s = section_slide("Troubleshooting Toolkit", 6, "The metrics and alarms that matter")
add_notes(s, """Section 6: Troubleshooting Toolkit.

You now have the mental model. You understand the architecture, the failure modes, the performance characteristics. Let's talk about how to diagnose problems quickly when they occur in production.""")

# Rolling upgrades
s = std_slide("Rolling upgrades: safe procedure", section_num=6)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(5), [
    ("Golden rules:", ORANGE, True),
    ("▸ Always snapshot before upgrading", RED, True),
    ("▸ One member at a time", LIGHT_GRAY, False),
    ("▸ Never skip minor versions (3.4→3.5→3.6, not 3.4→3.6)", YELLOW, False),
    ("▸ Upgrade followers first, leader last", LIGHT_GRAY, False),
    ("▸ Verify cluster health between each step", LIGHT_GRAY, False),
    ("", WHITE, False),
    ("Why followers first?", ORANGE, True),
    ("Leader demotion triggers an election (~1s write pause)", LIGHT_GRAY, False),
    ("Upgrading last minimizes disruption window", LIGHT_GRAY, False),
], size=17, line_spacing=1.3)
add_code_block(s, em(7.0), em(1.6), em(5.8), em(5.0),
"""# 1. Snapshot first!
$ etcdctl snapshot save /backup/pre-upgrade.db

# 2. Find current leader
$ etcdctl endpoint status --write-out=table

# 3. Upgrade a follower
$ docker stop etcd2
# update image tag, then:
$ docker compose up -d etcd2
$ etcdctl endpoint health --cluster

# 4. Repeat step 3 for each follower
# 5. Transfer leadership, then upgrade leader
$ etcdctl move-leader <follower-id>
$ docker stop etcd1
$ docker compose up -d etcd1""", size=12)
add_notes(s, """Rolling upgrades are routine but high-stakes. A mistake during an upgrade can take down your etcd cluster and with it your entire Kubernetes control plane. Follow this procedure exactly.

First — always take a snapshot before any upgrade. Non-negotiable. If something goes wrong with the new binary, you restore from this snapshot. Takes 5 seconds. Skip it and you might spend hours recovering.

Second — upgrade one member at a time. Never stop two members simultaneously — you'd lose quorum. Stop one, upgrade, restart, wait for it to rejoin and the cluster to report healthy, then proceed.

Third — never skip minor versions. The etcd project tests upgrades between adjacent minor versions only. 3.4 to 3.5 is tested. 3.4 directly to 3.6 is not. On-disk data format changes happen between minor versions.

Fourth — upgrade followers first, leader last. The leader upgrade triggers a brief election — typically 500ms to 1 second of write unavailability. By doing it last, you do it exactly once, after you've already validated that the new binary works correctly on two nodes.

Use etcdctl move-leader to explicitly transfer leadership before upgrading the current leader. This gives you control over the timing of the election.

Expected downtime: essentially zero for reads, one election timeout for writes, at the very end of the procedure. A 3-node cluster can be upgraded in about 10 minutes total.""")

# Metrics
s = std_slide("Metrics to monitor", section_num=6)
metrics = [
    ("etcd_server_has_leader", "0 = no leader → emergency!", RED),
    ("etcd_disk_wal_fsync_duration_seconds", "p99 < 10ms → disk OK", GREEN),
    ("etcd_disk_backend_commit_duration_seconds", "p99 < 25ms", GREEN),
    ("etcd_network_peer_round_trip_time_seconds", "latency between nodes", YELLOW),
    ("etcd_mvcc_db_total_size_in_bytes", "total BoltDB size", YELLOW),
    ("etcd_mvcc_db_total_size_in_use_in_bytes", "space actually in use", YELLOW),
    ("etcd_server_leader_changes_seen_total", "leader changes → instability", RED),
    ("etcd_server_proposals_failed_total", "failed proposals → quorum issue", RED),
]
y = em(1.5)
for metric, desc, color in metrics:
    add_text(s, em(0.8), y, em(7), em(0.35), metric, size=13, color=GREEN, font_name="Cascadia Code")
    add_text(s, em(8), y, em(5), em(0.35), desc, size=13, color=color)
    y += em(0.5)
add_notes(s, """These eight Prometheus metrics are your early warning system. Set up alerts on these before you go to sleep.

Let me walk through the critical ones.

etcd_server_has_leader: if this hits zero, your cluster has no leader. Every write is failing. This is a five-alarm fire. Alert threshold: immediately, no grace period.

etcd_disk_wal_fsync_duration_seconds p99: this is your disk health signal. We established the threshold: above 10ms means your leader is at risk of losing heartbeat. Alert on this before it causes leader elections.

etcd_server_leader_changes_seen_total: this should be a near-flat line, incrementing only during planned maintenance. If it's climbing in production, you have instability — usually disk or network. Counter-based, so alert on rate of change.

etcd_mvcc_db_total_size_in_bytes: monitor the trend. This should plateau if auto-compaction is working. If it's growing linearly without bound, your compaction isn't keeping up. Note the difference between this metric — total allocated size — and etcd_mvcc_db_total_size_in_use_in_bytes, which is how much space is actually holding live data. A large gap between the two means you need to defrag.

etcd_server_proposals_failed_total: failed write proposals indicate the cluster can't reach quorum. Alert on any non-zero rate in production.""")

# Alerts + alarm list
s = std_slide("Alerts and internal alarms", section_num=6, is_demo=True)
add_code_block(s, em(0.8), em(1.6), em(5.5), em(2.2),
"""# Example Prometheus alert
- alert: EtcdNoLeader
  expr: etcd_server_has_leader == 0
  for: 30s
  labels:
    severity: critical""", size=12)
add_code_block(s, em(7), em(1.6), em(5.5), em(2.2),
"""# etcd internal alarms
$ etcdctl alarm list
# memberID:xxx alarm:NOSPACE

$ etcdctl alarm disarm
# (after compact + defrag)""", size=12)
add_multiline(s, em(0.8), em(4.2), em(11), em(2.8), [
    ("Emergency checklist:", ORANGE, True),
    ("1. etcdctl endpoint health --cluster", LIGHT_GRAY, False),
    ("2. etcdctl endpoint status (who is leader? db size?)", LIGHT_GRAY, False),
    ("3. etcdctl alarm list (NOSPACE?)", LIGHT_GRAY, False),
    ("4. endpoint hashkv — are all nodes consistent?", LIGHT_GRAY, False),
    ("5. Check disk metrics (fsync latency)", LIGHT_GRAY, False),
    ("6. Restore from snapshot  ·  last resort: --force-new-cluster", RED, True),
], size=15, line_spacing=1.25)
add_notes(s, """Two different alarm systems to know about.

External — Prometheus alerts. The EtcdNoLeader alert I've shown is the most critical one. 30 seconds without a leader and you wake someone up. The kube-prometheus-stack Helm chart ships with a good set of etcd alerts out of the box if you're on Kubernetes.

Internal — etcd has its own alarm system, separate from Prometheus. The most important alarm is NOSPACE — that's the 2GB quota we discussed. Run etcdctl alarm list to see active alarms. After you've compacted and defragged, run etcdctl alarm disarm to clear it and allow writes again.

Let me walk through the emergency checklist that I use when something feels wrong with an etcd cluster.

[Run: etcdctl endpoint health --cluster]

First question: are all nodes reachable? Which ones are not?

[Run: etcdctl endpoint status --write-out=table]

Second: who is the leader? What's the database size? Are the Raft indices diverging?

[Run: etcdctl alarm list]

Third: any active alarms? NOSPACE is the common one.

If nodes are healthy, leader exists, no alarms — the problem is likely latency. Pull up the fsync metrics.

If all else fails: restore from snapshot. That's why we tested it.""")

# ═══════════════════════════════════════════════════════
#  SLIDE — Advanced troubleshooting tips
# ═══════════════════════════════════════════════════════
s = std_slide("Advanced troubleshooting tips", section_num=6)
add_multiline(s, em(0.8), em(1.6), em(5.8), em(5.5), [
    ("Find the key prefix using the most space:", ORANGE, True),
    ("", WHITE, False),
    ("Verify data consistency across nodes:", ORANGE, True),
    ("", WHITE, False),
    ("Paginate large key listings:", ORANGE, True),
    ("", WHITE, False),
    ("Verify snapshot integrity before restoring:", ORANGE, True),
    ("", WHITE, False),
    ("Last resort: force bootstrap from surviving data", ORANGE, True),
    ("(⚠ loses quorum history — only when cluster won't start)", RED, False),
], size=16, line_spacing=1.5)
add_code_block(s, em(6.5), em(1.6), em(6.4), em(5.5),
"""# Which prefix takes the most space?
$ etcdctl get "" --prefix --keys-only \\
    | sed 's|/[^/]*$||' \\
    | sort | uniq -c | sort -rn | head -20

# Are all nodes consistent? (hash check)
$ etcdctl endpoint hashkv \\
    --write-out=table

# Paginate to avoid memory spikes
$ etcdctl get /registry/ --prefix \\
    --keys-only --limit=1000

# Verify snapshot before restore
$ etcdctl snapshot status \\
    /backup/etcd-snap.db --write-out=table

# Force single-node cluster from survivor
$ etcd --force-new-cluster""", size=12)
add_notes(s, """A few advanced tricks that are hard to find in the documentation.

Finding the space hog: when etcd is growing unexpectedly, you want to know which key prefix is responsible. etcdctl get with --keys-only gives you all keys. The sed command strips the leaf key name, leaving just the prefix. Sort and count — the output shows which prefixes have the most keys. In Kubernetes this typically points to a noisy CRD or a controller that's not cleaning up resources.

Verifying data consistency: after a network partition or suspected split-brain, you want to confirm all nodes agree on data. etcdctl endpoint hashkv computes a hash of all keys up to a given revision across all members. If all hashes match, data is consistent. If they differ, one node has diverged and needs resyncing.

Pagination: running etcdctl get /registry/ --prefix on a large cluster returns hundreds of thousands of keys. Without --limit, the API has to serialize all of them at once — a huge memory spike. Always paginate in scripts.

Snapshot integrity: before restoring a snapshot in a disaster, verify it first. etcdctl snapshot status prints hash, revision, total key count, and size. It catches corruption before you've already wiped your running cluster.

--force-new-cluster: the last resort. If the cluster has lost quorum and won't start, you can force a single surviving node to bootstrap a new cluster from its local data. It replaces the member list with just that one node. WARNING: any writes that reached only the dead nodes are permanently lost. Never use this casually — it discards consistency guarantees. Always try restore from snapshot first.""")

# ═══════════════════════════════════════════════════════
#  SECTION 7 — How Kubernetes uses etcd
# ═══════════════════════════════════════════════════════
s = section_slide("How Kubernetes uses etcd", 7, "Everything lives under /registry/")
add_notes(s, """Section 7: How Kubernetes uses etcd.

You now understand etcd deeply — the data model, the revision system, the performance characteristics, the failure modes. Let's put all of that knowledge to use by looking at exactly how Kubernetes sits on top of etcd.

This is the section that will change how you read Kubernetes source code and think about Kubernetes architecture.""")

# Kubernetes keys
s = std_slide("Exploring /registry/", section_num=7, is_demo=True)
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
add_notes(s, """For this section you need a Kubernetes cluster with etcd access. If you're following along at home, a kind cluster with a single control plane node works fine.

Everything in Kubernetes is stored in etcd under the /registry/ prefix. Let's explore it.

[Run: etcdctl get /registry/ --prefix --keys-only | head -20]

Look at the structure. The path encodes exactly what the object is: resource type, namespace, and name. /registry/deployments/kube-system/coredns is the CoreDNS deployment object. /registry/namespaces/default is the default namespace. /registry/pods/kube-system lists all system pods.

The key insight is: there's no magic. There's no separate database. There's no relational schema. Every kubectl get reads from exactly one of these paths. Every kubectl apply writes to one of these paths. The Kubernetes API server is essentially a rich HTTP interface on top of etcd — validating, transforming, and authorizing access to these keys.

The values are serialized protobufs — binary encoded Kubernetes objects. Tools like etcdhelper or auger can decode them if you need to inspect raw etcd data.""")

# Watch
s = std_slide("Watch: the controller engine", section_num=7, is_demo=True)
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
add_multiline(s, em(0.8), em(6.25), em(11.5), em(0.9), [
    ("⚠  ErrCompacted:", YELLOW, True),
    ("If a watcher lags behind the compaction point, etcd closes the stream with ErrCompacted.", LIGHT_GRAY, False),
    ("You must re-list all keys (GET /prefix) and resume watching from the current revision.", LIGHT_GRAY, False),
], size=13, line_spacing=1.15)
add_notes(s, """Now let's look at Watch in the context of Kubernetes. This is where the revision model we discussed earlier becomes critically important.

Every controller in Kubernetes — the deployment controller, the replicaset controller, the kubelet, the scheduler — is essentially an infinite loop that watches etcd for changes and reconciles the current state with the desired state.

They don't poll. They watch. The controller manager opens a watch on the relevant /registry/ prefix, and etcd pushes events over a long-lived gRPC stream as they happen. This is much more efficient than polling and gives near-instant reaction times.

And here's where the revision history matters: if a controller restarts, it reconnects to the watch and says "give me all events from revision 5000". It catches up on everything it missed while it was down. No events are lost, as long as compaction hasn't removed that revision.

Let me show you this live.

[Terminal 1: etcdctl watch /registry/pods --prefix]
[Terminal 2: kubectl run nginx --image=nginx]

You can see the PUT event appear immediately. The serialized protobuf — the Pod object — landing in etcd. This is the exact event that the scheduler is also watching for, which triggers it to assign the pod to a node.""")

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
add_code_block(s, em(0.8), em(4.3), em(5.6), em(2.8),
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
    ("(leader defrag causes a brief re-election)", GRAY, False),
], size=16, line_spacing=1.2)
add_code_block(s, em(6.7), em(4.3), em(6.0), em(2.8),
"""# Defrag all members (run periodically)
$ etcdctl defrag \\
    --endpoints=\\
      http://localhost:2379,\\
      http://localhost:2381,\\
      http://localhost:2383

# Automate with a CronJob or
# github.com/ahrtr/etcd-defrag""", size=12)
add_notes(s, """Now we know how compaction and defrag work at the etcd level. How does Kubernetes drive them?

Compaction: automatic. The kube-apiserver has a built-in compaction loop, separate from etcd's own --auto-compaction flags. The flag is --etcd-compaction-interval and defaults to 5 minutes. Every 5 minutes, kube-apiserver calls etcd's compact gRPC endpoint and prunes revisions older than the current one. If you're running etcd with Kubernetes, the kube-apiserver drives compaction — you don't need to set etcd-side auto-compaction.

Defragmentation: not automatic. Compaction marks pages as free in BoltDB but doesn't shrink the file. Nobody does this for you. You need to drive it.

How do you know when to defrag? The endpoint status table has two size columns: dbSize (total allocated file) and dbSizeInUse (live data). A large gap between the two — say, 500MB allocated but 80MB in use — means you have 420MB to reclaim with defrag.

For managed Kubernetes (GKE, EKS, AKS), the cloud provider typically handles both compaction and defragmentation as part of the managed control plane. SLAs and exact behavior differ — check your provider's documentation.

For self-hosted Kubernetes (kubeadm, k3s, RKE), compaction is handled by kube-apiserver, but defrag is yours. Run it periodically on all members, following the safe order: followers first, leader last. The etcd-defrag project by ahrtr adds safety checks before running, such as verifying cluster health.""")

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
add_notes(s, """The last piece of the Kubernetes puzzle is Lease.

Kubernetes runs multiple replicas of both kube-scheduler and kube-controller-manager for high availability. But you only want one scheduler making scheduling decisions at a time, otherwise you'd get conflicts. How do they elect a single active leader?

Via etcd leases. A lease is a key with a TTL. The scheduler instance that successfully acquires the lease is the active leader. It must renew that lease every few seconds — the default is every 2 seconds, with a lease duration of 15 seconds.

If the active leader crashes, hangs, or loses connectivity to etcd, it stops renewing. The lease expires. The other standby scheduler instances are all watching the lease key. The first one to successfully write a new lease becomes the new leader. This is the TTL-based distributed lock pattern.

You can see these leases in action: kubectl get leases -n kube-system.

Now here's the beautiful connection back to everything we've covered. That lease renewal is a write to etcd. It goes through Raft. It's subject to disk latency. If your WAL fsync is slow, lease renewals are slow. If lease renewals are slow enough, the active scheduler loses its lease even though it's healthy — and you get a spurious leader re-election in your Kubernetes control plane.

Everything is connected. etcd performance affects every layer above it.""")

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
         "github.com/etcd-io/etcd  ·  etcd.io/docs  ·  [your contacts / social]",
         size=16, color=GRAY)
add_notes(s, """We've covered a lot of ground today. Let me leave you with three concrete actions you can take Monday morning — things that will make your production system safer before the end of the day.

One: verify that auto-compaction is configured on your etcd cluster. SSH into your control plane, check the etcd flags or the etcd configuration file. Look for --auto-compaction-mode and --auto-compaction-retention. If they're not there, add them. This is the single most impactful operational change you can make to prevent the 2GB quota disaster.

Two: measure your disk latency right now. Pull up etcd_disk_wal_fsync_duration_seconds p99 in your monitoring. Is it under 10ms? If it's above 10ms, you have a disk problem that is actively making your cluster less stable. Address it before it causes an incident.

Three: test your restore procedure. Not "make sure backups are running" — actually restore a snapshot to a test environment and verify the data. If you've never done a restore, you don't have a working disaster recovery plan.

etcd is not magic. It's a well-engineered distributed system with well-understood failure modes. Now you understand them. Treat etcd like the critical database it is — with monitoring, backups, and tested recovery procedures.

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
         "[Your name]  ·  [Twitter/Mastodon/LinkedIn]  ·  [Email]",
         size=18, color=GRAY)
add_text(s, em(0.8), em(5.2), em(11.5), em(0.6),
         "Slides and demo: github.com/[your-repo]/etcd-101-codemotion",
         size=16, color=ORANGE)
add_notes(s, """Thank you! I'm happy to take questions.

The slides and all the demo code — including the docker-compose.yaml — will be available at the link on screen.

If you want to continue the conversation, you can find me at [social handles].

[Common questions to be ready for:]
- Q: What etcd version should I run?  → Latest stable in the 3.5.x line. 3.5 has major stability improvements over 3.4.
- Q: Can I run etcd on Kubernetes (in a pod)?  → Possible but not recommended for production. etcd needs predictable disk and network latency. Running it as a pod adds scheduling uncertainty.
- Q: How do I handle etcd upgrades?  → One member at a time, rolling upgrade. Always backup first. Check the upgrade guide for your specific version pair.
- Q: Is there a managed etcd service?  → Most managed Kubernetes offerings (EKS, GKE, AKS) manage etcd for you. If you're self-hosting K8s, you're managing etcd yourself.""")

# ═══════════════════════════════════════════════════════
#  SAVE
# ═══════════════════════════════════════════════════════
output = "etcd101_codemotion_2026.pptx"
prs.save(output)
print(f"✅ Presentation saved: {output}")
print(f"   {len(prs.slides)} slides generated")
