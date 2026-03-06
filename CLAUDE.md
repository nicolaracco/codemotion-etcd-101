# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project

Single-file Python script that programmatically generates a PowerPoint presentation: **"Etcd 101: The Parts They Don't Teach You"** for Codemotion Roma 2026. The talk is in Italian and covers advanced etcd topics for practitioners running etcd in production.

## Commands

**Install dependencies (first time):**
```bash
uv sync
```

**Generate the presentation:**
```bash
uv run python etcd-pptx.py
```

**Run the lab cluster (3-node etcd via Docker Compose):**
```bash
docker compose up -d
export ETCDCTL_API=3
export ETCDCTL_ENDPOINTS=http://localhost:2379,http://localhost:2381,http://localhost:2383
etcdctl endpoint health
```

Output: `etcd101_codemotion_roma_2026.pptx` in the current directory.

## Architecture

All code lives in `etcd-pptx.py` (667 lines). The script uses a declarative, function-based approach:

**Color constants** (top of file): `BG_DARK`, `BG_DARKER`, `ORANGE`, `WHITE`, `CODE_GREEN` define the design system.

**Helper functions** build reusable slide components:
- `set_bg()` — slide background color
- `add_text()` / `add_multiline()` — text with per-line styling
- `add_code_block()` — rounded dark box with monospace font and green text
- `add_accent_bar()` — orange decorative bar
- `add_demo_banner()` — "LIVE DEMO" banner overlay
- `std_slide()` — standard content slide (title + accent bar)
- `section_slide()` — section divider slides

**Slide generation** follows this pattern: create a slide from a blank layout, call `set_bg()`, then compose the layout by calling helper functions with absolute positions (in EMUs via `Inches()`/`Pt()`).

The presentation has 32 slides across 7 sections:
1. Mental model (Raft, WAL, BoltDB, in-memory index)
2. How Kubernetes uses etcd (`/registry/` keys, Watch, Lease)
3. Revisions and compaction (MVCC, 2GB quota limit)
4. Write amplification and performance (fsync, benchmarking, latency injection)
5. Leader election and quorum (fault tolerance math, failure demos)
6. Backup, restore, disaster recovery (snapshot save/restore, cron automation)
7. Troubleshooting toolkit (Prometheus metrics, alerts, alarms)
