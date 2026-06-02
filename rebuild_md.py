#!/usr/bin/env python3
"""Rebuild manuscript_editorial_review.md from the JSON data."""

import json
from pathlib import Path
from collections import defaultdict

FOCUS_LABELS = {
    "Argument, thesis, and logical structure": "Argument & Logical Structure",
    "Clarity, prose quality, and authorial voice": "Clarity, Prose & Authorial Voice",
    "Evidence, citations, and credibility": "Evidence, Citations & Credibility",
    "Audience fit and practical relevance": "Audience Fit & Practical Relevance",
    "Originality, competitive differentiation, and novelty": "Originality & Competitive Differentiation",
    "Chapter organisation, flow, and manuscript architecture": "Chapter Organisation & Architecture",
    "Technical accuracy and depth for a data governance audience": "Technical Accuracy & Depth",
}

SEVERITY_ORDER = {"critical": 0, "major": 1, "minor": 2, "praise": 3}
SEVERITY_LABEL = {
    "critical": "🔴 Critical",
    "major":    "🟠 Major",
    "minor":    "🟡 Minor",
    "praise":   "✅ Praise",
}

json_path = Path("manuscript_editorial_review.json")
data = json.loads(json_path.read_text(encoding="utf-8"))

meta = data.get("meta", {})
chunk_summaries = data.get("chunk_summaries", [])
all_observations = data.get("all_observations", [])
report = data.get("report", {})

pages = meta.get("pages", "?")
words = meta.get("words", "?")
chunks = meta.get("chunks", "?")
generated = meta.get("generated", "")[:16].replace("T", " ")

# Extract partial verdict from raw synthesis response
raw_synth = report.get("raw", "")
verdict = ""
if raw_synth:
    # Strip markdown fences if present
    raw_synth = raw_synth.replace("```json", "").replace("```", "").strip()
    # Try to extract verdict text
    import re
    m = re.search(r'"verdict"\s*:\s*"([^"]*)', raw_synth)
    if m:
        verdict = m.group(1).strip()

lines = []

lines += [
    "# Editorial Report — Trusted Data Manuscript",
    f"*Generated {generated} · {pages} pages · {words:,} words · {chunks} chunks reviewed*",
    "",
]

# ── Overall Verdict ────────────────────────────────────────────────────────────
lines += ["## Overall Verdict", ""]
if verdict:
    lines += [
        "> **Note:** The synthesis step encountered a JSON parse error. The following verdict is",
        "> extracted from the partial response. Full scores and section critiques are reconstructed",
        "> from chunk-level observations below.",
        "",
        verdict + " *(verdict truncated — see observations below for full detail)*",
        "",
    ]
else:
    lines += [
        "*Verdict not available — synthesis response could not be parsed. See observations below.*",
        "",
    ]

# ── Observation counts by severity ────────────────────────────────────────────
counts = defaultdict(int)
for obs in all_observations:
    counts[obs.get("severity", "unknown")] += 1

lines += [
    "## Observation Summary",
    "",
    f"| Severity | Count |",
    f"|----------|-------|",
    f"| {SEVERITY_LABEL['critical']} | {counts['critical']} |",
    f"| {SEVERITY_LABEL['major']} | {counts['major']} |",
    f"| {SEVERITY_LABEL['minor']} | {counts['minor']} |",
    f"| {SEVERITY_LABEL['praise']} | {counts['praise']} |",
    f"| **Total** | **{sum(counts.values())}** |",
    "",
]

# ── Chunk Summaries ────────────────────────────────────────────────────────────
lines += ["## Chunk-by-Chunk Summaries", ""]
for summary in chunk_summaries:
    lines += [f"- {summary}", ""]

# ── Observations by focus area ─────────────────────────────────────────────────
# Group by focus
by_focus = defaultdict(list)
for obs in all_observations:
    focus = obs.get("focus", "Other")
    by_focus[focus].append(obs)

lines += ["---", "", "## Observations by Focus Area", ""]

for focus_raw, label in FOCUS_LABELS.items():
    obs_list = by_focus.get(focus_raw, [])
    if not obs_list:
        continue
    lines += [f"### {label}", ""]

    # Sort within focus: critical first, then major, minor, praise
    obs_list_sorted = sorted(obs_list, key=lambda o: SEVERITY_ORDER.get(o.get("severity", "minor"), 2))

    for obs in obs_list_sorted:
        sev = obs.get("severity", "minor")
        location = obs.get("location", "")
        observation = obs.get("observation", "")
        lines += [
            f"**{SEVERITY_LABEL.get(sev, sev.title())}** — *{location}*",
            "",
            observation,
            "",
        ]

# ── Critical & Major consolidated list ────────────────────────────────────────
critical_major = [o for o in all_observations if o.get("severity") in ("critical", "major")]
critical_major_sorted = sorted(critical_major, key=lambda o: (SEVERITY_ORDER.get(o.get("severity"), 1), o.get("focus", "")))

lines += ["---", "", "## Priority Issues (Critical & Major)", ""]
for i, obs in enumerate(critical_major_sorted, 1):
    sev = obs.get("severity", "major")
    focus = obs.get("focus", "")
    location = obs.get("location", "")
    observation = obs.get("observation", "")
    label = FOCUS_LABELS.get(focus, focus)
    lines += [
        f"### {i}. {SEVERITY_LABEL.get(sev, sev.title())} — {label}",
        f"**Location:** *{location}*",
        "",
        observation,
        "",
    ]

# ── Praise consolidated ────────────────────────────────────────────────────────
praise_list = [o for o in all_observations if o.get("severity") == "praise"]
lines += ["---", "", "## Strengths & Praise", ""]
for obs in praise_list:
    focus = obs.get("focus", "")
    location = obs.get("location", "")
    observation = obs.get("observation", "")
    label = FOCUS_LABELS.get(focus, focus)
    lines += [
        f"**{label}** — *{location}*",
        "",
        observation,
        "",
    ]

out_path = Path("manuscript_editorial_review.md")
out_path.write_text("\n".join(lines), encoding="utf-8")
print(f"Written {len(lines)} lines to {out_path}")
print(f"  Critical: {counts['critical']}  Major: {counts['major']}  Minor: {counts['minor']}  Praise: {counts['praise']}")
