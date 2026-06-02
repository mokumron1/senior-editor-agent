#!/usr/bin/env python3
"""
Senior Editor Agent — Trusted Data Manuscript Review
=====================================================
Critically reviews a Word (.docx) manuscript using Claude as a senior editor.
Handles documents of any length via chunked multi-pass processing.

Requirements:
    pip install anthropic python-docx rich

Usage:
    python senior_editor_agent.py manuscript.docx
    python senior_editor_agent.py manuscript.docx --focus argument clarity evidence
    python senior_editor_agent.py manuscript.docx --output review.md
    python senior_editor_agent.py manuscript.docx --chunk-size 8000 --api-key sk-ant-...
"""

import argparse
import os
import sys
import json
import time
import re
from pathlib import Path
from datetime import datetime

# ── dependency check ──────────────────────────────────────────────────────────
def check_deps():
    missing = []
    for pkg, imp in [("anthropic", "anthropic"), ("python-docx", "docx"), ("rich", "rich")]:
        try:
            __import__(imp)
        except ImportError:
            missing.append(pkg)
    if missing:
        print(f"\n❌  Missing packages: {', '.join(missing)}")
        print(f"    Run: pip install {' '.join(missing)}\n")
        sys.exit(1)

check_deps()

import anthropic
from docx import Document as DocxDocument
from rich.console import Console
from rich.panel import Panel
from rich.progress import Progress, SpinnerColumn, TextColumn, BarColumn, TaskProgressColumn
from rich.markdown import Markdown
from rich.table import Table
from rich import box
from rich.text import Text

console = Console()

# ── constants ─────────────────────────────────────────────────────────────────
MODEL = "claude-opus-4-5"  # Use Opus for deep editorial judgment
CHUNK_TOKENS   = 8000       # ~6,000 words per chunk, safe within context
SYNTHESIS_TOKENS = 4000
MAX_OUTPUT = 2048

FOCUS_AREAS = {
    "argument":    "Argument, thesis, and logical structure",
    "clarity":     "Clarity, prose quality, and authorial voice",
    "evidence":    "Evidence, citations, and credibility",
    "audience":    "Audience fit and practical relevance",
    "originality": "Originality, competitive differentiation, and novelty",
    "structure":   "Chapter organisation, flow, and manuscript architecture",
    "technical":   "Technical accuracy and depth for a data governance audience",
}

EDITOR_SYSTEM = """You are a senior acquisitions editor with 28 years of experience at O'Reilly Media, \
Wiley, and Harvard Business Review Press. You specialise in non-fiction technology and business strategy manuscripts, \
with particular depth in data management, enterprise architecture, and AI governance.

You have personally edited landmark works in the data space, and you are deeply familiar with the competitive \
landscape: John Ladley's Data Governance, DAMA DMBOK 2, Thomas Redman's work on data quality, \
Malcolm Chisholm on reference data, and recent AI governance titles.

Your editorial voice is:
- Unsparing but constructive — you name problems precisely, not vaguely
- Specific — you quote or paraphrase exact passages and locate issues in chapter/section context
- Commercially minded — you always assess whether this manuscript will sell to practitioners \
  and executives in financial services, pharmaceuticals, and regulated industries
- Comparative — you note where the manuscript advances or retreats from the state of the art

The manuscript under review is about Trusted Data, covering data governance, data quality, \
data lineage, metadata management, and AI readiness in regulated industries."""


CHUNK_PROMPT = """You are reviewing CHUNK {chunk_num} of {total_chunks} from a manuscript on Trusted Data.
Approximate location: pages {page_start}–{page_end} of ~{total_pages}.

Focus areas for this pass: {focus_list}

Review this chunk carefully. Return a JSON object ONLY — no preamble, no markdown fences — with:
{{
  "chunk": {chunk_num},
  "chapter_context": "brief note on what part of the manuscript this appears to be",
  "observations": [
    {{
      "focus": "one of the focus area keys",
      "severity": "critical|major|minor|praise",
      "location": "quote or paraphrase up to 20 words identifying the exact location",
      "observation": "specific editorial observation, 2-4 sentences"
    }}
  ],
  "chunk_summary": "2-3 sentences on the editorial quality of this section"
}}

Manuscript chunk:
{chunk_text}"""


SYNTHESIS_PROMPT = """You are synthesising editorial notes from a full multi-pass review of a {total_pages}-page \
manuscript on Trusted Data. You have reviewed {total_chunks} chunks.

Focus areas: {focus_list}

Here are all chunk-level observations:
{all_observations}

Produce a comprehensive editorial report as a JSON object ONLY — no preamble, no markdown fences:
{{
  "verdict": "3-4 sentence overall editorial verdict",
  "publishability": "ready|needs_revision|major_revision|not_ready",
  "scores": {{
    "argument": <1-10>,
    "clarity": <1-10>,
    "evidence": <1-10>,
    "audience": <1-10>,
    "originality": <1-10>,
    "structure": <1-10>,
    "technical": <1-10>
  }},
  "strengths": ["specific strength 1 (cite location if possible)", "..."],
  "sections": [
    {{
      "focus": "focus area key",
      "label": "human readable label",
      "critique": "substantive editorial critique, 4-6 paragraphs, specific and location-aware"
    }}
  ],
  "priority_revisions": [
    {{
      "priority": 1,
      "issue": "concise issue title",
      "detail": "specific description with location references",
      "recommendation": "concrete actionable recommendation"
    }}
  ],
  "competitive_assessment": "2-3 sentences on how this manuscript positions against key competing works"
}}"""


# ── docx extraction ───────────────────────────────────────────────────────────
def extract_text_from_docx(path: Path) -> tuple[str, int]:
    """Extract full text from .docx preserving heading structure."""
    doc = DocxDocument(path)
    lines = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            lines.append("")
            continue
        style = para.style.name if para.style else ""
        if "Heading 1" in style:
            lines.append(f"\n# {text}\n")
        elif "Heading 2" in style:
            lines.append(f"\n## {text}\n")
        elif "Heading 3" in style:
            lines.append(f"\n### {text}\n")
        else:
            lines.append(text)

    full_text = "\n".join(lines)
    # Rough page estimate: ~250 words per page
    word_count = len(full_text.split())
    estimated_pages = max(1, word_count // 250)
    return full_text, estimated_pages


def chunk_text(text: str, chunk_size: int) -> list[str]:
    """Split text into chunks at paragraph boundaries near chunk_size chars."""
    paragraphs = text.split("\n")
    chunks, current, current_len = [], [], 0

    for para in paragraphs:
        para_len = len(para)
        if current_len + para_len > chunk_size and current:
            chunks.append("\n".join(current))
            current, current_len = [], 0
        current.append(para)
        current_len += para_len + 1

    if current:
        chunks.append("\n".join(current))

    return [c for c in chunks if c.strip()]


# ── api calls ─────────────────────────────────────────────────────────────────
def call_claude(client: anthropic.Anthropic, prompt: str, system: str, label: str) -> str:
    """Call Claude with retry on overload."""
    for attempt in range(3):
        try:
            msg = client.messages.create(
                model=MODEL,
                max_tokens=MAX_OUTPUT,
                system=system,
                messages=[{"role": "user", "content": prompt}],
            )
            return msg.content[0].text
        except anthropic.RateLimitError:
            wait = 30 * (attempt + 1)
            console.print(f"  [yellow]Rate limited — waiting {wait}s...[/yellow]")
            time.sleep(wait)
        except anthropic.APIStatusError as e:
            if e.status_code == 529 and attempt < 2:
                time.sleep(20)
                continue
            raise
    raise RuntimeError(f"Failed after 3 attempts: {label}")


def parse_json_response(raw: str, label: str) -> dict:
    """Robustly parse JSON from model response."""
    cleaned = re.sub(r"^```(?:json)?\s*", "", raw.strip())
    cleaned = re.sub(r"\s*```$", "", cleaned.strip())
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError as e:
        console.print(f"  [red]JSON parse error in {label}: {e}[/red]")
        # Attempt to extract JSON object
        match = re.search(r"\{[\s\S]*\}", cleaned)
        if match:
            try:
                return json.loads(match.group())
            except Exception:
                pass
        return {"error": str(e), "raw": raw[:500]}


# ── rendering ─────────────────────────────────────────────────────────────────
PUBLISHABILITY_STYLE = {
    "ready":           ("✅ Ready to publish", "green"),
    "needs_revision":  ("🟡 Needs revision", "yellow"),
    "major_revision":  ("🟠 Major revision required", "dark_orange"),
    "not_ready":       ("🔴 Not ready for publication", "red"),
}

SEVERITY_COLOR = {
    "critical": "red",
    "major":    "dark_orange",
    "minor":    "yellow",
    "praise":   "green",
}


def render_report(report: dict, focus_areas: list[str], total_pages: int, total_chunks: int):
    """Render the full editorial report to the terminal."""
    console.print()
    console.rule("[bold]Editorial Report — Trusted Data Manuscript[/bold]")
    console.print()

    # Publishability + verdict
    pub = report.get("publishability", "needs_revision")
    pub_label, pub_color = PUBLISHABILITY_STYLE.get(pub, ("Unknown", "white"))
    console.print(Panel(
        f"[bold {pub_color}]{pub_label}[/bold {pub_color}]\n\n{report.get('verdict', '')}",
        title="[bold]Overall Verdict[/bold]",
        border_style="dim",
        padding=(1, 2),
    ))

    # Scores table
    scores = report.get("scores", {})
    if scores:
        t = Table(box=box.SIMPLE_HEAD, show_header=True, header_style="bold dim")
        t.add_column("Dimension", style="dim", width=24)
        t.add_column("Score", justify="center", width=8)
        t.add_column("Rating", width=20)
        for key, label in FOCUS_AREAS.items():
            if key in scores:
                score = scores[key]
                rating = "●" * score + "○" * (10 - score)
                color = "green" if score >= 8 else "yellow" if score >= 6 else "red"
                t.add_row(label.split(",")[0], f"[{color}]{score}/10[/{color}]", f"[{color}]{rating}[/{color}]")
        console.print(Panel(t, title="[bold]Scores[/bold]", border_style="dim"))

    # Strengths
    strengths = report.get("strengths", [])
    if strengths:
        strength_text = "\n".join(f"  • {s}" for s in strengths)
        console.print(Panel(strength_text, title="[bold green]Strengths[/bold green]", border_style="green dim", padding=(1, 2)))

    # Per-focus critiques
    sections = report.get("sections", [])
    for sec in sections:
        key = sec.get("focus", "")
        if key not in focus_areas:
            continue
        label = sec.get("label", FOCUS_AREAS.get(key, key))
        critique = sec.get("critique", "")
        console.print(Panel(
            Markdown(critique),
            title=f"[bold]{label}[/bold]",
            border_style="blue dim",
            padding=(1, 2),
        ))

    # Priority revisions
    revisions = report.get("priority_revisions", [])
    if revisions:
        console.print()
        console.rule("[bold red]Priority Revisions[/bold red]")
        console.print()
        for rev in sorted(revisions, key=lambda r: r.get("priority", 99)):
            p = rev.get("priority", "?")
            issue = rev.get("issue", "")
            detail = rev.get("detail", "")
            rec = rev.get("recommendation", "")
            console.print(Panel(
                f"[bold]Issue:[/bold] {detail}\n\n[bold]Recommendation:[/bold] {rec}",
                title=f"[red bold]#{p} — {issue}[/red bold]",
                border_style="red dim",
                padding=(1, 2),
            ))

    # Competitive assessment
    comp = report.get("competitive_assessment", "")
    if comp:
        console.print(Panel(
            comp,
            title="[bold]Competitive Assessment[/bold]",
            border_style="dim",
            padding=(1, 2),
        ))

    console.print()
    console.print(f"[dim]Reviewed {total_pages} pages across {total_chunks} chunks  ·  {datetime.now().strftime('%Y-%m-%d %H:%M')}[/dim]")
    console.print()


def save_markdown(report: dict, focus_areas: list[str], path: Path, total_pages: int):
    """Save full report as Markdown."""
    lines = [
        "# Editorial Report — Trusted Data Manuscript",
        f"*Generated {datetime.now().strftime('%Y-%m-%d %H:%M')} · {total_pages} pages reviewed*",
        "",
    ]

    pub = report.get("publishability", "")
    pub_label, _ = PUBLISHABILITY_STYLE.get(pub, (pub, ""))
    lines += [f"## Overall Verdict", f"**{pub_label}**", "", report.get("verdict", ""), ""]

    scores = report.get("scores", {})
    if scores:
        lines += ["## Scores", "| Dimension | Score |", "|-----------|-------|"]
        for key, label in FOCUS_AREAS.items():
            if key in scores:
                lines.append(f"| {label.split(',')[0]} | {scores[key]}/10 |")
        lines.append("")

    strengths = report.get("strengths", [])
    if strengths:
        lines += ["## Strengths", *[f"- {s}" for s in strengths], ""]

    for sec in report.get("sections", []):
        if sec.get("focus") not in focus_areas:
            continue
        label = sec.get("label", sec.get("focus", ""))
        lines += [f"## {label}", sec.get("critique", ""), ""]

    revisions = report.get("priority_revisions", [])
    if revisions:
        lines += ["## Priority Revisions"]
        for rev in sorted(revisions, key=lambda r: r.get("priority", 99)):
            lines += [
                f"### #{rev.get('priority')} — {rev.get('issue', '')}",
                f"**Issue:** {rev.get('detail', '')}",
                "",
                f"**Recommendation:** {rev.get('recommendation', '')}",
                "",
            ]

    comp = report.get("competitive_assessment", "")
    if comp:
        lines += ["## Competitive Assessment", comp, ""]

    path.write_text("\n".join(lines), encoding="utf-8")
    console.print(f"\n[green]✓ Report saved to:[/green] {path}")


# ── main ──────────────────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(
        description="Senior Editor Agent — Trusted Data Manuscript Review",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("manuscript", type=Path, help="Path to the .docx manuscript")
    parser.add_argument(
        "--focus", nargs="+",
        choices=list(FOCUS_AREAS.keys()),
        default=list(FOCUS_AREAS.keys()),
        help="Focus areas to review (default: all)",
    )
    parser.add_argument("--output", type=Path, default=None, help="Save Markdown report to this path")
    parser.add_argument("--chunk-size", type=int, default=CHUNK_TOKENS, help=f"Characters per chunk (default: {CHUNK_TOKENS})")
    parser.add_argument("--api-key", type=str, default=None, help="Anthropic API key (or set ANTHROPIC_API_KEY env var)")
    parser.add_argument("--model", type=str, default=MODEL, help=f"Claude model to use (default: {MODEL})")
    args = parser.parse_args()

    # Resolve API key
    api_key = args.api_key or os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        console.print("[red]❌  No API key found. Set ANTHROPIC_API_KEY or pass --api-key[/red]")
        sys.exit(1)

    # Validate input
    if not args.manuscript.exists():
        console.print(f"[red]❌  File not found: {args.manuscript}[/red]")
        sys.exit(1)
    if args.manuscript.suffix.lower() != ".docx":
        console.print("[red]❌  Only .docx files are supported[/red]")
        sys.exit(1)

    client = anthropic.Anthropic(api_key=api_key)
    focus_list = ", ".join(FOCUS_AREAS[k] for k in args.focus)

    # ── Step 1: Extract text ──────────────────────────────────────────────────
    console.print()
    console.print(Panel(
        f"[bold]Manuscript:[/bold] {args.manuscript.name}\n"
        f"[bold]Focus areas:[/bold] {focus_list}\n"
        f"[bold]Model:[/bold] {args.model}",
        title="[bold]Senior Editor Agent — Trusted Data[/bold]",
        border_style="blue",
    ))
    console.print()

    with console.status("[bold blue]Extracting text from Word document...[/bold blue]"):
        full_text, estimated_pages = extract_text_from_docx(args.manuscript)
        word_count = len(full_text.split())

    console.print(f"[green]✓[/green] Extracted {word_count:,} words (~{estimated_pages} pages)")

    # ── Step 2: Chunk ─────────────────────────────────────────────────────────
    chunks = chunk_text(full_text, args.chunk_size)
    total_chunks = len(chunks)
    console.print(f"[green]✓[/green] Split into {total_chunks} chunks for multi-pass review")
    console.print()

    # ── Step 3: Per-chunk review ──────────────────────────────────────────────
    all_observations = []
    chunk_summaries = []

    with Progress(
        SpinnerColumn(),
        TextColumn("[progress.description]{task.description}"),
        BarColumn(),
        TaskProgressColumn(),
        console=console,
    ) as progress:
        task = progress.add_task("[blue]Reviewing chunks...", total=total_chunks)

        for i, chunk in enumerate(chunks):
            chunk_num = i + 1
            pages_per_chunk = estimated_pages / total_chunks
            page_start = int(i * pages_per_chunk) + 1
            page_end = int((i + 1) * pages_per_chunk)

            progress.update(task, description=f"[blue]Reviewing chunk {chunk_num}/{total_chunks} (pp. {page_start}–{page_end})...")

            prompt = CHUNK_PROMPT.format(
                chunk_num=chunk_num,
                total_chunks=total_chunks,
                page_start=page_start,
                page_end=page_end,
                total_pages=estimated_pages,
                focus_list=focus_list,
                chunk_text=chunk,
            )

            raw = call_claude(client, prompt, EDITOR_SYSTEM, f"chunk {chunk_num}")
            result = parse_json_response(raw, f"chunk {chunk_num}")

            if "observations" in result:
                all_observations.extend(result["observations"])
            if "chunk_summary" in result:
                chunk_summaries.append(f"[Chunk {chunk_num}, pp.{page_start}–{page_end}]: {result['chunk_summary']}")

            progress.advance(task)

            # Brief pause to respect rate limits
            if chunk_num < total_chunks:
                time.sleep(1)

    console.print(f"[green]✓[/green] Collected {len(all_observations)} editorial observations across {total_chunks} chunks")
    console.print()

    # ── Step 4: Synthesis ─────────────────────────────────────────────────────
    with console.status("[bold blue]Synthesising full editorial report...[/bold blue]"):
        # Organise observations for synthesis
        obs_text = json.dumps({
            "chunk_summaries": chunk_summaries,
            "observations": all_observations,
        }, indent=2)

        # Truncate if very long (keep within context)
        if len(obs_text) > 60000:
            obs_text = obs_text[:60000] + "\n... [truncated for synthesis]"

        synth_prompt = SYNTHESIS_PROMPT.format(
            total_pages=estimated_pages,
            total_chunks=total_chunks,
            focus_list=focus_list,
            all_observations=obs_text,
        )

        raw_synth = call_claude(client, synth_prompt, EDITOR_SYSTEM, "synthesis")
        report = parse_json_response(raw_synth, "synthesis")

    console.print(f"[green]✓[/green] Synthesis complete")
    console.print()

    # ── Step 5: Render ────────────────────────────────────────────────────────
    render_report(report, args.focus, estimated_pages, total_chunks)

    # ── Step 6: Save ──────────────────────────────────────────────────────────
    output_path = args.output
    if output_path is None:
        stem = args.manuscript.stem
        output_path = args.manuscript.parent / f"{stem}_editorial_review.md"

    save_markdown(report, args.focus, output_path, estimated_pages)

    # Save raw JSON alongside
    json_path = output_path.with_suffix(".json")
    json_path.write_text(json.dumps({
        "report": report,
        "chunk_summaries": chunk_summaries,
        "all_observations": all_observations,
        "meta": {
            "manuscript": str(args.manuscript),
            "pages": estimated_pages,
            "words": word_count,
            "chunks": total_chunks,
            "focus": args.focus,
            "model": args.model,
            "generated": datetime.now().isoformat(),
        }
    }, indent=2), encoding="utf-8")
    console.print(f"[green]✓ Raw data saved to:[/green] {json_path}")


if __name__ == "__main__":
    main()
