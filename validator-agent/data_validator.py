"""
data_validator.py — Local-only CSV/JSON/TSV/XLSX migration validator.
No data is ever sent to any external API or AI model.
Every finding is derived from deterministic algorithms documented inline.
"""

import argparse
import csv
import json
import math
import os
import re
import sys
from datetime import datetime
from io import StringIO
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

try:
    import pandas as pd
except ImportError:
    sys.exit("Missing dependency: pip install pandas openpyxl tabulate colorama")

try:
    from tabulate import tabulate
except ImportError:
    sys.exit("Missing dependency: pip install tabulate")

try:
    from colorama import Fore, Style, init as colorama_init
    colorama_init(autoreset=True)
except ImportError:
    sys.exit("Missing dependency: pip install colorama")

try:
    import openpyxl  # noqa: F401 — needed for pandas xlsx engine
except ImportError:
    sys.exit("Missing dependency: pip install openpyxl")

# ─────────────────────────────────────────────────────────────
# CONSTANTS
# ─────────────────────────────────────────────────────────────
PK_PATTERNS = re.compile(
    r"(^id$|_id$|^pk$|^key$|uuid|order_id|record_id|^ref$|^code$)",
    re.IGNORECASE,
)
DEFAULT_THRESHOLD = 0.35
NUMERIC_PLACES = 4
MAX_SAMPLE_DIFFS = 3
MAX_FAILING_ROWS_CONSOLE = 20
MAX_FAILING_ROWS_HTML = 500

# ─────────────────────────────────────────────────────────────
# FILE INGESTION
# Algorithm: pandas read_* dispatch on file extension.
# Auto-detects dtypes via pandas inference; headers from first row.
# ─────────────────────────────────────────────────────────────

def load_file(path: str) -> pd.DataFrame:
    """Load CSV/TSV/JSON/XLSX into a DataFrame; report shape on load."""
    p = Path(path)
    ext = p.suffix.lower()
    if not p.exists():
        sys.exit(f"{Fore.RED}File not found: {path}")

    if ext == ".csv":
        df = pd.read_csv(path, dtype=str, keep_default_na=False)
    elif ext == ".tsv":
        df = pd.read_csv(path, sep="\t", dtype=str, keep_default_na=False)
    elif ext == ".json":
        df = pd.read_json(path, dtype=str)
        df = df.astype(str)
    elif ext in (".xlsx", ".xls"):
        df = pd.read_excel(path, dtype=str)
        df = df.fillna("").astype(str)
    else:
        sys.exit(f"{Fore.RED}Unsupported file type: {ext}")

    print(
        f"{Fore.CYAN}  Loaded {Fore.WHITE}{p.name}{Fore.CYAN}: "
        f"{len(df):,} rows × {len(df.columns)} columns"
    )
    return df


# ─────────────────────────────────────────────────────────────
# COLUMN MAPPING
# Algorithm A — Levenshtein edit distance (Wagner-Fischer DP).
# Algorithm B — token overlap (Jaccard on underscore/space tokens).
# Combined score = 0.5 * (1 - normalised_edit) + 0.5 * jaccard.
# Greedy 1-to-1 assignment: highest-score pairs claimed first.
# ─────────────────────────────────────────────────────────────

def _levenshtein(a: str, b: str) -> int:
    """Wagner-Fischer DP — O(m*n) time, O(n) space."""
    a, b = a.lower(), b.lower()
    if a == b:
        return 0
    if len(a) < len(b):
        a, b = b, a
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a):
        curr = [i + 1]
        for j, cb in enumerate(b):
            curr.append(min(prev[j + 1] + 1, curr[j] + 1, prev[j] + (ca != cb)))
        prev = curr
    return prev[-1]


def _tokens(name: str) -> set:
    """Split column name on underscores and spaces for token overlap."""
    return set(re.split(r"[_\s]+", name.lower())) - {""}


def _similarity(a: str, b: str) -> float:
    """Combined similarity: 0.5 * edit_sim + 0.5 * jaccard_token."""
    max_len = max(len(a), len(b), 1)
    edit_sim = 1 - _levenshtein(a, b) / max_len
    ta, tb = _tokens(a), _tokens(b)
    union = ta | tb
    jaccard = len(ta & tb) / len(union) if union else 0.0
    return 0.5 * edit_sim + 0.5 * jaccard


def map_columns(
    cols_a: List[str],
    cols_b: List[str],
    mode: str = "auto",
    threshold: float = DEFAULT_THRESHOLD,
) -> List[Dict]:
    """
    Return list of mapping records.
    Each record: {col_a, col_b, score, algorithm, mapped}
    mode: 'auto' | 'positional' | 'exact'
    """
    mappings = []

    if mode == "exact":
        b_set = set(cols_b)
        for ca in cols_a:
            matched = ca if ca in b_set else None
            mappings.append(
                {"col_a": ca, "col_b": matched, "score": 1.0 if matched else 0.0,
                 "algorithm": "exact", "mapped": matched is not None}
            )
        used_b = {m["col_b"] for m in mappings if m["mapped"]}
        for cb in cols_b:
            if cb not in used_b:
                mappings.append(
                    {"col_a": None, "col_b": cb, "score": 0.0,
                     "algorithm": "exact", "mapped": False}
                )
        return mappings

    if mode == "positional":
        for i, ca in enumerate(cols_a):
            cb = cols_b[i] if i < len(cols_b) else None
            mappings.append(
                {"col_a": ca, "col_b": cb, "score": 1.0 if cb else 0.0,
                 "algorithm": "positional", "mapped": cb is not None}
            )
        for j in range(len(cols_a), len(cols_b)):
            mappings.append(
                {"col_a": None, "col_b": cols_b[j], "score": 0.0,
                 "algorithm": "positional", "mapped": False}
            )
        return mappings

    # auto: greedy best-match by combined similarity
    score_matrix = {
        (ca, cb): _similarity(ca, cb) for ca in cols_a for cb in cols_b
    }
    used_b: set = set()
    result: Dict[str, Optional[str]] = {}
    score_used: Dict[str, float] = {}

    sorted_pairs = sorted(score_matrix.items(), key=lambda x: -x[1])
    for (ca, cb), score in sorted_pairs:
        if ca not in result and cb not in used_b and score >= threshold:
            result[ca] = cb
            score_used[ca] = score
            used_b.add(cb)

    for ca in cols_a:
        cb = result.get(ca)
        sc = score_used.get(ca, 0.0)
        mappings.append(
            {"col_a": ca, "col_b": cb, "score": sc,
             "algorithm": f"auto(lev+token)", "mapped": cb is not None}
        )
    for cb in cols_b:
        if cb not in used_b:
            mappings.append(
                {"col_a": None, "col_b": cb, "score": 0.0,
                 "algorithm": "auto(lev+token)", "mapped": False}
            )
    return mappings


# ─────────────────────────────────────────────────────────────
# PRIMARY KEY DETECTION
# Algorithm: regex scan of column names against PK_PATTERNS.
# If multiple candidates, prefer shorter names (more specific).
# ─────────────────────────────────────────────────────────────

def detect_pk(cols: List[str]) -> Optional[str]:
    """Scan column names for common PK naming patterns; return best match."""
    candidates = [c for c in cols if PK_PATTERNS.search(c)]
    if not candidates:
        return None
    # Prefer the shorter name as it is typically more canonical
    return sorted(candidates, key=len)[0]


# ─────────────────────────────────────────────────────────────
# VALUE COMPARISON
# Algorithm: chosen by --mode flag.
# 'numeric' uses float parse + round() to NUMERIC_PLACES decimals.
# ─────────────────────────────────────────────────────────────

def compare_values(va: str, vb: str, mode: str) -> bool:
    """Return True if va and vb are considered equal under the chosen mode."""
    if mode == "exact":
        return va == vb
    if mode == "trim":
        return va.strip() == vb.strip()
    if mode == "ci":
        return va.strip().lower() == vb.strip().lower()
    if mode == "numeric":
        try:
            fa = round(float(va.strip().replace(",", "")), NUMERIC_PLACES)
            fb = round(float(vb.strip().replace(",", "")), NUMERIC_PLACES)
            return fa == fb
        except ValueError:
            return va.strip() == vb.strip()
    raise ValueError(f"Unknown comparison mode: {mode}")


# ─────────────────────────────────────────────────────────────
# MISMATCH CAUSE INFERENCE
# Algorithm: deterministic rule chain — no ML or AI.
# Each rule tests a specific string property to infer the ETL bug.
# ─────────────────────────────────────────────────────────────

def infer_cause(va: str, vb: str) -> str:
    """Deterministic rule chain to infer likely ETL mismatch cause."""
    if va.lower() == vb.lower():
        return "case normalisation issue"
    if va.strip() == vb.strip():
        return "whitespace / padding issue"
    try:
        float(va.strip().replace(",", ""))
        float(vb.strip().replace(",", ""))
        return "numeric precision or rounding issue"
    except ValueError:
        pass
    if len(va) != len(vb) and (va in vb or vb in va):
        return "possible truncation"
    return "check ETL transformation logic"


# ─────────────────────────────────────────────────────────────
# CORE VALIDATION ENGINE
# Algorithm: PK-joined row comparison.
# Rows keyed by PK value; sets compared for missing / extra.
# ─────────────────────────────────────────────────────────────

def validate(
    df_a: pd.DataFrame,
    df_b: pd.DataFrame,
    pk_a: str,
    pk_b: str,
    col_map: List[Dict],
    mode: str,
) -> Dict:
    """
    Join A and B on PK; classify each row as pass/fail/missing/extra.
    Returns a results dict consumed by reporting functions.
    """
    # Build rename map B→A column names for uniform comparison
    b_to_a: Dict[str, str] = {}
    for m in col_map:
        if m["mapped"] and m["col_a"] and m["col_b"]:
            b_to_a[m["col_b"]] = m["col_a"]

    # Rename B columns to A names
    df_b_renamed = df_b.rename(columns=b_to_a)

    # Shared columns after rename (excludes unmapped)
    shared_cols = [c for c in df_a.columns if c in df_b_renamed.columns and c != pk_a]

    keys_a = set(df_a[pk_a].tolist())
    keys_b = set(df_b_renamed[pk_b if pk_b in df_b_renamed.columns else pk_a].tolist())

    missing_in_b = sorted(keys_a - keys_b)
    extra_in_b = sorted(keys_b - keys_a)
    common_keys = keys_a & keys_b

    # Index both DataFrames by PK for O(1) lookup
    idx_a = df_a.set_index(pk_a)
    pk_b_renamed = b_to_a.get(pk_b, pk_b)
    idx_b = df_b_renamed.set_index(pk_b_renamed if pk_b_renamed in df_b_renamed.columns else pk_a)

    row_results: List[Dict] = []
    col_stats: Dict[str, Dict] = {
        c: {"matched": 0, "mismatched": 0, "null_a": 0, "null_b": 0, "samples": []}
        for c in shared_cols
    }

    for pk_val in sorted(common_keys):
        row_a = idx_a.loc[pk_val]
        row_b = idx_b.loc[pk_val]
        diffs = []
        for col in shared_cols:
            va = str(row_a.get(col, "")) if col in row_a.index else ""
            vb = str(row_b.get(col, "")) if col in row_b.index else ""
            if va == "":
                col_stats[col]["null_a"] += 1
            if vb == "":
                col_stats[col]["null_b"] += 1
            if compare_values(va, vb, mode):
                col_stats[col]["matched"] += 1
            else:
                col_stats[col]["mismatched"] += 1
                diffs.append({"col_a": col, "col_b": b_to_a.get(col, col),
                               "val_a": va, "val_b": vb})
                if len(col_stats[col]["samples"]) < MAX_SAMPLE_DIFFS:
                    col_stats[col]["samples"].append(
                        {"pk": pk_val, "val_a": va, "val_b": vb}
                    )

        status = "fail" if diffs else "pass"
        row_results.append({"pk": pk_val, "status": status, "diffs": diffs})

    # Augment with missing/extra rows
    for pk_val in missing_in_b:
        row_results.append({"pk": pk_val, "status": "missing_in_b", "diffs": []})
    for pk_val in extra_in_b:
        row_results.append({"pk": pk_val, "status": "extra_in_b", "diffs": []})

    total_comparable = len(common_keys)
    passing = sum(1 for r in row_results if r["status"] == "pass")
    pass_rate = passing / total_comparable if total_comparable else 0.0

    return {
        "row_results": row_results,
        "col_stats": col_stats,
        "shared_cols": shared_cols,
        "missing_in_b": missing_in_b,
        "extra_in_b": extra_in_b,
        "common_keys": sorted(common_keys),
        "pass_rate": pass_rate,
        "passing": passing,
        "total_comparable": total_comparable,
        "b_to_a": b_to_a,
    }


# ─────────────────────────────────────────────────────────────
# RULE-BASED FINDINGS GENERATOR
# Algorithm: threshold comparisons + mismatch cause inference.
# Every finding cites the specific metric that triggered it.
# ─────────────────────────────────────────────────────────────

def generate_findings(results: Dict, col_map: List[Dict]) -> List[Dict]:
    """
    Produce human-readable findings from validation numbers.
    All logic is deterministic — no AI or external calls.
    Returns list of {level, message} dicts. level: warn|info|error
    """
    findings = []
    missing = results["missing_in_b"]
    extra = results["extra_in_b"]
    col_stats = results["col_stats"]

    if missing:
        findings.append({
            "level": "warn",
            "message": (
                f"{len(missing)} record(s) in A are missing from B — "
                "possible sync gap, filter rule, or dropped rows during ETL."
            ),
        })

    if extra:
        findings.append({
            "level": "info",
            "message": (
                f"{len(extra)} record(s) in B have no match in A — "
                "possible duplicate inserts or rows added post-export."
            ),
        })

    unmapped_a = [m["col_a"] for m in col_map if not m["mapped"] and m["col_a"]]
    unmapped_b = [m["col_b"] for m in col_map if not m["mapped"] and m["col_b"]]
    if unmapped_a:
        findings.append({
            "level": "warn",
            "message": (
                f"Column(s) in A not mapped to B: {unmapped_a} — "
                "verify these were intentionally dropped."
            ),
        })
    if unmapped_b:
        findings.append({
            "level": "info",
            "message": (
                f"Column(s) in B not mapped from A: {unmapped_b} — "
                "these may be new fields populated by B's ETL."
            ),
        })

    # Per-column mismatch analysis: infer cause from sample diffs
    for col, stats in col_stats.items():
        if stats["mismatched"] == 0:
            continue
        causes = set()
        for sample in stats["samples"]:
            causes.add(infer_cause(sample["val_a"], sample["val_b"]))
        pct = stats["mismatched"] / max(1, stats["matched"] + stats["mismatched"]) * 100
        cause_str = "; ".join(sorted(causes))
        findings.append({
            "level": "warn",
            "message": (
                f"Column '{col}': {stats['mismatched']} mismatch(es) "
                f"({pct:.1f}%) — likely cause: {cause_str}."
            ),
        })

    return findings


# ─────────────────────────────────────────────────────────────
# VERDICT
# Algorithm: pass_rate thresholds as specified in requirements.
# ─────────────────────────────────────────────────────────────

def verdict(pass_rate: float) -> Tuple[str, str]:
    """Map pass rate to (label, color) verdict."""
    if pass_rate == 1.0:
        return "READY TO MIGRATE", Fore.GREEN
    if pass_rate >= 0.90:
        return "MINOR FIXES NEEDED", Fore.YELLOW
    if pass_rate >= 0.70:
        return "SIGNIFICANT ISSUES — fix before migrating", Fore.YELLOW
    return "BLOCKED — data quality too low", Fore.RED


# ─────────────────────────────────────────────────────────────
# CONSOLE OUTPUT
# ─────────────────────────────────────────────────────────────

def _bar(rate: float, width: int = 40) -> str:
    """ASCII progress bar for pass rate."""
    filled = round(rate * width)
    bar = "█" * filled + "░" * (width - filled)
    color = Fore.GREEN if rate >= 0.9 else (Fore.YELLOW if rate >= 0.7 else Fore.RED)
    return f"{color}[{bar}]{Style.RESET_ALL} {rate*100:.1f}%"


def _section(title: str) -> None:
    width = 70
    line = "━" * width
    print(f"\n{Fore.CYAN}{line}")
    print(f"  {title}")
    print(f"{line}{Style.RESET_ALL}")


def print_col_map(col_map: List[Dict]) -> None:
    _section("SCHEMA MAPPING")
    rows = []
    for m in col_map:
        ca = m["col_a"] or "(none)"
        cb = m["col_b"] or "(none)"
        score = f"{m['score']:.3f}" if m["mapped"] else "—"
        status = f"{Fore.GREEN}✓ mapped{Style.RESET_ALL}" if m["mapped"] else f"{Fore.RED}✗ unmapped{Style.RESET_ALL}"
        rows.append([ca, cb, score, m["algorithm"], status])
    print(tabulate(rows, headers=["Column A", "Column B", "Score", "Algorithm", "Status"],
                   tablefmt="simple"))


def print_summary(results: Dict, findings: List[Dict]) -> None:
    _section("SUMMARY STATISTICS")
    pr = results["pass_rate"]
    print(f"  Pass rate    : {_bar(pr)}")
    print(f"  Passing rows : {Fore.GREEN}{results['passing']}{Style.RESET_ALL} / {results['total_comparable']}")
    print(f"  Missing in B : {Fore.YELLOW}{len(results['missing_in_b'])}{Style.RESET_ALL}")
    print(f"  Extra in B   : {Fore.CYAN}{len(results['extra_in_b'])}{Style.RESET_ALL}")

    _section("FINDINGS")
    for f in findings:
        color = Fore.YELLOW if f["level"] == "warn" else (Fore.RED if f["level"] == "error" else Fore.CYAN)
        prefix = {"warn": "⚠ WARN", "info": "ℹ INFO", "error": "✖ ERROR"}.get(f["level"], "")
        print(f"  {color}{prefix}{Style.RESET_ALL}  {f['message']}")
    if not findings:
        print(f"  {Fore.GREEN}No issues found.{Style.RESET_ALL}")


def print_col_stats(results: Dict) -> None:
    _section("COLUMN STATISTICS")
    rows = []
    for col, s in results["col_stats"].items():
        total = s["matched"] + s["mismatched"]
        pct = f"{s['mismatched']/max(1,total)*100:.1f}%"
        color = Fore.GREEN if s["mismatched"] == 0 else Fore.YELLOW
        rows.append([
            col,
            f"{color}{s['matched']}{Style.RESET_ALL}",
            f"{Fore.RED if s['mismatched'] else ''}{s['mismatched']}{Style.RESET_ALL}",
            pct,
            s["null_a"],
            s["null_b"],
        ])
    print(tabulate(rows,
                   headers=["Column", "Matched", "Mismatched", "Mismatch%", "NullA", "NullB"],
                   tablefmt="simple"))

    # Sample diffs per column
    for col, s in results["col_stats"].items():
        if s["samples"]:
            print(f"\n  {Fore.YELLOW}Sample diffs — {col}:{Style.RESET_ALL}")
            srows = [[sp["pk"], sp["val_a"], sp["val_b"]] for sp in s["samples"]]
            print(tabulate(srows, headers=["PK", "Value A", "Value B"], tablefmt="simple"))


def print_failing_rows(results: Dict) -> None:
    failing = [r for r in results["row_results"] if r["status"] == "fail"]
    if not failing:
        return
    _section(f"FAILING ROWS (first {MAX_FAILING_ROWS_CONSOLE})")
    shown = failing[:MAX_FAILING_ROWS_CONSOLE]
    for row in shown:
        print(f"  {Fore.RED}PK={row['pk']}{Style.RESET_ALL}")
        drows = [[d["col_a"], d["val_a"], d["val_b"]] for d in row["diffs"]]
        print(tabulate(drows, headers=["Column", "Value A", "Value B"], tablefmt="simple"))
        print()


def print_missing_extra(results: Dict) -> None:
    if results["missing_in_b"]:
        _section("MISSING IN B (PKs in A with no match in B)")
        print(f"  {Fore.YELLOW}{', '.join(str(p) for p in results['missing_in_b'])}{Style.RESET_ALL}")
    if results["extra_in_b"]:
        _section("EXTRA IN B (PKs in B with no match in A)")
        print(f"  {Fore.CYAN}{', '.join(str(p) for p in results['extra_in_b'])}{Style.RESET_ALL}")


def print_verdict(results: Dict) -> None:
    _section("MIGRATION VERDICT")
    label, color = verdict(results["pass_rate"])
    width = 70
    pad = (width - len(label) - 4) // 2
    print(f"\n  {color}{'═'*width}")
    print(f"  {'':>{pad}}{label}")
    print(f"  {'═'*width}{Style.RESET_ALL}\n")


# ─────────────────────────────────────────────────────────────
# HTML REPORT
# Self-contained single file — no external dependencies.
# ─────────────────────────────────────────────────────────────

def _html_escape(s: str) -> str:
    return (s.replace("&", "&amp;").replace("<", "&lt;")
             .replace(">", "&gt;").replace('"', "&quot;"))


def export_html(
    results: Dict,
    col_map: List[Dict],
    findings: List[Dict],
    path: str,
    file_a: str,
    file_b: str,
    mode: str,
    map_mode: str,
) -> None:
    """Generate a self-contained HTML report with tabbed sections."""
    pr = results["pass_rate"]
    bar_color = "#22c55e" if pr >= 0.9 else ("#eab308" if pr >= 0.7 else "#ef4444")
    verdict_label, _ = verdict(pr)

    def tbl(headers, rows, cap=None):
        cols_html = "".join(f"<th>{_html_escape(h)}</th>" for h in headers)
        rows_html = ""
        for r in rows:
            cells = "".join(f"<td>{_html_escape(str(c))}</td>" for c in r)
            rows_html += f"<tr>{cells}</tr>"
        note = f"<p class='note'>Showing first {cap} rows.</p>" if cap else ""
        return f"<table><thead><tr>{cols_html}</tr></thead><tbody>{rows_html}</tbody></table>{note}"

    # Schema map tab
    map_rows = [
        [m["col_a"] or "(none)", m["col_b"] or "(none)",
         f"{m['score']:.3f}" if m["mapped"] else "—",
         m["algorithm"],
         "✓" if m["mapped"] else "✗"]
        for m in col_map
    ]
    schema_tab = tbl(["Column A", "Column B", "Score", "Algorithm", "Mapped"], map_rows)

    # Row results tab
    row_data = results["row_results"]
    capped = len(row_data) > MAX_FAILING_ROWS_HTML
    shown_rows = row_data[:MAX_FAILING_ROWS_HTML]
    rr_rows = []
    for r in shown_rows:
        diff_str = "; ".join(
            f"{d['col_a']}: [{_html_escape(d['val_a'])}] → [{_html_escape(d['val_b'])}]"
            for d in r["diffs"]
        ) if r["diffs"] else ""
        rr_rows.append([r["pk"], r["status"], diff_str])
    row_tab = tbl(["PK", "Status", "Diffs"], rr_rows, cap=MAX_FAILING_ROWS_HTML if capped else None)

    # Column stats tab
    cs_rows = []
    for col, s in results["col_stats"].items():
        total = s["matched"] + s["mismatched"]
        pct = f"{s['mismatched']/max(1,total)*100:.1f}%"
        sample_txt = " | ".join(
            f"pk={sp['pk']}: {_html_escape(sp['val_a'])}→{_html_escape(sp['val_b'])}"
            for sp in s["samples"]
        )
        cs_rows.append([col, s["matched"], s["mismatched"], pct, s["null_a"], s["null_b"], sample_txt])
    col_tab = tbl(["Column", "Matched", "Mismatched", "Mismatch%", "NullA", "NullB", "Samples"], cs_rows)

    # Findings HTML
    finding_items = ""
    for f in findings:
        cls = {"warn": "warn", "info": "info", "error": "error"}.get(f["level"], "info")
        icon = {"warn": "⚠", "info": "ℹ", "error": "✖"}.get(f["level"], "")
        finding_items += f'<li class="{cls}">{icon} {_html_escape(f["message"])}</li>'
    if not finding_items:
        finding_items = "<li class='pass'>✓ No issues found.</li>"

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Migration Validation Report</title>
<style>
  :root {{
    --green:#22c55e;--yellow:#eab308;--red:#ef4444;--blue:#3b82f6;
    --bg:#0f172a;--card:#1e293b;--border:#334155;--text:#e2e8f0;--muted:#94a3b8;
  }}
  * {{ box-sizing:border-box; margin:0; padding:0; }}
  body {{ font-family:system-ui,sans-serif; background:var(--bg); color:var(--text); padding:2rem; }}
  h1 {{ font-size:1.5rem; margin-bottom:0.25rem; }}
  .subtitle {{ color:var(--muted); font-size:0.875rem; margin-bottom:2rem; }}
  .cards {{ display:flex; gap:1rem; flex-wrap:wrap; margin-bottom:2rem; }}
  .card {{ background:var(--card); border:1px solid var(--border); border-radius:0.75rem;
           padding:1.25rem 1.5rem; min-width:150px; }}
  .card .label {{ font-size:0.75rem; color:var(--muted); text-transform:uppercase; letter-spacing:.05em; }}
  .card .value {{ font-size:1.75rem; font-weight:700; margin-top:0.25rem; }}
  .progress-wrap {{ background:var(--card); border:1px solid var(--border); border-radius:0.75rem;
                    padding:1.25rem 1.5rem; margin-bottom:2rem; }}
  .progress-label {{ font-size:0.875rem; color:var(--muted); margin-bottom:0.5rem; }}
  .progress-bar-bg {{ background:#1e3a2f; border-radius:9999px; height:18px; overflow:hidden; }}
  .progress-bar {{ height:100%; border-radius:9999px; background:{bar_color};
                   width:{pr*100:.2f}%; transition:width .4s; }}
  .verdict {{ font-size:1.1rem; font-weight:700; margin-top:0.75rem; color:{bar_color}; }}
  .findings {{ background:var(--card); border:1px solid var(--border); border-radius:0.75rem;
               padding:1.25rem 1.5rem; margin-bottom:2rem; }}
  .findings h2 {{ font-size:0.9rem; text-transform:uppercase; letter-spacing:.05em;
                  color:var(--muted); margin-bottom:0.75rem; }}
  .findings ul {{ list-style:none; display:flex; flex-direction:column; gap:0.4rem; }}
  .findings li {{ font-size:0.875rem; padding:0.4rem 0.6rem; border-radius:0.4rem; }}
  .findings .warn {{ background:#422006; color:#fed7aa; }}
  .findings .info {{ background:#0c2340; color:#bae6fd; }}
  .findings .error {{ background:#3b0a0a; color:#fca5a5; }}
  .findings .pass {{ background:#052e16; color:#bbf7d0; }}
  .tabs {{ background:var(--card); border:1px solid var(--border); border-radius:0.75rem; overflow:hidden; }}
  .tab-buttons {{ display:flex; border-bottom:1px solid var(--border); }}
  .tab-btn {{ padding:0.75rem 1.25rem; font-size:0.875rem; cursor:pointer; border:none;
              background:transparent; color:var(--muted); }}
  .tab-btn.active {{ color:var(--text); border-bottom:2px solid var(--blue); }}
  .tab-content {{ display:none; padding:1rem; overflow-x:auto; }}
  .tab-content.active {{ display:block; }}
  table {{ border-collapse:collapse; width:100%; font-size:0.8rem; }}
  th {{ background:#0f172a; color:var(--muted); text-align:left; padding:0.5rem 0.75rem;
        font-weight:600; text-transform:uppercase; font-size:0.7rem; letter-spacing:.05em; }}
  td {{ padding:0.4rem 0.75rem; border-bottom:1px solid var(--border); vertical-align:top; }}
  tr:hover td {{ background:#1a2744; }}
  .note {{ font-size:0.75rem; color:var(--muted); margin-top:0.5rem; padding:0.25rem 0.5rem; }}
  .privacy {{ display:inline-flex; align-items:center; gap:0.4rem; background:#052e16;
              color:#bbf7d0; font-size:0.75rem; padding:0.35rem 0.75rem; border-radius:9999px;
              margin-bottom:1.5rem; }}
  .meta {{ color:var(--muted); font-size:0.75rem; margin-bottom:1rem; }}
</style>
</head>
<body>
<div class="privacy">🔒 100% local — no data sent externally</div>
<h1>Migration Validation Report</h1>
<p class="subtitle">Generated: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")} &nbsp;|&nbsp;
  Source: <code>{_html_escape(file_a)}</code> → <code>{_html_escape(file_b)}</code> &nbsp;|&nbsp;
  Mode: {_html_escape(mode)} / {_html_escape(map_mode)}</p>

<div class="cards">
  <div class="card"><div class="label">Pass Rate</div>
    <div class="value" style="color:{bar_color}">{pr*100:.1f}%</div></div>
  <div class="card"><div class="label">Passing Rows</div>
    <div class="value" style="color:var(--green)">{results['passing']}</div></div>
  <div class="card"><div class="label">Failing Rows</div>
    <div class="value" style="color:var(--red)">{sum(1 for r in results['row_results'] if r['status']=='fail')}</div></div>
  <div class="card"><div class="label">Missing in B</div>
    <div class="value" style="color:var(--yellow)">{len(results['missing_in_b'])}</div></div>
  <div class="card"><div class="label">Extra in B</div>
    <div class="value" style="color:var(--blue)">{len(results['extra_in_b'])}</div></div>
  <div class="card"><div class="label">Total Compared</div>
    <div class="value">{results['total_comparable']}</div></div>
</div>

<div class="progress-wrap">
  <div class="progress-label">Overall pass rate</div>
  <div class="progress-bar-bg"><div class="progress-bar"></div></div>
  <div class="verdict">{_html_escape(verdict_label)}</div>
</div>

<div class="findings">
  <h2>Findings</h2>
  <ul>{finding_items}</ul>
</div>

<div class="tabs">
  <div class="tab-buttons">
    <button class="tab-btn active" onclick="showTab('schema',this)">Schema Map</button>
    <button class="tab-btn" onclick="showTab('rows',this)">Row Results</button>
    <button class="tab-btn" onclick="showTab('cols',this)">Column Stats</button>
  </div>
  <div id="schema" class="tab-content active">{schema_tab}</div>
  <div id="rows" class="tab-content">{row_tab}</div>
  <div id="cols" class="tab-content">{col_tab}</div>
</div>

<script>
function showTab(id, btn) {{
  document.querySelectorAll('.tab-content').forEach(el => el.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(el => el.classList.remove('active'));
  document.getElementById(id).classList.add('active');
  btn.classList.add('active');
}}
</script>
</body>
</html>"""

    Path(path).write_text(html, encoding="utf-8")
    print(f"{Fore.GREEN}  HTML report saved → {path}{Style.RESET_ALL}")


# ─────────────────────────────────────────────────────────────
# CSV DIFF EXPORT
# ─────────────────────────────────────────────────────────────

def export_csv_diff(results: Dict, path: str) -> None:
    """Export one row per field difference to a CSV file."""
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["pk", "status", "col_a", "col_b", "val_a", "val_b"])
        for row in results["row_results"]:
            if row["status"] in ("missing_in_b", "extra_in_b"):
                writer.writerow([row["pk"], row["status"], "", "", "", ""])
            elif row["status"] == "fail":
                for d in row["diffs"]:
                    writer.writerow([row["pk"], "fail", d["col_a"], d["col_b"],
                                     d["val_a"], d["val_b"]])
    print(f"{Fore.GREEN}  CSV diff saved → {path}{Style.RESET_ALL}")


# ─────────────────────────────────────────────────────────────
# DEMO MODE
# ─────────────────────────────────────────────────────────────

def run_demo() -> None:
    """Generate demo files via generate_demo.py and validate them."""
    demo_script = Path(__file__).parent / "generate_demo.py"
    if not demo_script.exists():
        sys.exit(f"{Fore.RED}generate_demo.py not found alongside data_validator.py")
    import subprocess
    subprocess.run([sys.executable, str(demo_script)], check=True)
    print(f"\n{Fore.CYAN}Running validation on generated demo files...{Style.RESET_ALL}\n")
    args = [
        sys.executable, __file__,
        "--a", "crm_export.csv",
        "--b", "erp_import.csv",
        "--mode", "trim",
        "--map-mode", "auto",
        "--report", "demo_report.html",
        "--csv", "demo_diff.csv",
    ]
    import subprocess as sp
    sp.run(args, check=False)


# ─────────────────────────────────────────────────────────────
# CLI ENTRY POINT
# ─────────────────────────────────────────────────────────────

def main() -> None:
    parser = argparse.ArgumentParser(
        description="Local-only data migration validator — no external API calls.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("--a", metavar="FILE", help="Source file (Software A)")
    parser.add_argument("--b", metavar="FILE", help="Target file (Software B)")
    parser.add_argument("--pk", metavar="COLUMN", help="Primary key column in A (auto-detected if omitted)")
    parser.add_argument("--mode", choices=["exact", "trim", "ci", "numeric"], default="trim",
                        help="Value comparison mode (default: trim)")
    parser.add_argument("--map-mode", dest="map_mode",
                        choices=["auto", "positional", "exact"], default="auto",
                        help="Column mapping strategy (default: auto)")
    parser.add_argument("--threshold", type=float, default=DEFAULT_THRESHOLD,
                        help=f"Auto-mapping similarity threshold (default: {DEFAULT_THRESHOLD})")
    parser.add_argument("--report", metavar="PATH", help="Export HTML report to PATH")
    parser.add_argument("--csv", metavar="PATH", help="Export CSV diff to PATH")
    parser.add_argument("--demo", action="store_true",
                        help="Generate demo files and run validation")
    args = parser.parse_args()

    if args.demo:
        run_demo()
        return

    if not args.a or not args.b:
        parser.error("--a and --b are required (or use --demo)")

    print(f"\n{Fore.CYAN}{'━'*70}")
    print(f"  DATA MIGRATION VALIDATOR  |  100% local — no external API calls")
    print(f"{'━'*70}{Style.RESET_ALL}")

    _section("LOADING FILES")
    df_a = load_file(args.a)
    df_b = load_file(args.b)

    _section("DETECTING PRIMARY KEY")
    pk_a = args.pk or detect_pk(list(df_a.columns))
    if not pk_a:
        sys.exit(f"{Fore.RED}Could not auto-detect primary key. Use --pk to specify one.")
    print(f"  Primary key in A: {Fore.WHITE}{pk_a}{Style.RESET_ALL}")

    _section("MAPPING COLUMNS")
    col_map = map_columns(
        list(df_a.columns), list(df_b.columns), mode=args.map_mode, threshold=args.threshold
    )

    # Resolve PK column in B
    pk_b_entry = next((m for m in col_map if m["col_a"] == pk_a and m["mapped"]), None)
    if not pk_b_entry:
        sys.exit(
            f"{Fore.RED}Could not resolve PK '{pk_a}' in B. "
            "Try --map-mode exact or --pk to specify the B-side column directly."
        )
    pk_b = pk_b_entry["col_b"]
    print(f"  Primary key in B: {Fore.WHITE}{pk_b}{Style.RESET_ALL}")

    print_col_map(col_map)

    _section("RUNNING VALIDATION")
    print(f"  Comparison mode : {Fore.WHITE}{args.mode}{Style.RESET_ALL}")
    results = validate(df_a, df_b, pk_a, pk_b, col_map, args.mode)
    findings = generate_findings(results, col_map)

    print_summary(results, findings)
    print_col_stats(results)
    print_failing_rows(results)
    print_missing_extra(results)
    print_verdict(results)

    if args.report:
        _section("EXPORTING HTML REPORT")
        export_html(results, col_map, findings, args.report,
                    args.a, args.b, args.mode, args.map_mode)

    if args.csv:
        _section("EXPORTING CSV DIFF")
        export_csv_diff(results, args.csv)


if __name__ == "__main__":
    main()
