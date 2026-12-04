#!/usr/bin/env python3
"""Safe DOCX inspection, auditing, and run-preserving replacement helper."""

from __future__ import annotations

import argparse
from datetime import datetime
import json
from pathlib import Path
import re
import shutil
import sys

from docx import Document
from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
W = f"{{{W_NS}}}"
M = f"{{{M_NS}}}"

SKIP_TAGS = {W + "proofErr", W + "bookmarkStart", W + "bookmarkEnd"}
ALLOWED_TEXT_RUN_CHILDREN = {W + "rPr", W + "t", W + "lastRenderedPageBreak"}
DEFAULT_PLACEHOLDERS = ["待补充", "待完善", "待核实", "待定", "TBD", "TODO"]


def iter_tables_recursive(tables):
    """Yield every table in document order, including nested tables."""
    for tbl in tables:
        yield tbl
        seen_tcs = set()
        for row in tbl.rows:
            for cell in row.cells:
                if cell._tc in seen_tcs:
                    continue
                seen_tcs.add(cell._tc)
                yield from iter_tables_recursive(cell.tables)


def iter_all_paragraphs(doc: Document):
    """Yield all body paragraphs and table cell paragraphs (deduplicated merged cells)."""
    for p in doc.paragraphs:
        yield p
    for tbl in iter_tables_recursive(doc.tables):
        seen_tcs = set()
        for row in tbl.rows:
            for cell in row.cells:
                if cell._tc in seen_tcs:
                    continue
                seen_tcs.add(cell._tc)
                yield from cell.paragraphs


def get_vert_align(r_el) -> str | None:
    """Return 'superscript', 'subscript', or None for a <w:r> element."""
    rpr = r_el.find(W + "rPr")
    if rpr is None:
        return None
    va = rpr.find(W + "vertAlign")
    return va.get(W + "val") if va is not None else None


def is_pure_text_run(el, allow_script_runs: bool = False) -> bool:
    """Return True if el is a pure text <w:r> safe for span replacement."""
    if el.tag != W + "r":
        return False
    for child in el:
        if child.tag not in ALLOWED_TEXT_RUN_CHILDREN:
            return False
    if el.find(W + "t") is None:
        return False
    if not allow_script_runs and get_vert_align(el) in ("superscript", "subscript"):
        return False
    return True


def get_run_text(r_el) -> str:
    """Concatenate all <w:t> text inside a <w:r> element."""
    return "".join(t.text or "" for t in r_el.findall(W + "t"))


def set_run_text(r_el, text: str) -> None:
    """Update a <w:r> element's <w:t> text while preserving its <w:rPr>."""
    t_els = r_el.findall(W + "t")
    if not t_els:
        return
    t_els[0].text = text
    if text.startswith(" ") or text.endswith(" "):
        t_els[0].set(XML_SPACE, "preserve")
    elif XML_SPACE in t_els[0].attrib:
        del t_els[0].attrib[XML_SPACE]
    for extra in t_els[1:]:
        r_el.remove(extra)


def render_paragraph_with_markers(p_el) -> str:
    """Render paragraph text with inline {MATH}/{IMG} markers for safe inspection."""
    parts = []
    for child in p_el:
        if child.tag == W + "r":
            if child.find(".//" + W + "object") is not None:
                parts.append("{AXMATH}")
            elif child.find(".//" + W + "drawing") is not None:
                parts.append("{IMG}")
            else:
                parts.append(get_run_text(child))
        elif child.tag in (M + "oMath", M + "oMathPara"):
            parts.append("{OMATH}")
        elif child.tag == W + "hyperlink":
            parts.append("".join(get_run_text(r) for r in child.findall(W + "r")))
    return "".join(parts).strip()


def replace_in_segments(p_el, old: str, new: str, allow_script_runs: bool = False) -> int:
    """Replace `old` with `new` inside contiguous pure-text run segments."""
    segments = []
    cur = []
    for child in p_el:
        if is_pure_text_run(child, allow_script_runs=allow_script_runs):
            cur.append(child)
        elif child.tag in SKIP_TAGS:
            continue
        elif cur:
            segments.append(cur)
            cur = []
    if cur:
        segments.append(cur)

    count = 0
    for seg in segments:
        full = "".join(get_run_text(r) for r in seg)
        if old not in full:
            continue
        pos = 0
        while True:
            found = full.find(old, pos)
            if found == -1:
                break
            end = found + len(old)
            cur_pos = 0
            replaced_inserted = False
            for r_el in seg:
                rt = get_run_text(r_el)
                r_start = cur_pos
                r_end = cur_pos + len(rt)
                cur_pos = r_end
                if r_end <= found or r_start >= end:
                    continue
                prefix = rt[: max(0, found - r_start)]
                suffix = rt[max(0, end - r_start) :]
                if not replaced_inserted:
                    set_run_text(r_el, prefix + new + suffix)
                    replaced_inserted = True
                else:
                    set_run_text(r_el, prefix + suffix)
            count += 1
            full = "".join(get_run_text(r) for r in seg)
            pos = found + len(new)
    return count


def collect_invariants(doc: Document) -> dict:
    """Collect structural invariants to verify non-destructive DOCX edits."""
    xml_str = etree.tostring(doc.element.body, encoding="unicode")
    ref_nums = []
    for p in iter_all_paragraphs(doc):
        m = re.match(r"^\[(\d+)\]\s+", p.text.strip())
        if m:
            ref_nums.append(int(m.group(1)))

    unique_refs = sorted(set(ref_nums))
    expected = list(range(1, max(unique_refs) + 1)) if unique_refs else []
    missing_refs = sorted(set(expected) - set(unique_refs))

    return {
        "axmath_count": xml_str.count("Equation.AxMath"),
        "ole_object_count": len(doc.element.body.findall(".//" + W + "object")),
        "omath_count": len(doc.element.body.findall(".//" + M + "oMath")),
        "drawing_count": len(doc.element.body.findall(".//" + W + "drawing")),
        "table_count": sum(1 for _ in iter_tables_recursive(doc.tables)),
        "ref_total": len(ref_nums),
        "ref_unique": len(unique_refs),
        "ref_contiguous": (unique_refs == expected) if unique_refs else True,
        "ref_missing": missing_refs,
    }


def cmd_dump(args) -> int:
    doc = Document(args.docx)
    lines = ["=== BODY PARAGRAPHS ==="]
    for i, p in enumerate(doc.paragraphs):
        txt = render_paragraph_with_markers(p._p)
        if txt:
            lines.append(f"[P{i}] {txt}")

    for t_idx, tbl in enumerate(iter_tables_recursive(doc.tables)):
        lines.append(f"\n=== TABLE {t_idx} (rows={len(tbl.rows)}) ===")
        for r_idx, row in enumerate(tbl.rows):
            seen_tcs = set()
            c_idx = 0
            for cell in row.cells:
                if cell._tc in seen_tcs:
                    continue
                seen_tcs.add(cell._tc)
                cell_lines = [
                    render_paragraph_with_markers(p._p) for p in cell.paragraphs
                ]
                cell_lines = [ln for ln in cell_lines if ln]
                if cell_lines:
                    lines.append(f"[T{t_idx}_R{r_idx}_C{c_idx}]")
                    lines.extend(cell_lines)
                    lines.append("")
                c_idx += 1

    output = "\n".join(lines)
    if args.out:
        out_path = Path(args.out)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(output, encoding="utf-8")
        print(f"Dumped {len(lines)} lines to {out_path}")
    else:
        print(output)
    return 0


def load_watch_terms(args) -> list[str]:
    terms = []
    if getattr(args, "terms", None):
        terms.extend([t.strip() for t in args.terms.split(",") if t.strip()])
    if getattr(args, "terms_file", None):
        p = Path(args.terms_file)
        raw = p.read_text(encoding="utf-8")
        if p.suffix.lower() == ".json":
            data = json.loads(raw)
            if isinstance(data, list):
                terms.extend(str(x) for x in data if str(x).strip())
            elif isinstance(data, dict):
                terms.extend(str(x) for x in data.get("banned_terms", []) if str(x).strip())
        else:
            terms.extend(ln.strip() for ln in raw.splitlines() if ln.strip())
    return list(dict.fromkeys(terms))


def cmd_audit(args) -> int:
    doc = Document(args.docx)
    inv = collect_invariants(doc)
    full_text = "\n".join(p.text for p in iter_all_paragraphs(doc))

    placeholders = {
        tok: full_text.count(tok)
        for tok in DEFAULT_PLACEHOLDERS
        if full_text.count(tok) > 0
    }
    watch_terms = load_watch_terms(args)
    term_hits = {
        term: full_text.count(term)
        for term in watch_terms
        if full_text.count(term) > 0
    }

    report = {
        "file": str(args.docx),
        "invariants": inv,
        "placeholders_found": placeholders,
        "watch_term_hits": term_hits,
    }
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0


def cmd_apply(args) -> int:
    docx_path = Path(args.docx)
    spec = json.loads(Path(args.spec).read_text(encoding="utf-8"))
    replacements = spec.get("replacements", [])
    banned_terms = spec.get("banned_terms", [])

    doc = Document(str(docx_path))
    before = collect_invariants(doc)
    paras = list(iter_all_paragraphs(doc))

    counts = []
    missing_rules = []
    for item in replacements:
        old = item["old"]
        new = item["new"]
        min_count = item.get("min_count", 1)
        allow_scripts = item.get("allow_script_runs", False)
        total = sum(
            replace_in_segments(p._p, old, new, allow_script_runs=allow_scripts)
            for p in paras
        )
        counts.append({"old": old[:40], "new": new[:40], "count": total})
        if total < min_count:
            missing_rules.append({"old": old, "expected_min": min_count, "actual": total})

    if missing_rules:
        print("ERROR: Replacement rules did not match expected count:", file=sys.stderr)
        print(json.dumps(missing_rules, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1

    after = collect_invariants(doc)
    for key in ("axmath_count", "ole_object_count", "omath_count", "drawing_count", "table_count", "ref_unique"):
        if before[key] != after[key]:
            print(f"ERROR: Invariant mismatch on {key}: before={before[key]}, after={after[key]}", file=sys.stderr)
            return 2

    full_text = "\n".join(p.text for p in iter_all_paragraphs(doc))
    residual = {t: full_text.count(t) for t in banned_terms if full_text.count(t) > 0}
    if residual:
        print("ERROR: Residual banned terms remain after replacement:", file=sys.stderr)
        print(json.dumps(residual, ensure_ascii=False, indent=2), file=sys.stderr)
        return 3

    backup_path = None
    if not args.dry_run:
        if not args.no_backup:
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            bdir = Path(args.backup_dir) if args.backup_dir else docx_path.parent / "backups" / f"{stamp}_润色前"
            bdir.mkdir(parents=True, exist_ok=True)
            backup_path = bdir / docx_path.name
            shutil.copy2(docx_path, backup_path)
        doc.save(str(docx_path))

    result = {
        "dry_run": bool(args.dry_run),
        "backup": str(backup_path) if backup_path else None,
        "applied": len(counts),
        "total_replacements": sum(c["count"] for c in counts),
        "invariants": after,
        "residual_banned_terms": residual,
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Safe DOCX academic polish helper")
    sub = parser.add_subparsers(dest="command", required=True)

    p_dump = sub.add_parser("dump", help="Extract paragraphs and tables with formula/image markers")
    p_dump.add_argument("docx", help="Target .docx path")
    p_dump.add_argument("--out", help="Optional output text file")
    p_dump.set_defaults(func=cmd_dump)

    p_audit = sub.add_parser("audit", help="Audit formulas, images, tables, references, and watch terms")
    p_audit.add_argument("docx", help="Target .docx path")
    p_audit.add_argument("--terms", help="Comma-separated banned/watch terms")
    p_audit.add_argument("--terms-file", help="Path to JSON or newline-delimited terms file")
    p_audit.set_defaults(func=cmd_audit)

    p_apply = sub.add_parser("apply", help="Apply run-safe replacements from a JSON spec")
    p_apply.add_argument("docx", help="Target .docx path")
    p_apply.add_argument("--spec", required=True, help="JSON file with replacements and banned_terms")
    p_apply.add_argument("--backup-dir", help="Custom backup directory")
    p_apply.add_argument("--no-backup", action="store_true", help="Skip creating backup")
    p_apply.add_argument("--dry-run", action="store_true", help="Verify without saving changes")
    p_apply.set_defaults(func=cmd_apply)

    return parser


def main() -> int:
    args = build_parser().parse_args()
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
