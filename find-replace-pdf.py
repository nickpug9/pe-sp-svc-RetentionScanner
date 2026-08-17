#!/usr/bin/env python3

import os
import sys
import subprocess
import argparse
import traceback
from dataclasses import dataclass
from pathlib import Path
from typing import Optional, List, Literal
from urllib.parse import (
    urlsplit, urlunsplit, parse_qsl, urlencode, unquote, quote
)

import fitz  # PyMuPDF
import pandas as pd
from dotenv import load_dotenv
from msal import ConfidentialClientApplication

from fetch_excel import fetch_excel_from_sharepoint


# ---------------------------
# Auth: Microsoft Graph token
# ---------------------------
def get_token(tenant_id: str, client_id: str, client_secret: str) -> str:
    if not tenant_id or not client_id or not client_secret:
        raise ValueError("TENANT_ID, CLIENT_ID, and CLIENT_SECRET are required (.env or CLI).")

    authority = f"https://login.microsoftonline.com/{tenant_id}"
    app = ConfidentialClientApplication(
        client_id=client_id,
        authority=authority,
        client_credential=client_secret
    )
    token = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    if "access_token" not in token:
        raise RuntimeError(f"Failed to acquire token: {token}")
    return token["access_token"]


# ---------------------------
# Mapping rule model
# ---------------------------
@dataclass
class MappingRule:
    old: str
    new: str
    mode: Literal["prefix", "exact"] = "prefix"  # sheet-level default


# ---------------------------
# Load mappings from Excel
# ---------------------------
def load_mapping_from_excel(
    xlsx_path: Path,
    old_col: str,
    new_col: str,
    sheet_name: Optional[str] = None,
    match_mode: Literal["prefix", "exact"] = "prefix"
) -> List[MappingRule]:
    """
    Reads a single sheet with columns [old_col, new_col] and returns MappingRule[]
    - Drops blank rows
    - Trims whitespace
    - If mode == 'prefix', sorts by len(old) desc so more specific rules win
    """
    df = pd.read_excel(xlsx_path, engine="openpyxl", sheet_name=sheet_name)
    if isinstance(df, dict):
        raise ValueError(
            "Multiple sheets returned; pass a specific sheet_name or load each sheet explicitly."
        )

    if old_col not in df.columns or new_col not in df.columns:
        raise ValueError(
            f"Excel must contain columns '{old_col}' and '{new_col}'. Found: {list(df.columns)}"
        )

    df = df[[old_col, new_col]].dropna()
    df[old_col] = df[old_col].astype(str).str.strip()
    df[new_col] = df[new_col].astype(str).str.strip()
    df = df[(df[old_col] != "") & (df[new_col] != "")]

    rules = [MappingRule(row[old_col], row[new_col], match_mode) for _, row in df.iterrows()]

    if match_mode == "prefix":
        rules.sort(key=lambda r: len(r.old), reverse=True)

    return rules


def load_two_sheet_mappings_from_env_or_args(
    xlsx_path: Path,
    args
) -> List[MappingRule]:
    """
    Priority:
      1) If sheet1/sheet2 names are provided (via CLI or .env), load both sheets (in order: 1 then 2)
      2) Else, fall back to single-sheet old/new columns (OLD_COL/NEW_COL or CLI)
    """
    # Resolve env/CLI values
    s1_name = args.sheet1_name or os.getenv("SHEET1_NAME")
    s1_old  = args.sheet1_old_col or os.getenv("SHEET1_OLD_COL", args.old_col)
    s1_new  = args.sheet1_new_col or os.getenv("SHEET1_NEW_COL", args.new_col)
    s1_mode = (args.sheet1_match_mode or os.getenv("SHEET1_MATCH_MODE", "prefix")).lower()

    s2_name = args.sheet2_name or os.getenv("SHEET2_NAME")
    s2_old  = args.sheet2_old_col or os.getenv("SHEET2_OLD_COL", args.old_col)
    s2_new  = args.sheet2_new_col or os.getenv("SHEET2_NEW_COL", args.new_col)
    # Default Sheet 2 to exact match per your requirement
    s2_mode = (args.sheet2_match_mode or os.getenv("SHEET2_MATCH_MODE", "exact")).lower()

    rules: List[MappingRule] = []

    if s1_name or s2_name:
        if s1_name:
            rules.extend(load_mapping_from_excel(xlsx_path, s1_old, s1_new, sheet_name=s1_name, match_mode=s1_mode))  # type: ignore[arg-type]
        if s2_name:
            rules.extend(load_mapping_from_excel(xlsx_path, s2_old, s2_new, sheet_name=s2_name, match_mode=s2_mode))  # type: ignore[arg-type]
        return rules

    # Fallback: single sheet (first sheet), legacy columns (OLD_COL/NEW_COL)
    return load_mapping_from_excel(xlsx_path, args.old_col, args.new_col, sheet_name=None, match_mode="prefix")


# ---------------------------
# Safer URL rewrite helpers (handles SharePoint viewer URLs)
# ---------------------------

# Common query parameters that hold a file URL inside viewer/navigation pages
COMMON_FILE_PARAMS = {
    "id", "file", "filepath", "fileurl", "rootfolder", "source", "redirecturl", "download"
}

def _ensure_scheme(url: str, default_scheme: str = "https") -> str:
    """Ensure the URL has a scheme, defaulting to https:// if missing."""
    parts = urlsplit(url)
    if not parts.scheme:
        return f"{default_scheme}://{url.lstrip('/')}"
    return url

def _replace_prefix(value: str, old: str, new: str, case_sensitive: bool) -> Optional[str]:
    """If value starts with old, replace prefix with new. Otherwise return None."""
    if case_sensitive:
        if value.startswith(old):
            return new + value[len(old):]
    else:
        lo_val, lo_old = value.lower(), old.lower()
        if lo_val.startswith(lo_old):
            return new + value[len(old):]
    return None

def _equals(a: str, b: str, case_sensitive: bool) -> bool:
    return a == b if case_sensitive else a.lower() == b.lower()

def _quote_via(s: str, safe: str, encoding: Optional[str] = None, errors: Optional[str] = None) -> str:
    """
    Custom quote_via for urlencode so we can preserve common URL punctuation
    in parameter values (helpful for SharePoint viewer URLs).
    """
    return quote(s, safe="/:?&=#%+", encoding=encoding or "utf-8", errors=errors or "strict")


def rewrite_uri_with_mappings(uri: str, mappings: List[MappingRule],
                              case_sensitive: bool = True, first_only: bool = True):
    """
    Safer URL rewrite with rule modes:
      - exact: replace ONLY if the whole value is exactly equal to 'old'
      - prefix: replace ONLY if the value STARTS WITH 'old'
    Applies to:
      1) File-bearing query parameter values (id, file, filepath, etc.)
      2) Otherwise, the whole URI
    Returns (new_uri, num_replacements_applied)
    """
    original = uri
    replacements = 0
    parts = urlsplit(uri)

    # 1) Try to rewrite file-bearing query parameters first
    q_pairs = parse_qsl(parts.query, keep_blank_values=True)
    any_q_changed = False

    if q_pairs:
        # EXACT rules first (more specific)
        for idx, (k, v) in enumerate(q_pairs):
            if k.lower() not in COMMON_FILE_PARAMS:
                continue
            decoded_v = unquote(v)
            new_v = decoded_v

            # exact first
            for rule in mappings:
                if rule.mode != "exact":
                    continue
                new_target = _ensure_scheme(rule.new, parts.scheme or "https")
                if _equals(new_v, rule.old, case_sensitive):
                    new_v = new_target
                    replacements += 1
                    if first_only:
                        break

            # then prefix (if still applicable and either not first_only or none fired)
            if not (first_only and replacements > 0):
                for rule in mappings:
                    if rule.mode != "prefix":
                        continue
                    new_target = _ensure_scheme(rule.new, parts.scheme or "https")
                    rep = _replace_prefix(new_v, rule.old, new_target, case_sensitive)
                    if rep is not None:
                        new_v = rep
                        replacements += 1
                        if first_only:
                            break

            if new_v != decoded_v:
                q_pairs[idx] = (k, new_v)
                any_q_changed = True
                if first_only:
                    break

    if any_q_changed:
        new_query = urlencode(q_pairs, doseq=True, quote_via=_quote_via)
        new_uri = urlunsplit((parts.scheme, parts.netloc, parts.path, new_query, parts.fragment))
        return new_uri, replacements

    # 2) Otherwise, operate on the whole URI

    # exact rules first
    new_uri = uri
    for rule in mappings:
        if rule.mode != "exact":
            continue
        new_target = _ensure_scheme(rule.new, parts.scheme or "https")
        if _equals(new_uri, rule.old, case_sensitive):
            new_uri = new_target
            replacements += 1
            if first_only:
                break

    # then prefix
    if not (first_only and replacements > 0):
        for rule in mappings:
            if rule.mode != "prefix":
                continue
            new_target = _ensure_scheme(rule.new, parts.scheme or "https")
            rep = _replace_prefix(new_uri, rule.old, new_target, case_sensitive)
            if rep is not None:
                new_uri = rep
                replacements += 1
                if first_only:
                    break

    return (new_uri if replacements else original), replacements


# ---------------------------
# Process a single PDF
# ---------------------------
def process_pdf_to_dest(src_pdf: Path, source_root: Path, dest_root: Path,
                        mappings: List[MappingRule], case_sensitive: bool, first_only: bool):
    """
    Open src_pdf, replace link URIs using mappings.
    If any changes are made, save to corresponding path in dest_root mirroring source_root.
    Returns (updated: bool, replace_count: int, dest_path: Optional[Path], error: Optional[str])
    """
    rel = src_pdf.relative_to(source_root)
    dest_pdf = dest_root / rel  # path to destination

    try:
        doc = fitz.open(src_pdf)
    except Exception as e:
        return (False, 0, None, f"Failed to open PDF: {src_pdf} -> {e}")

    updated = False
    replace_count = 0

    try:
        for page in doc:
            links = page.get_links()
            if not links:  # No links on page
                continue

            for link in links:
                uri = link.get("uri")
                if not uri:
                    continue

                # Safer rewrite (handles viewer URL query params + mode-aware)
                new_uri, count = rewrite_uri_with_mappings(
                    uri, mappings, case_sensitive=case_sensitive, first_only=first_only
                )

                if count > 0 and new_uri != uri:
                    link["uri"] = new_uri
                    page.update_link(link)
                    updated = True
                    replace_count += count

        if updated:
            dest_pdf.parent.mkdir(parents=True, exist_ok=True)
            doc.save(dest_pdf, incremental=False, deflate=True)
            return (True, replace_count, dest_pdf, None)
        else:
            return (False, 0, None, None)

    except Exception as e:
        tb = traceback.format_exc()
        return (False, 0, None, f"Processing error: {src_pdf} -> {e}\n{tb}")
    finally:
        try:
            doc.close()
        except Exception:
            pass


# ---------------------------
# Main
# ---------------------------
def main():
    load_dotenv()

    parser = argparse.ArgumentParser(description="Replace PDF link URIs based on Excel mappings.")

    # Graph auth (from .env or CLI)
    parser.add_argument("--tenant-id", default=os.getenv("TENANT_ID"))
    parser.add_argument("--client-id", default=os.getenv("CLIENT_ID"))
    parser.add_argument("--client-secret", default=os.getenv("CLIENT_SECRET"))

    # Mapping source (Excel URL or site path)
    parser.add_argument("--excel-url", default=os.getenv("MAP_SOURCE"), required=False,
                        help="SharePoint URL to the Excel mapping file (e.g., :x:/r/.../redirect_map.xlsx)")
    # Legacy single-sheet columns (fallback)
    parser.add_argument("--old-col", default=os.getenv("OLD_COL", "old"),
                        help="Column name for 'old' URLs in Excel")
    parser.add_argument("--new-col", default=os.getenv("NEW_COL", "new"),
                        help="Column name for 'new' URLs in Excel")

    # Two-sheet controls (override .env if passed)
    parser.add_argument("--sheet1-name", default=os.getenv("SHEET1_NAME"))
    parser.add_argument("--sheet1-old-col", default=os.getenv("SHEET1_OLD_COL"))
    parser.add_argument("--sheet1-new-col", default=os.getenv("SHEET1_NEW_COL"))
    parser.add_argument("--sheet1-match-mode", default=os.getenv("SHEET1_MATCH_MODE", "prefix"),
                        choices=["prefix", "exact"])

    parser.add_argument("--sheet2-name", default=os.getenv("SHEET2_NAME"))
    parser.add_argument("--sheet2-old-col", default=os.getenv("SHEET2_OLD_COL"))
    parser.add_argument("--sheet2-new-col", default=os.getenv("SHEET2_NEW_COL"))
    parser.add_argument("--sheet2-match-mode", default=os.getenv("SHEET2_MATCH_MODE", "exact"),
                        choices=["prefix", "exact"])

    # File system roots
    parser.add_argument("--source-root", default=os.getenv("SOURCE_ROOT", "./downloaded"),
                        help="Folder containing PDFs to scan (downloaded site files)")
    parser.add_argument("--dest-root", default=os.getenv("DEST_ROOT", "./edited"),
                        help="Folder where edited PDFs will be written (only changed files)")

    # Behavior flags
    parser.add_argument("--case-insensitive", action="store_true",
                        help="Apply mappings case-insensitively")
    parser.add_argument("--all-matches", action="store_true",
                        help="Apply multiple mapping rows to the same URI (otherwise first match only)")

    args = parser.parse_args()

    # Validate inputs
    if not args.excel_url:
        print("[ERROR] Missing --excel-url or MAP_SOURCE in .env", file=sys.stderr)
        sys.exit(1)

    source_root = Path(args.source_root)
    dest_root = Path(args.dest_root)
    if not source_root.exists():
        print(f"[ERROR] Source root does not exist: {source_root}", file=sys.stderr)
        sys.exit(1)
    dest_root.mkdir(parents=True, exist_ok=True)

    # Graph token for authenticated Excel download
    try:
        access_token = get_token(args.tenant_id, args.client_id, args.client_secret)
    except Exception as e:
        print(f"[ERROR] Failed to get Graph token: {e}", file=sys.stderr)
        sys.exit(1)

    # Fetch and load mappings
    try:
        excel_path = fetch_excel_from_sharepoint(
            args.excel_url,
            output_path=Path("./redirect_map.xlsx"),
            access_token=access_token
        )
    except Exception as e:
        print(f"[ERROR] Failed to fetch Excel mapping: {e}", file=sys.stderr)
        sys.exit(1)

    try:
        mappings = load_two_sheet_mappings_from_env_or_args(excel_path, args)
        mode_set = ", ".join(sorted(set([r.mode for r in mappings])))
        print(f"Loaded {len(mappings)} mapping rules (modes: {mode_set}) from {excel_path.name}")
    except Exception as e:
        print(f"[ERROR] Failed to load mappings from Excel: {e}", file=sys.stderr)
        sys.exit(1)

    case_sensitive = not args.case_insensitive
    first_only = not args.all_matches

    # Walk PDFs and process
    total_pdfs = 0
    edited = 0
    replaced_total = 0
    failures = 0

    for root, _, files in os.walk(source_root):
        for name in files:
            if not name.lower().endswith(".pdf"):
                continue

            total_pdfs += 1
            src_pdf = Path(root) / name
            updated, count, dest_path, error = process_pdf_to_dest(
                src_pdf, source_root, dest_root, mappings, case_sensitive, first_only
            )

            rel = src_pdf.relative_to(source_root)
            if error:
                failures += 1
                print(f"[FAIL] {rel} -> {error}", file=sys.stderr)
            elif updated:
                edited += 1
                replaced_total += count
                rel_dest = dest_path.relative_to(dest_root) if dest_path else "(unknown)"
                print(f"[EDITED] ({count} link{'s' if count != 1 else ''}) {rel} -> {rel_dest}")
            else:
                print(f"[NO-CHANGE] {rel}")

    print("\n=== SUMMARY ===")
    print(f"Total PDFs scanned: {total_pdfs}")
    print(f"Edited PDFs:        {edited}")
    print(f"Links replaced:     {replaced_total}")
    print(f"Failures:           {failures}")
    print(f"\nEdited files were written under: {dest_root.resolve()} (only files with changes)")

def orchestrate_all_via_subprocess():
    
    cmds = [
        ["python3", "download_files.py"],
        ["python3", "find-replace-pdf.py"], 
        ["python3", "upload_edited_to_sharepoint.py"],
    ]
    for i, cmd in enumerate(cmds, start=1):
        print(f"[STEP {i}/{len(cmds)}] Running:", " ".join(cmd))
        result = subprocess.run(cmd)
        if result.returncode != 0:
            print(f"[ERROR] Command failed with exit code {result.returncode}: {' '.join(cmd)}", file=sys.stderr)
            sys.exit(result.returncode)

if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--run-orchestrator", action="store_true")
    args, unknown = parser.parse_known_args()

    if args.run_orchestrator:
        orchestrate_all_via_subprocess()
    else:
        main()
