"""
pipeline.py — Config-driven NL-33 Reinsurance extraction pipeline.

Usage:
  python3 pipeline.py                          # incremental (default)
  python3 pipeline.py --force                  # re-extract everything
  python3 pipeline.py --force-company bgil sbi
  python3 pipeline.py --quarter Q1 Q3          # override config quarters
  python3 pipeline.py --dry-run                # show what would run, don't extract
  python3 pipeline.py --skip-consolidated      # ignore consolidated PDFs this run
"""

import argparse
import hashlib
import logging
import os
import sys
import yaml
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import logging as _logging
_st_log = _logging.getLogger("streamlit")
_st_level = _st_log.level
_st_log.setLevel(_logging.ERROR)
import nl33_extractor as _nl33
_st_log.setLevel(_st_level)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-5s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger(__name__)

CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "extraction_config.yaml")

QUARTER_INFO = "Upto the Quarter"
YEAR_INFO    = "Current Year"


@dataclass
class ScanResult:
    pdf_path: str
    fname: str
    company_key: str
    quarter: str
    fiscal_year: str
    year: int
    source_type: str  # "direct" or "consolidated"
    file_hash: str


def _file_hash(path: str) -> str:
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _resolve_quarters(quarters_config) -> List[str]:
    if quarters_config in ("all", ["all"]):
        return ["Q1", "Q2", "Q3", "Q4"]
    if isinstance(quarters_config, list):
        return [str(q).strip() for q in quarters_config]
    return ["Q1", "Q2", "Q3", "Q4"]


def scan(config: Dict[str, Any]) -> Tuple[List[ScanResult], List[str], List[str]]:
    base_path = config.get("base_path", "").strip()
    fiscal_years = config.get("fiscal_years", [])
    quarters = _resolve_quarters(config.get("quarters", "all"))

    if not base_path:
        raise ValueError("base_path is not set in extraction_config.yaml")
    if not os.path.exists(base_path):
        raise FileNotFoundError(f"base_path does not exist: {base_path}")

    results: List[ScanResult] = []
    unrecognized: List[str] = []
    redundant: List[str] = []

    for fy in fiscal_years:
        fy_path = os.path.join(base_path, str(fy))
        if not os.path.isdir(fy_path):
            logger.warning(f"Fiscal year folder not found, skipping: {fy_path}")
            continue

        try:
            year = int(str(fy).replace("FY", ""))
        except ValueError:
            year = 2025

        for quarter in quarters:
            q_path = os.path.join(fy_path, quarter)
            if not os.path.isdir(q_path):
                continue

            direct_companies: set = set()

            # --- Scan NL33/ subfolder (individual files) ---
            direct_path = os.path.join(q_path, "NL33")
            if os.path.isdir(direct_path):
                for fname in sorted(os.listdir(direct_path)):
                    if not fname.lower().endswith(".pdf"):
                        continue
                    company_key = _nl33.detect_company_from_filename(fname)
                    if company_key:
                        pdf_path = os.path.abspath(os.path.join(direct_path, fname))
                        results.append(ScanResult(
                            pdf_path=pdf_path,
                            fname=fname,
                            company_key=company_key,
                            quarter=quarter,
                            fiscal_year=str(fy),
                            year=year,
                            source_type="direct",
                            file_hash=_file_hash(pdf_path),
                        ))
                        direct_companies.add(company_key)
                    else:
                        unrecognized.append(
                            os.path.abspath(os.path.join(direct_path, fname))
                        )

            # --- Scan Consolidated/ subfolder ---
            consol_path = os.path.join(q_path, "Consolidated")
            if config.get("consolidated_mode", "dynamic") != "skip" and os.path.isdir(consol_path):
                for fname in sorted(os.listdir(consol_path)):
                    if not fname.lower().endswith(".pdf"):
                        continue
                    company_key = _nl33.detect_company_from_filename(fname)
                    if company_key is None:
                        unrecognized.append(
                            os.path.abspath(os.path.join(consol_path, fname))
                        )
                        continue
                    if company_key in direct_companies:
                        redundant.append(
                            os.path.abspath(os.path.join(consol_path, fname))
                        )
                        continue
                    pdf_path = os.path.abspath(os.path.join(consol_path, fname))
                    results.append(ScanResult(
                        pdf_path=pdf_path,
                        fname=fname,
                        company_key=company_key,
                        quarter=quarter,
                        fiscal_year=str(fy),
                        year=year,
                        source_type="consolidated",
                        file_hash=_file_hash(pdf_path),
                    ))

    logger.info(
        f"Scan complete: {len(results)} detected, "
        f"{len(unrecognized)} unrecognized, {len(redundant)} redundant"
    )
    return results, unrecognized, redundant


def filter_unprocessed(
    scan_results: List[ScanResult],
    log: dict,
    force: bool = False,
    force_company: Optional[List[str]] = None,
) -> List[ScanResult]:
    if force:
        return list(scan_results)

    out = []
    for r in scan_results:
        if force_company:
            if r.company_key in force_company:
                out.append(r)
            continue
        entry = log.get(r.company_key)
        already_done = (
            entry and
            entry.get("status") in ("success", "partial") and
            entry.get("quarter") == r.quarter and
            entry.get("year") == r.year
        )
        if not already_done:
            out.append(r)

    return out


def load_config(config_path: str) -> dict:
    if not os.path.exists(config_path):
        raise FileNotFoundError(
            f"Config file not found: {config_path}\n"
            f"Expected at: {config_path}"
        )
    with open(config_path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def validate_config(config: dict) -> None:
    if not config.get("base_path", "").strip():
        raise ValueError(
            "base_path is not set in extraction_config.yaml\n"
            "Set it to the folder containing your FY* subfolders."
        )
    if not config.get("master_sheet_path", "").strip():
        raise ValueError(
            "master_sheet_path is not set in extraction_config.yaml\n"
            "Set it to the full path of the output Excel file."
        )
    if not config.get("processed_log_path", "").strip():
        raise ValueError(
            "processed_log_path is not set in extraction_config.yaml\n"
            "Set it to the full path of the processed log JSON file."
        )


def main():
    parser = argparse.ArgumentParser(description="NL-33 Config-Driven Extraction Pipeline")
    parser.add_argument("--force", action="store_true",
                        help="Re-extract all files regardless of processed log")
    parser.add_argument("--force-company", nargs="+", default=None,
                        help="Re-extract only these company keys across all quarters")
    parser.add_argument("--quarter", nargs="+", default=None,
                        help="Override config quarters e.g. --quarter Q1 Q3")
    parser.add_argument("--dry-run", action="store_true",
                        help="Show what would be extracted without running")
    parser.add_argument("--skip-consolidated", action="store_true",
                        help="Ignore consolidated PDFs this run")
    parser.add_argument("--config", type=str, default=CONFIG_PATH,
                        help="Path to config file (default: extraction_config.yaml)")
    args = parser.parse_args()

    # --- Load and validate config ---
    try:
        config = load_config(args.config)
        print(f"DEBUG: Using config from {args.config}")
        print(f"DEBUG: base_path is {config.get('base_path')}")
        validate_config(config)
    except (FileNotFoundError, ValueError) as e:
        logger.error(str(e))
        sys.exit(1)

    # Apply CLI overrides
    if args.quarter:
        config["quarters"] = args.quarter
    if args.skip_consolidated:
        config["consolidated_mode"] = "skip"

    if args.force_company:
        args.force_company = [_nl33._canonical_company_key(k) for k in args.force_company
                              if _nl33._canonical_company_key(k)]

    # --- Scan for PDFs ---
    logger.info("Scanning folder structure...")
    try:
        scan_results, unrecognized, redundant = scan(config)
    except (FileNotFoundError, ValueError) as e:
        logger.error(str(e))
        sys.exit(1)

    if not scan_results:
        logger.info("No PDFs found matching the config. Check base_path and fiscal_years.")
        sys.exit(0)

    # --- Filter to unprocessed ---
    log_path = config["processed_log_path"]
    log = _nl33._load_processed_log(log_path)
    to_process = filter_unprocessed(
        scan_results, log,
        force=args.force,
        force_company=args.force_company,
    )

    if not to_process:
        logger.info("All files are up-to-date. Nothing to extract.")
        logger.info("Use --force to re-extract everything.")
        sys.exit(0)

    # --- Dry run ---
    if args.dry_run:
        ind_map = defaultdict(set)
        con_map = defaultdict(set)

        for r in to_process:
            meta = _nl33.get_company_meta(r.company_key)
            display_name = (meta[0] or r.company_key.replace("_", " ").title())
            if r.source_type == "direct":
                ind_map[display_name].add(r.quarter)
            else:
                con_map[display_name].add(r.quarter)

        print("\n" + "=" * 60)
        print("DRY RUN — Summary of files to be processed:")
        print("=" * 60)

        print(f"\nINDIVIDUAL ({len(ind_map)} companies):")
        for name in sorted(ind_map.keys()):
            qs = ", ".join(sorted(list(ind_map[name])))
            print(f"  - {name:25s} ({qs})")

        print(f"\nCONSOLIDATED ({len(con_map)} companies):")
        for name in sorted(con_map.keys()):
            qs = ", ".join(sorted(list(con_map[name])))
            print(f"  - {name:25s} ({qs})")

        if unrecognized:
            print(f"\nUNDETECTED FILES ({len(unrecognized)}):")
            for path in sorted(unrecognized):
                print(f"  [!] {os.path.basename(path)}  ({path})")

        if redundant:
            print(f"\nREDUNDANT CONSOLIDATED FILES (SKIPPED) ({len(redundant)}):")
            for path in sorted(redundant):
                print(f"  [-] {os.path.basename(path)}  (Direct file already exists)")

        print("\n" + "=" * 60)
        sys.exit(0)

    # --- Extract ---
    master_path = config["master_sheet_path"]
    nl33_kws = config.get("nl33_keywords", ["NL-33", "PROPORTIONAL", "FACULTATIVE",
                                             "OUTSIDE INDIA", "WITHIN INDIA"])
    nl33_min = int(config.get("nl33_keyword_min_matches", 4))
    nl33_overrides = config.get("nl33_page_overrides") or {}
    consol_mode = config.get("consolidated_mode", "dynamic")

    succeeded = 0
    failed = 0
    failed_files = []
    new_results = []

    for result in to_process:
        logger.info(
            f"Extracting [{result.source_type}] {result.company_key} "
            f"{result.fiscal_year} {result.quarter}"
        )

        try:
            with open(result.pdf_path, "rb") as f:
                pdf_bytes = f.read()

            pdf_bytes_to_use = pdf_bytes

            if result.source_type == "direct":
                logger.info("  Processing full file (direct)")
            elif result.source_type == "consolidated":
                if consol_mode == "skip":
                    logger.info("  Skipped (consolidated_mode=skip)")
                    continue

                override = nl33_overrides.get(result.company_key) or {}
                if "start" in override:
                    s = int(override["start"]) - 1
                    e = int(override.get("end", override["start"])) - 1
                    pdf_bytes_to_use = _nl33._slice_pdf_bytes(pdf_bytes, s, e)
                    logger.info(f"  Using hard page override: pages {s+1} to {e+1}")
                else:
                    min_m = int(override.get("min_matches", nl33_min))
                    section_range = _nl33._find_nl33_section_pages(pdf_bytes, nl33_kws, min_m)
                    if section_range:
                        pdf_bytes_to_use = _nl33._slice_pdf_bytes(pdf_bytes, *section_range)
                        logger.info(f"  Detected NL-33 section: pages {section_range[0]+1} to {section_range[1]+1}")
                    else:
                        logger.warning(
                            f"  Could not find NL-33 section in consolidated PDF, "
                            f"using full file: {result.pdf_path}"
                        )

            data = _nl33.extract_from_pdf(pdf_bytes_to_use, result.company_key)
            filled = _nl33._count_vals(data) if data else 0
            status = "success" if filled >= 5 else "partial" if filled > 0 else "failed"

            meta = _nl33.get_company_meta(result.company_key)
            extraction = {
                "filename":             result.fname,
                "data":                 data or {},
                "company_name":         meta[0],
                "company_code":         meta[1],
                "quarter":              result.quarter,
                "quarter_info":         QUARTER_INFO,
                "year":                 result.year,
                "year_info":            YEAR_INFO,
                "sector":               meta[2],
                "industry_competitors": meta[3],
                "gi_companies_type":    meta[4],
            }
            new_results.append(extraction)

            log[result.company_key] = {
                "filename":             result.fname,
                "status":               status,
                "extracted_at":         datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "values_extracted":     filled,
                "source_type":          "consolidated_slice" if result.source_type == "consolidated" else "individual",
                "quarter":              result.quarter,
                "quarter_info":         QUARTER_INFO,
                "year":                 result.year,
                "year_info":            YEAR_INFO,
                "company_name":         meta[0],
                "company_code":         meta[1],
                "sector":               meta[2],
                "industry_competitors": meta[3],
                "gi_companies_type":    meta[4],
                "data":                 data or {},
            }
            _nl33._save_processed_log(log_path, log)

            succeeded += 1
            logger.info(f"  Done: {result.company_key} ({filled} values, {status})")

        except Exception as e:
            logger.error(f"  Failed: {result.company_key} — {e}", exc_info=True)
            failed += 1
            failed_files.append((result.pdf_path, str(e)))

    # --- Write output workbook ---
    if new_results:
        Path(master_path).parent.mkdir(parents=True, exist_ok=True)
        last = to_process[-1]
        all_results = _nl33._results_from_log(
            log, last.quarter, last.year, QUARTER_INFO, YEAR_INFO
        )
        fresh_codes = {r["company_code"] for r in new_results}
        all_results = [r for r in all_results if r["company_code"] not in fresh_codes]
        all_results.extend(new_results)

        stats = {
            "files_processed": succeeded + failed,
            "files_succeeded": succeeded,
            "files_failed":    failed,
        }
        logger.info(f"Writing master workbook to {master_path}")
        _nl33._write_master_excel(master_path, all_results, last.quarter, last.year, stats=stats)
        logger.info(f"Saved: {master_path}")

    # --- Summary ---
    logger.info("=" * 60)
    logger.info("Pipeline complete.")
    logger.info(f"  Succeeded: {succeeded}")
    logger.info(f"  Failed:    {failed}")
    if failed_files:
        logger.info("  Failed files:")
        for path, reason in failed_files:
            logger.info(f"    {path} — {reason}")


if __name__ == "__main__":
    main()
