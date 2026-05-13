"""
mand_scoring.py — Mandarin ASR results scorer with character-level matching.

Processes model CSVs against a benchmark sentence list and writes per-participant
Excel workbooks with Exact and Homophone scoring sheets, plus a combined workbook
across all models.

Install
-------
    pip install opencc-python-reimplemented openpyxl pandas

Usage
-----
    1. Set the path variables in the CONFIG section below.
    2. python mand_scoring.py

Input
-----
    Benchmark CSV    : one sentence per row, sentence text in column 0.
    Model CSVs       : columns [sentence_index, filename, ai_transcription].
                       Place each model's CSVs in a named subfolder under RESULTS_DIR.
    Homophone file   : chinese_homophone_char.txt (one group per line).
                       Download: https://github.com/LiangsLi/ChineseHomophones/raw/master/chinese_homophone_char.txt
                       Set HOMOPHONE_DICT = None to skip the Homophone sheet.

Output
------
    One Excel workbook per model CSV (Exact + Homophone sheets).
    One combined workbook across all models (Exact + Homophone + Summary sheets).

Scoring
-------
    Exact     : character-level match after converting AI output to Simplified Chinese.
    Homophone : characters sharing a pronunciation also count as a match.
"""

import os
import re
from collections import Counter

import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── CONFIG ────────────────────────────────────────────────────────────────────

BENCHMARK_CSV = "sentence.csv"
RESULTS_DIR   = os.path.join("asr_results", "mand_results")
OUTPUT_DIR    = os.path.join(RESULTS_DIR, "excel_outputs")

MODEL_FOLDERS = [
    "whisper_large_v3_mand",
]

# 0-based column indices inside each model CSV
COL_INDEX    = 0
COL_FILENAME = 1
COL_AI_TEXT  = 2

# 0-based column index for the sentence text inside the benchmark CSV
COL_BENCHMARK = 0

# Path to chinese_homophone_char.txt; set to None to skip the Homophone sheet
HOMOPHONE_DICT = "chinese_homophone_char.txt"

# Number of var columns — set to the max character count in your benchmark sentences
N_VARS = 15

# ─────────────────────────────────────────────────────────────────────────────


# ── OpenCC (Traditional → Simplified) ────────────────────────────────────────

try:
    import opencc
    _converter = opencc.OpenCC("t2s")
    def to_simplified(text: str) -> str:
        """Convert Traditional Chinese to Simplified Chinese."""
        return _converter.convert(text) if isinstance(text, str) else ""
except ImportError:
    print("WARNING: opencc-python-reimplemented not installed. Run: pip install opencc-python-reimplemented")
    def to_simplified(text: str) -> str:
        return text if isinstance(text, str) else ""


# ── Styles ────────────────────────────────────────────────────────────────────

MATCH_FILL  = PatternFill("solid", fgColor="C6EFCE")
MISS_FILL   = PatternFill("solid", fgColor="FFC7CE")
HEADER_FILL = PatternFill("solid", fgColor="4472C4")
VAR_HDR_E   = PatternFill("solid", fgColor="305496")
VAR_HDR_H   = PatternFill("solid", fgColor="2E75B6")

_thin  = Side(style="thin", color="AAAAAA")
BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)


def _style(cell, fill=None, bold=False, align="center", wrap=True):
    cell.border    = BORDER
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if fill:
        cell.fill = fill
    if bold:
        cell.font = Font(bold=bold)


def _hdr(cell, label, fill, font_color="FFFFFF"):
    cell.value     = label
    cell.fill      = fill
    cell.font      = Font(bold=True, color=font_color)
    cell.border    = BORDER
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


# ── Participant extraction ────────────────────────────────────────────────────

def extract_participant(filename: str) -> str:
    """Extract the participant ID prefix from a filename, falling back to the first token."""
    match = re.match(r"(SpARLab\w+?)[\W_]", filename, re.IGNORECASE)
    if match:
        return match.group(1)
    return re.split(r"[_.]", filename)[0]


# ── Homophone dictionary ──────────────────────────────────────────────────────

def load_homophone_dict(path) -> dict:
    """
    Parse chinese_homophone_char.txt into a char->frozenset(homophones) map.
    Returns an empty dict if path is None or the file is not found.
    """
    if not path or not os.path.exists(path):
        if path:
            print(f"WARNING: Homophone dictionary not found: {path}")
            print("         Homophone sheet will be skipped.")
        return {}
    mapping = {}
    with open(path, encoding="utf-8") as f:
        for line in f:
            parts = line.strip().split()
            if len(parts) < 2:
                continue
            chars = parts[1:]
            group = frozenset(chars)
            for ch in chars:
                mapping[ch] = mapping[ch] | group if ch in mapping else group
    return mapping


# ── Core matching ─────────────────────────────────────────────────────────────

def _exact_counter(inferred: str) -> Counter:
    return Counter(inferred)


def _phonetic_counter(inferred: str, homophone_map: dict) -> Counter:
    """Counter where each inferred character credits itself and all its homophones."""
    ctr = Counter()
    for ch in inferred:
        for eq in homophone_map.get(ch, frozenset([ch])):
            ctr[eq] += 1
    return ctr


def match_characters(benchmark: str, inferred_ctr: Counter) -> list:
    """
    Frequency-aware, order-independent character matching.
    Returns list of 1 (match) or 0 (mismatch) per benchmark character.
    """
    seen    = Counter()
    results = []
    for ch in benchmark:
        seen[ch] += 1
        results.append(1 if inferred_ctr[ch] >= seen[ch] else 0)
    return results


def _strip_spaces(text: str) -> str:
    return text.replace(" ", "")


# ── Sheet writing ─────────────────────────────────────────────────────────────

FIXED_HEADERS = ["Participant", "Sentence #", "SentenceText",
                 "AI Inferred (Simplified)", "NumWords"]
N_FIXED = len(FIXED_HEADERS)


def _write_headers(ws, var_fill):
    """Write the header row: fixed columns then var1..varN."""
    for col, label in enumerate(FIXED_HEADERS, 1):
        _hdr(ws.cell(1, col), label, HEADER_FILL)
    for i in range(N_VARS):
        _hdr(ws.cell(1, N_FIXED + 1 + i), f"var{i + 1}", var_fill)
        ws.column_dimensions[get_column_letter(N_FIXED + 1 + i)].width = 6
    for col, w in enumerate([14, 11, 35, 35, 10], 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.row_dimensions[1].height = 28
    ws.freeze_panes = "A2"


def _write_row(ws, row_num: int, participant: str, sent_idx,
               benchmark: str, ai_simplified: str, scores: list):
    """Write one data row; var cells beyond NumWords are left blank."""
    benchmark_clean = _strip_spaces(benchmark)
    num_words       = len(benchmark_clean)

    fixed_vals = [participant, sent_idx, benchmark, ai_simplified, num_words]
    for col, val in enumerate(fixed_vals, 1):
        align = "left" if col in (3, 4) else "center"
        _style(ws.cell(row_num, col, val), align=align)

    for i in range(N_VARS):
        col  = N_FIXED + 1 + i
        cell = ws.cell(row_num, col)
        if i < len(scores):
            cell.value = scores[i]
            _style(cell, fill=MATCH_FILL if scores[i] == 1 else MISS_FILL, align="center")
        else:
            cell.border    = BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions[row_num].height = 20


# ── Per-CSV processor ─────────────────────────────────────────────────────────

def process_one_csv(ai_csv_path: str, bench_df: pd.DataFrame,
                    out_xlsx_path: str, homophone_map: dict) -> list:
    """
    Build one Excel workbook (Exact + Homophone sheets) for a single model CSV.
    Returns a list of summary dicts for use in the combined workbook.
    """
    ai_df = pd.read_csv(ai_csv_path, header=0, encoding="utf-8-sig")
    ai_df.columns = range(len(ai_df.columns))

    n_rows = min(len(ai_df), len(bench_df))
    if n_rows == 0:
        print(f"  WARNING: No rows in {os.path.basename(ai_csv_path)}")
        return []

    wb       = openpyxl.Workbook()
    ws_exact = wb.active
    ws_exact.title = "Exact"
    _write_headers(ws_exact, VAR_HDR_E)

    has_homo = bool(homophone_map)
    if has_homo:
        ws_homo = wb.create_sheet("Homophone")
        _write_headers(ws_homo, VAR_HDR_H)

    summary = []
    for row_i in range(n_rows):
        sent_idx    = ai_df.iloc[row_i, COL_INDEX]
        fname       = str(ai_df.iloc[row_i, COL_FILENAME])
        ai_raw      = str(ai_df.iloc[row_i, COL_AI_TEXT])
        benchmark   = str(bench_df.iloc[row_i, COL_BENCHMARK])
        simplified  = to_simplified(ai_raw)
        participant = extract_participant(fname)
        bench_clean = _strip_spaces(benchmark)

        exact_ctr    = _exact_counter(simplified)
        exact_scores = match_characters(bench_clean, exact_ctr)

        row_num = row_i + 2
        _write_row(ws_exact, row_num, participant, sent_idx,
                   benchmark, simplified, exact_scores)

        if has_homo:
            homo_ctr    = _phonetic_counter(simplified, homophone_map)
            homo_scores = match_characters(bench_clean, homo_ctr)
            _write_row(ws_homo, row_num, participant, sent_idx,
                       benchmark, simplified, homo_scores)
        else:
            homo_scores = []

        num_words  = len(bench_clean)
        e_match    = sum(exact_scores)
        h_match    = sum(homo_scores) if homo_scores else 0
        e_acc      = round(e_match / num_words, 4) if num_words else 0.0
        h_acc      = round(h_match / num_words, 4) if num_words else 0.0

        additional = [bench_clean[i] for i in range(num_words)
                      if i < len(exact_scores) and i < len(homo_scores)
                      and exact_scores[i] == 0 and homo_scores[i] == 1]

        summary.append({
            "participant":              participant,
            "sentence_index":           sent_idx,
            "benchmark":                benchmark,
            "ai_simplified":            simplified,
            "num_words":                num_words,
            "exact_scores":             exact_scores,
            "homo_scores":              homo_scores,
            "exact_match":              e_match,
            "exact_mismatch":           num_words - e_match,
            "exact_accuracy":           e_acc,
            "homo_match":               h_match,
            "homo_mismatch":            num_words - h_match,
            "homo_accuracy":            h_acc,
            "additional_matched_chars": " ".join(additional),
            "extra_matches":            h_match - e_match,
            "accuracy_gain":            round(h_acc - e_acc, 4),
        })

    os.makedirs(os.path.dirname(out_xlsx_path), exist_ok=True)
    wb.save(out_xlsx_path)
    print(f"  Saved: {os.path.basename(out_xlsx_path)}")
    return summary


# ── Combined workbook ─────────────────────────────────────────────────────────

def _write_combined_sheet(ws, rows: list, has_homo: bool, var_fill):
    """Write all rows into a combined sheet."""
    _write_headers(ws, var_fill)
    row_num = 2
    for r in rows:
        scores = r["exact_scores"] if ws.title == "Exact" else r["homo_scores"]
        _write_row(ws, row_num,
                   r["participant"], r["sentence_index"],
                   r["benchmark"],   r["ai_simplified"],
                   scores)
        row_num += 1
    ws.freeze_panes = "A2"


def build_combined_workbook(all_results: dict, out_path: str, has_homo: bool):
    """
    Build a combined workbook across all models with Exact, Homophone, and Summary sheets.
    """
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    all_rows = []
    for model_name, csv_dict in all_results.items():
        for csv_stem, rows in csv_dict.items():
            for r in rows:
                all_rows.append({**r, "model": model_name, "csv_file": csv_stem})

    ws_exact = wb.create_sheet("Exact")
    _write_combined_sheet(ws_exact, all_rows, has_homo, VAR_HDR_E)

    if has_homo:
        ws_homo = wb.create_sheet("Homophone")
        ws_homo.title = "Homophone"
        _write_combined_sheet(ws_homo, all_rows, has_homo, VAR_HDR_H)

    ws_sum = wb.create_sheet("Summary")
    sum_headers = ["Model", "CSV File", "Participant", "Sentence #",
                   "SentenceText", "AI Simplified", "NumWords",
                   "Exact Match", "Exact Mismatch", "Exact Accuracy"]
    if has_homo:
        sum_headers += ["Homo Match", "Homo Mismatch", "Homo Accuracy",
                        "Additional Matched Chars", "Extra Matches", "Accuracy Gain"]

    sum_widths = [22, 22, 14, 11, 38, 38, 10, 11, 13, 13]
    if has_homo:
        sum_widths += [11, 13, 13, 30, 13, 13]

    for col, h in enumerate(sum_headers, 1):
        _hdr(ws_sum.cell(1, col), h, HEADER_FILL)
    ws_sum.row_dimensions[1].height = 28

    for row_num, r in enumerate(all_rows, 2):
        base_vals = [
            r["model"], r["csv_file"],
            r["participant"], r["sentence_index"],
            r["benchmark"],   r["ai_simplified"],
            r["num_words"],
            r["exact_match"], r["exact_mismatch"], r["exact_accuracy"],
        ]
        homo_vals = ([
            r["homo_match"],    r["homo_mismatch"],  r["homo_accuracy"],
            r["additional_matched_chars"],
            r["extra_matches"], r["accuracy_gain"],
        ] if has_homo else [])

        for col, val in enumerate(base_vals + homo_vals, 1):
            cell = ws_sum.cell(row_num, col, val)
            _style(cell, align="left" if col in (5, 6, 14) else "center")

        pct_cols = [10] + ([13, 16] if has_homo else [])
        for pc in pct_cols:
            ws_sum.cell(row_num, pc).number_format = "0.00%"

        ws_sum.row_dimensions[row_num].height = 18

    for col, w in enumerate(sum_widths, 1):
        ws_sum.column_dimensions[get_column_letter(col)].width = w
    ws_sum.freeze_panes = "A2"

    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    wb.save(out_path)
    print(f"\nCombined workbook saved: {out_path}")


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    if not os.path.exists(BENCHMARK_CSV):
        raise FileNotFoundError(f"Benchmark CSV not found: {BENCHMARK_CSV}")

    bench_df = pd.read_csv(BENCHMARK_CSV, header=0, encoding="utf-8-sig")
    bench_df.columns = range(len(bench_df.columns))
    print(f"Benchmark loaded: {len(bench_df)} sentences\n")

    homophone_map = load_homophone_dict(HOMOPHONE_DICT)
    if homophone_map:
        print(f"Homophone dictionary loaded: {len(homophone_map)} character entries\n")
    else:
        print("Homophone dictionary not loaded — exact matching only\n")

    all_results = {}

    for model_folder in MODEL_FOLDERS:
        model_dir = os.path.join(RESULTS_DIR, model_folder)
        if not os.path.isdir(model_dir):
            print(f"WARNING: Folder not found, skipping: {model_dir}")
            continue

        print(f"Processing model: {model_folder}")
        model_out_dir = os.path.join(OUTPUT_DIR, model_folder)
        ai_csvs       = sorted(f for f in os.listdir(model_dir) if f.endswith(".csv"))
        all_results[model_folder] = {}

        for ai_file in ai_csvs:
            ai_path  = os.path.join(model_dir, ai_file)
            csv_stem = os.path.splitext(ai_file)[0]
            out_xlsx = os.path.join(model_out_dir, f"{csv_stem}_results.xlsx")

            summary = process_one_csv(ai_path, bench_df, out_xlsx, homophone_map)
            all_results[model_folder][csv_stem] = summary

        print()

    combined_path = os.path.join(OUTPUT_DIR, "COMBINED_all_models.xlsx")
    build_combined_workbook(all_results, combined_path, bool(homophone_map))
    print("\nAll done.")


if __name__ == "__main__":
    main()