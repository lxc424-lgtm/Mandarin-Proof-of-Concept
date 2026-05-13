"""
run_whisper_turbo.py — ASR transcription using faster-whisper turbo.

Install
-------
    pip install faster-whisper

Usage
-----
    python run_whisper_turbo.py <data_dir>
    python run_whisper_turbo.py <data_dir> --output <output_dir>

Notes
-----
    - Turbo is ~8x faster than large-v3 with a small accuracy trade-off.
    - On CUDA: runs in float16. On CPU: runs in int8.
    - faster-whisper does not support Apple MPS — always CPU on macOS.
    - VAD filtering is enabled to suppress hallucinations on silent segments.

Input structure
---------------
    <data_dir>/
        <participant_id>/
            english/
                *_EBEL<num>_*.<ext>
            mandarin/
                *_MBEL<num>_*.<ext>
"""

import argparse
import csv
import re
import sys
from pathlib import Path

MODEL_NAME = "whisper_turbo"
MODEL_SIZE = "turbo"
AUDIO_EXTS = {".wav", ".mp3", ".flac", ".m4a", ".ogg", ".opus", ".aac"}
LANG_CODES = {"english": "en", "mandarin": "zh"}
EBEL_RE    = re.compile(r"_EBEL(\d+)_", re.IGNORECASE)
MBEL_RE    = re.compile(r"_MBEL(\d+)_", re.IGNORECASE)


def auto_device() -> str:
    try:
        import torch
        return "cuda" if torch.cuda.is_available() else "cpu"
    except ImportError:
        return "cpu"


def parse_bel_num(filename: str, lang_key: str) -> int | None:
    """Extract the EBEL/MBEL trial number from a filename."""
    pattern = EBEL_RE if lang_key == "english" else MBEL_RE
    m = pattern.search(filename)
    return int(m.group(1)) if m else None


def collect(participant_dir: Path, lang_key: str) -> list[tuple[int, str, Path]]:
    """Return [(bel_num, filename, path), ...] sorted by bel_num."""
    lang_dir = next(
        (d for d in participant_dir.iterdir()
         if d.is_dir() and d.name.lower() == lang_key), None
    )
    if lang_dir is None:
        print(f"[WARN] No '{lang_key.capitalize()}' folder found — skipping.")
        return []

    records = []
    for f in lang_dir.iterdir():
        if f.suffix.lower() not in AUDIO_EXTS:
            continue
        bel_num = parse_bel_num(f.name, lang_key)
        if bel_num is None:
            print(f"  [WARN] Cannot parse BEL number — skipping: {f.name}")
            continue
        records.append((bel_num, f.name, f))

    records.sort(key=lambda r: r[0])
    print(f"  {lang_key.capitalize()}: {len(records)} file(s) found.")
    return records


def load_model():
    """Load the faster-whisper turbo model."""
    try:
        from faster_whisper import WhisperModel
    except ImportError:
        sys.exit("faster-whisper not installed.\nFix: pip install faster-whisper")

    device = auto_device()
    compute_type = "float16" if device == "cuda" else "int8"
    print(f"Loading {MODEL_SIZE} on {device} ({compute_type}) ...")
    return WhisperModel(MODEL_SIZE, device=device, compute_type=compute_type)


def transcribe(model, audio_path: str, lang_iso: str) -> str:
    """Transcribe a single audio file and return the full text."""
    segments_iter, _ = model.transcribe(
        audio_path,
        language=lang_iso,
        task="transcribe",
        beam_size=5,
        vad_filter=True,
        vad_parameters=dict(min_silence_duration_ms=500),
        without_timestamps=True,
    )
    return " ".join(seg.text.strip() for seg in segments_iter)


def run_language(model, records, lang_key: str, output_csv: Path) -> None:
    """Transcribe all recordings for one language and write results to CSV."""
    if not records:
        return

    iso   = LANG_CODES[lang_key]
    total = len(records)

    with output_csv.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=["bel_num", "filename", MODEL_NAME])
        writer.writeheader()

        for i, (bel_num, filename, path) in enumerate(records, 1):
            print(f"  [{i:>3}/{total}]  bel {bel_num:>3}  {filename}")
            try:
                text = transcribe(model, str(path), iso)
            except Exception as exc:
                text = f"ERROR: {exc}"
                print(f"           => {text}")
            writer.writerow({"filename": filename, "bel_num": bel_num, MODEL_NAME: text})

    print(f"  Saved -> {output_csv}\n")


def main():
    parser = argparse.ArgumentParser(description=f"ASR transcription with Whisper {MODEL_SIZE}.")
    parser.add_argument("data_dir", help="Root folder containing participant subfolders.")
    parser.add_argument("--output", default=".", metavar="DIR",
                        help="Where to write the CSV files. Default: cwd.")
    args = parser.parse_args()

    data_dir = Path(args.data_dir).resolve()
    out_dir  = Path(args.output).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    if not data_dir.is_dir():
        sys.exit(f"Not a directory: {data_dir}")

    participants = sorted(p for p in data_dir.iterdir() if p.is_dir())
    if not participants:
        sys.exit(f"No participant subfolders found in: {data_dir}")

    print(f"\n{'='*55}\n  {MODEL_NAME}\n{'='*55}")
    print(f"  Input    : {data_dir}")
    print(f"  Output   : {out_dir}")
    print(f"  Participants found: {[p.name for p in participants]}\n")

    model = load_model()

    for participant_dir in participants:
        pid = participant_dir.name
        print(f"\n{'─'*55}")
        print(f"  Participant: {pid}")
        print(f"{'─'*55}")

        for lang_key in ("english", "mandarin"):
            print(f"\n-- {pid}  {lang_key.upper()} --")
            records = collect(participant_dir, lang_key)
            suffix  = "eng" if lang_key == "english" else "mand"
            csv_name = f"{pid}_{MODEL_NAME}_{suffix}.csv"
            run_language(model, records, lang_key, out_dir / csv_name)

    print("\nAll participants done.")


if __name__ == "__main__":
    main()