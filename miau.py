"""
MIAU — Monty Instruments Audio Utility

Audio analysis tool that scans a music library,
detects BPM using Librosa and groups tracks
into tempo classes.

Outputs:
    • BPM playlists (.pls)
    • Excel library overview
    • JSON BPM cache
"""

# IMPORTS
# Path        = path/object for files (cross-platform)
# os          = .environ -> used to set an environment variable (NUMBA_CACHE_DIR)
#               so numba does not try to write inside Program Files (Windows security)
# defaultdict = dictionary with empty lists
# librosa     = audio analysis
# json        = cache handling
# openpyxl    = Excel & formatting

from pathlib import Path
import os
os.environ["NUMBA_CACHE_DIR"] = str(Path("numba_cache").resolve())
from collections import defaultdict
import librosa
import json
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment

# PARAMETERS
MUSIC_DIR = Path("music")
OUTPUT_DIR = Path("output")
CACHE_FILE = Path("bpm_cache.json")
BPM_RANGE = 10
RHYTHM_THRESHOLD = 0.815
AUDIO_EXTS = (".mp3", ".flac", ".ogg")
VERSION = "0.12"

# COLOURS
RED = "\033[1;91m"
CYAN = "\033[1;96m"
BLUE = "\033[94m"
RESET = "\033[0m"

MIAU_BANNER = f"""
╔════════════════════════════════════════════╗
║  {BLUE}M I A U  {RED}•{CYAN}  {CYAN}Audio BPM Scanner             ║
║  {RED}M{CYAN}onty {RED}I{CYAN}nstruments {RED}A{CYAN}udio {RED}U{CYAN}tility {BLUE}v{VERSION}{CYAN}     ║
╚════════════════════════════════════════════╝
"""

# FUNCTION to create playlists
def write_pls(path, tracks):
    with path.open("w", encoding="utf-8") as f:
        f.write("[playlist]\n")
        for i, track in enumerate(tracks, start=1):
            f.write(f"File{i}={track}\n")
        f.write(f"NumberOfEntries={len(tracks)}\n")
        f.write("Version=2\n")

# FUNCTION to determine BPM using librosa
def get_bpm(item):
    try:
        # audio_samples = audio data
        # sample_rate   = samples per second
        # sr=None -> keep the original sample rate
        # (otherwise the file would be resampled to 22050 Hz)
        audio_samples, sample_rate = librosa.load(str(item), mono=True, sr=None)

        # onset_strength = a time series indicating where
        # "sudden changes" occur in the signal
        # (e.g. drum hits, percussion, clear accents)
        #
        # .onset = "where something begins"
        # .onset_strength = "how strong those onsets are over time"
        #
        # In rhythmic music this shows strong, regular peaks.
        # In ambient / drone / meditative music it stays almost flat.
        #
        # strength = average of these values across the entire track.
        # This provides a global measure of how rhythmic the audio file is.
        #
        # Since this project often deals with atmospheric music,
        # this refinement is needed to avoid meaningless BPM values.
        #
        # Note: strength is converted to float()
        # because NumPy (used by librosa) returns a float32 type,
        # which JSON cannot serialize.
        onset_strength = librosa.onset.onset_strength(y=audio_samples, sr=sample_rate)
        strength = float(onset_strength.mean())

        # Too little rhythmic energy -> no meaningful BPM
        # This prevents beatless or nearly beatless music
        # from ending up in a random BPM class.
        #
        # This threshold can still be tuned if necessary.
        #
        # For better insight, 'strength' is also exported to Excel.
        #
        # Possible future improvements:
        # include audio quality in the evaluation using:
        # - dynamic_range = audio_samples.max() - audio_samples.min()
        # - energy_variation = audio_samples.std()
        if strength < RHYTHM_THRESHOLD:
            return None, strength

        # __len__ -> check if tempo has a length (array/list) instead of being a plain float
        tempo, beats = librosa.beat.beat_track(y=audio_samples, sr=sample_rate)
        tempo_val = tempo[0] if hasattr(tempo, "__len__") else tempo

        # Python round(): at .5 -> nearest EVEN number
        bpm = int(round(float(tempo_val)))
        return bpm, strength

    except Exception:
        # if reading/decoding fails
        return None, None

# Create OUTPUT folder
# Create NUMBA CACHE folder
# exist_ok=True  -> fine if folder already exists
# parents=True   -> create parent folders if necessary
OUTPUT_DIR.mkdir(exist_ok=True, parents=True)
Path("numba_cache").mkdir(exist_ok=True, parents=True)

# Load CACHE file (JSON) if it exists
# with -> always closes the file, even on errors
# (prevents memory leaks, file corruption, file locks)
try:
    with CACHE_FILE.open("r", encoding="utf-8") as cachefile:
        bpm_cache = json.load(cachefile)
        if not isinstance(bpm_cache, dict):
            bpm_cache = {}
except (json.JSONDecodeError, OSError):
    bpm_cache = {}

# defaultdict() -> allows adding files to a class without defining it first
rows = []
bpm_groups = defaultdict(list)

# START
print("\033[1;96m" + MIAU_BANNER + "\033[0m")
print("\033[92mSearching for audio files... 🐱\033[0m\n")

# rglob("*") -> recursively scan all subfolders
# .suffix    -> get file extension
items = []
for item in MUSIC_DIR.rglob("*"):
    if item.suffix.lower() in AUDIO_EXTS:
        items.append(item)

total = len(items)
print(f"\033[1mAudio files found: \033[92m{total}\033[0;1m")


if total == 0:
    print("\033[91mNo audio files found. Check the folder structure.\033[0m")
    input("\033[96mPress ENTER to exit.\033[0m")
    exit()


answer = input("Start analysis? \033[92m(y/n)\033[0;1m: ").strip().lower()
if answer != "y":
    print("\033[91mCancelled.\033[0m")
    exit()

# processed counter to display progress
processed = 0

for item in items:
    processed += 1
    percent = (processed / total) * 100

    # Path objects must be converted to str()
    # so they can be stored and compared with the cache
    try:
        key = str(item.resolve())

        # check if BPM and strength were already cached
        if key in bpm_cache:
            bpm = bpm_cache[key]["bpm"]
            strength = bpm_cache[key]["strength"]
        else:
            bpm, strength = get_bpm(item)

            # convert to native Python types so JSON can serialize them
            bpm_val = int(bpm) if bpm is not None else None
            strength_val = float(strength) if strength is not None else None

            bpm_cache[key] = {"bpm": bpm_val, "strength": strength_val}

        # could not be analyzed -> skip
        if strength is None:
            continue

        # handle beatless tracks separately
        if bpm is None:
            klasse = "000"
            rows.append([item.name, "—", klasse, f"{strength:.3f}"])
            bpm_groups[klasse].append(key)

            print(
                f"\033[94m[{processed}/{total} | {percent:5.1f}%]\033[0m "
                f"\033[97m{item.name}\033[0m "
                f"\033[90m→\033[0m "
                f"\033[95mno clear beat\033[0m "
                f"\033[90m→\033[0m "
                f"\033[92m000\033[0m"
            )
            continue

        # assign BPM class (per 10 BPM)
        begin_bpm = (bpm // BPM_RANGE) * BPM_RANGE
        klasse = f"{begin_bpm}-{begin_bpm + BPM_RANGE - 1}"

        rows.append([item.name, bpm, klasse, f"{strength:.3f}"])
        bpm_groups[klasse].append(key)

        print(
            f"\033[94m[{processed}/{total} | {percent:5.1f}%]\033[0m "
            f"\033[97m{item.name}\033[0m "
            f"\033[90m→\033[0m "
            f"\033[93m{bpm} BPM\033[0m "
            f"\033[90m→\033[0m "
            f"\033[92m{klasse}\033[0m"
        )

    except Exception as e:
        print(f"⚠️ \033[1m{item.name} skipped:\033[0m \033[91m{e}\033[0m")


# Save cache
with CACHE_FILE.open("w", encoding="utf-8") as f:
    json.dump(bpm_cache, f, indent=2)


# Create Excel
wb = Workbook()
ws = wb.active
ws.title = "Music Library"

ws.append(["File", "BPM", "Class", "Rhythm strength"])


# Header formatting
for cell in ws[1]:
    cell.font = Font(name="Calibri", size=12, bold=True)
    cell.alignment = Alignment(horizontal="center")

for r in rows:
    ws.append(r)

# Column widths
ws.column_dimensions["A"].width = 100
ws.column_dimensions["B"].width = 20
ws.column_dimensions["C"].width = 20
ws.column_dimensions["D"].width = 20


# Center BPM / Class / Strength
for row in ws.iter_rows(min_row=2, min_col=2, max_col=4):
    for cell in row:
        cell.alignment = Alignment(horizontal="center")

# Save Excel
excel_path = OUTPUT_DIR / "MusicLibrary.xlsx"
wb.save(excel_path)

# Create playlists (only if class contains at least 2 tracks)
for klasse, tracks in bpm_groups.items():
    if len(tracks) >= 2:
        filename = OUTPUT_DIR / f"bpm_{klasse}.pls"
        write_pls(filename, tracks)


print("\n\033[92mDone.\033[0m")
print("\033[1mBPM cache updated.")
print("Playlists created.")
print(f"Excel: \033[92m{excel_path}\033[0m")

print(f"\n\033[1mThank you for using\033[0m "
      "\033[1;91mM\033[1;96monty \033[1;91mI\033[1;96mnstruments "
      "\033[1;91mA\033[1;96mudio \033[1;91mU\033[1;96mtility\033[0m 🐈")