# Photo Library Report

Scans a folder and all its subfolders for photos and produces an Excel workbook that lists, for every photo:

| Group | Columns |
|---|---|
| **File** | Preview thumbnail, file name, folder, relative folder, full path (click to open), type, size |
| **Contents (AI)** | Subject, subject details, scene/setting, number of people, other objects, photo highlight, lighting, composition, technical quality notes, mood, dominant colours, keywords |
| **Capture** | Date/time taken (and UTC offset), camera make & model, lens, focal length (and 35 mm equivalent), aperture, shutter speed, ISO, exposure compensation, exposure value (EV100), exposure mode, metering, flash, white balance |
| **Image** | Width, height, megapixels |
| **Location** | GPS latitude/longitude/altitude and a clickable map link |

A **Summary** sheet shows totals, date range, photos per year, cameras, lenses, file types, most common keywords and any files that had problems. The Photos sheet has filters on every column and frozen headers.

Supported formats: JPEG, PNG, TIFF, WebP, BMP, GIF, HEIC/HEIF (iPhone), and RAW (CR2, CR3, NEF, ARW, DNG, ORF, RW2, RAF, PEF, SRW and more).

## Setup (once)

1. Install **Python 3.9 or newer** from <https://www.python.org/downloads/> (on Windows tick *Add python.exe to PATH*).
2. Choose how photo contents are described:
   - **Claude (cloud, most detailed):** create an API key at <https://console.anthropic.com>. Each photo is downscaled to about 1.5 MP before upload; each photo is one API request (about 1,600 image tokens in, ~500 text tokens out); see <https://www.anthropic.com/pricing> for current rates. Try `--limit 20` first to see the cost on your account.
   - **Ollama (local, private, free):** install from <https://ollama.com>, then run `ollama pull gemma3` (or another vision model such as `qwen2.5vl` or `llava`). Slower, and descriptions are less detailed, but no photo leaves your computer.
   - **None:** only camera/file data, no subject description.

## Running it

**Easiest:** double-click `run_report.bat` (Windows) or `run_report.command` (macOS). The first run sets up its own Python environment; then it asks for the folder (you can drag it into the window) and the analyzer. On macOS the report is saved to your Desktop; on Windows it is saved next to the launcher.

> macOS may block the `.command` file the first time: right-click it → *Open* → *Open*.

**Command line:**

```bash
pip install -r requirements.txt

# Claude
export ANTHROPIC_API_KEY=sk-ant-...           # Windows: set ANTHROPIC_API_KEY=sk-ant-...
python photo_report.py ~/Pictures

# Ollama (local)
python photo_report.py ~/Pictures --analyzer ollama --model gemma3

# Metadata only, custom output file
python photo_report.py "D:\Photos\2024" --analyzer none -o "D:\Reports\2024.xlsx"

# Try it on 20 photos first
python photo_report.py ~/Pictures --limit 20
```

### Options

| Option | Default | Meaning |
|---|---|---|
| `-o, --output FILE` | `Photo Report <date>.xlsx` in the current folder | Where to save the workbook |
| `--analyzer claude\|ollama\|none` | `claude` | How to describe contents |
| `--model NAME` | `claude-haiku-5-5` / `gemma3` | AI model; e.g. `claude-sonnet-5-5` for richer descriptions |
| `--workers N` | 4 (1 for Ollama) | Photos processed in parallel |
| `--no-thumbnails` | thumbnails on | Leave out preview images (recommended above ~20,000 photos to keep the file small) |
| `--thumb-px N` | 120 | Thumbnail size |
| `--ai-max-px N` | 1568 | Longest side of the image sent to the AI |
| `--limit N` | – | Only process the first N photos |
| `--include-hidden` | off | Also scan hidden files/folders |
| `--no-cache` | cache on | Don't reuse earlier AI results |

### Re-running is cheap

AI results are cached in `.photo_report_cache.json` next to the report. Re-running on the same library only analyzes new or changed photos. If you stop a run with **Ctrl+C**, a partial report is still written and the next run picks up where it left off.

## Notes

- **Date taken** comes from the camera's EXIF data (JPEG, HEIC, CR2, CR3, NEF, ...). If a photo has no EXIF date, the program tries, in order: XMP metadata in the file, a Google Photos Takeout `.json` file next to the photo, [ExifTool](https://exiftool.org) if it is installed, and a date in the file name (e.g. `IMG_20230714_182205.jpg`). Only if all of these fail does it use the file's modified date. The *Date Source* column says where each date came from, and the Summary sheet counts them.
- Photos that were edited, exported, or sent through messaging/social apps often have their EXIF data removed. The original camera files still have it.
- **Exposure Value (EV100)** is computed from aperture, shutter speed and ISO. It is a single number for how bright the scene was (about 15 for bright sun, 10–12 for overcast, 5–8 for indoor, below 0 for night sky).
- The AI is instructed not to identify people by name.
- Files that couldn't be read are still listed, with the reason in the *Status* column.
- Without `rawpy`, RAW files still get camera data but may not get a thumbnail or AI description.
