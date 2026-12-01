#!/usr/bin/env python
"""Summarize every shift of one experiment over a date range, as a spreadsheet (and optionally slides).

Run on an S3DF data-transfer node (sdfdtn*) or an OnDemand terminal (not s3dflogin):

    python shift_summary.py --expt T638                        # last 30 days of T638
    python shift_summary.py --expt E338 --also TEST BEAMPHYS   # also pick up TEST/BEAMPHYS DAQs on E338 days
    python shift_summary.py --expt E338 --start 2025-09-01 --end 2026-06-30 --out E338.xlsx --pptx E338.pptx
    python shift_summary.py --list-expts --start 2026-10-01    # which experiment folders have data in the range

Output (upload to Google Drive; it opens as a Google Sheet / Google Slides):
  * <out>.xlsx  - an "Overview" tab with one row per shift, then one tab per shift: day banner,
                  numbered blocks with a time range and a description, one row per DAQ, and the
                  DAQ numbers with no data at the bottom.
  * <pptx>      - optional: a title slide, an overview slide, and one or more slides per shift.
  * <notes>.csv - a notes file listing every DAQ. Fill in block titles / descriptions / "what was done"
                  there and rerun with --notes to rebuild the sheet with your wording.

How DAQs are grouped:
  shift  = consecutive calendar days with data (an owl shift past midnight stays one shift);
           use --split-days to make every date its own shift.
  block  = consecutive DAQs, starting a new block when there is a gap longer than --block-gap
           minutes or a scan of a different PV starts. A DAQ with a title in the notes file
           always starts a new block with that title.

Reading every .mat over a year is slow, so per-DAQ results are cached (see --cache); only new or
changed DAQ folders are re-read. The cache can be shared by a group: point FACET_DAQ_CACHE at a
group-writable file and everyone reuses each other's reads.

Scan PVs are given readable names from PV_LABELS below; add your own with --pv-labels labels.csv
(two columns: regex,label).

Environment variables (all optional):
  FACET_DAQ_ROOT   data folder (default: the FACET-II S3DF path in daq_table.py)
  FACET_DAQ_CACHE  cache file (default: ~/.cache/facet_daq_summary/cache.json)

Needs scipy + h5py + openpyxl, and python-pptx for --pptx (pip install -r requirements.txt).
"""
import argparse
import csv
import datetime as dt
import json
import os
import re
import sys
from collections import Counter, OrderedDict
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from daq_table import (ROOT, first_int, file_times, human, params_of, size_and_cams,  # noqa: E402
                       text, time_in_mat)

# Friendly names for scan PVs. Add your own: (regex on the PV, label).
PV_LABELS = [
    (r"PSDL:HT10", "LH pulse stacker delay"),
    (r"SIOC:SYS1:ML02:AO399", "LH delay (matlab PV)"),
    (r"TCAV:LI20:2400:P", "XTCAV phase (streak calibration)"),
    (r"TCAV:IN20", "TCAV0 phase"),
    (r"COLL:LI20:2069", "notch collimator"),
    (r"COLL:LI20", "collimator"),
    (r"WPLT|WAVEPLATE|HWP", "LH waveplate"),
    (r"KLYS:LI11|LI11.*PHAS|L1.*PHAS|L1S", "L1 phase"),
    (r"KLYS:LI1[4-9]|LI1[4-9].*PHAS|L2.*PHAS|L2S|MKB", "L2 phase / multiknob"),
    (r"BLEN", "bunch length monitor"),
    (r"QUAD|BCTRL", "quadrupole"),
]
TYPE_FILL = {"scan": "DDEBF7", "dummy": "EDEDED", "?": "FCE4D6"}


def load_pv_labels(path):
    """Extra (regex, label) pairs from a CSV, checked before the built-in PV_LABELS."""
    out = []
    with open(path, newline="") as f:
        for row in csv.reader(f):
            if len(row) >= 2 and row[0].strip() and not row[0].startswith("#") and row[0].strip() != "regex":
                out.append((row[0].strip(), row[1].strip()))
    return out


def default_cache():
    env = os.environ.get("FACET_DAQ_CACHE")
    if env:
        return env
    return str(Path.home() / ".cache" / "facet_daq_summary" / "cache.json")


def read_cache(path):
    try:
        return json.loads(Path(path).read_text())
    except (OSError, ValueError):
        return {}


def write_cache(path, new):
    """Merge our new entries into whatever is on disk now (someone else may have written meanwhile),
    then write to a temp file and rename it, so a reader never sees a half-written cache."""
    path = Path(path)
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        merged = read_cache(path)
        merged.update(new)
        tmp = path.with_name(f".{path.name}.{os.getpid()}.tmp")
        old_mask = os.umask(0o002)                    # keep a shared cache group-writable
        try:
            tmp.write_text(json.dumps(merged))
        finally:
            os.umask(old_mask)
        os.replace(tmp, path)
    except OSError as e:
        print(f"could not write cache {path}: {e}", file=sys.stderr)


def pv_label(pv):
    for pat, lab in PV_LABELS:
        if re.search(pat, pv, re.I):
            return lab
    return pv


def parse_date(s):
    s = s.strip()
    for fmt in ("%Y-%m-%d", "%Y%m%d", "%m/%d/%Y", "%m/%d/%y"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    sys.exit(f"bad date {s!r}: use 2025-09-01")


def day_dirs(root, expt, start, end):
    """(date, Path) for each YYYYMMDD folder of this experiment inside [start, end]."""
    out = []
    for y in range(start.year, end.year + 1):
        ydir = Path(root) / expt / str(y)
        try:                                     # some folders (e.g. fontconfig) are not readable
            if not ydir.is_dir():
                continue
            entries = list(ydir.iterdir())
        except OSError:
            continue
        for p in entries:
            if re.fullmatch(r"\d{8}", p.name) and p.is_dir():
                d = dt.date(int(p.name[:4]), int(p.name[4:6]), int(p.name[6:]))
                if start <= d <= end:
                    out.append((d, p))
    return sorted(out)


def folder_key(d):
    """Cheap fingerprint of a DAQ folder so the cache notices new or rewritten files."""
    n, size, mt = 0, 0, 0.0
    for r, _, files in os.walk(d):
        for f in files:
            try:
                s = os.stat(os.path.join(r, f))
            except OSError:
                continue
            n, size, mt = n + 1, size + s.st_size, max(mt, s.st_mtime)
    return f"{n}:{size}:{mt:.0f}"


def read_daq(expt, day, n, d):
    """One DAQ -> dict (same fields as daq_table.py, plus the datetime as ISO)."""
    mats = sorted(d.glob(f"{expt}_{n}.mat")) or sorted(d.glob("*.mat"))
    try:
        p = params_of(str(mats[0])) if mats else {}
        err = "" if mats else "(no .mat)"
    except ImportError:
        p, err = {}, "(needs numpy+scipy)"
    except Exception as e:
        p, err = {}, f"(could not read .mat: {type(e).__name__})"
    pv = text(p.get("scanPVs"))
    dim = first_int(p.get("scanDim")) if p.get("scanDim") is not None else (1 if pv else 0)
    steps = first_int(p.get("n_step")) if p.get("n_step") is not None else ""
    if not p:
        kind, steps = "?", ""
    elif dim == 0 or not pv:
        kind, pv, steps = "dummy", "", 1
    else:
        kind = "scan"
    size, cams = size_and_cams(d)
    t_in = None
    if mats and p:
        try:
            t_in, _ = time_in_mat(str(mats[0]))
        except Exception:
            t_in = None
    f0, _ = file_times(d)
    if t_in:
        when, src = t_in, "mat"
    elif f0 and f0.date() <= day:              # later file times are the S3DF copy, not the DAQ
        when, src = f0, "file"
    else:
        when, src = None, ""
    return {"expt": expt, "daq": n, "folder_date": day.isoformat(),
            "when": when.isoformat(timespec="seconds") if when else "", "time_source": src,
            "type": kind, "scan_pv": pv, "steps": steps, "shots": first_int(p.get("n_shot")),
            "cameras": ", ".join(cams), "size": size,
            "comment": text(p.get("comment")) or err or ""}


def collect(a):
    cache, new = read_cache(a.cache), {}
    main_days = {d for d, _ in day_dirs(a.root, a.expt, a.start, a.end)}
    if not main_days:
        sys.exit(f"no {a.expt} folders between {a.start} and {a.end} under {a.root}\n"
                 f"(try --list-expts to see which experiments have data)")
    rows, nfold = [], 0
    for expt in [a.expt] + a.also:
        for day, ddir in day_dirs(a.root, expt, a.start, a.end):
            # the extra experiments only count on (or the day after) a main-experiment day
            if expt != a.expt and not ({day, day - dt.timedelta(days=1)} & main_days):
                continue
            pat = re.compile(rf"{re.escape(expt)}_(\d+)$")
            for p in sorted(ddir.iterdir()):
                m = pat.match(p.name)
                if not (p.is_dir() and m):
                    continue
                n = int(m.group(1))
                key, fp = str(p), folder_key(p)
                hit = cache.get(key)
                if hit and hit.get("_fp") == fp:
                    rec = hit
                else:
                    rec = read_daq(expt, day, n, p)
                    rec["_fp"] = fp
                    new[key] = rec
                    nfold += 1
                    if nfold % 25 == 0:
                        print(f"  read {nfold} new DAQ folders ...", file=sys.stderr)
                rows.append(dict(rec))
    if new:
        write_cache(a.cache, new)
    for r in rows:
        r["dt"] = dt.datetime.fromisoformat(r["when"]) if r["when"] else None
        r["day"] = dt.date.fromisoformat(r["folder_date"])
    rows.sort(key=lambda r: (r["day"], r["daq"]))
    print(f"{len(rows)} DAQs ({nfold} read, {len(rows) - nfold} from cache)", file=sys.stderr)
    return rows


def load_notes(path):
    """notes CSV -> {daq: {block_title, block_description, what, skip}}"""
    if not path or not Path(path).is_file():
        return {}
    out = {}
    with open(path, newline="") as f:
        for r in csv.DictReader(f):
            try:
                n = int(r.get("DAQ", "").strip())
            except ValueError:
                continue
            out[n] = {k: (r.get(k) or "").strip() for k in ("block_title", "block_description", "what", "skip")}
    return out


def split_shifts(rows, split_days):
    shifts = []
    for r in rows:
        if shifts and (r["day"] == shifts[-1][-1]["day"] or
                       (not split_days and (r["day"] - shifts[-1][-1]["day"]).days <= 1)):
            shifts[-1].append(r)
        else:
            shifts.append([r])
    return shifts


def split_blocks(shift, gap_min, notes):
    blocks, last_pv = [], None
    for r in shift:
        note = notes.get(r["daq"], {})
        new = not blocks or bool(note.get("block_title"))
        if blocks and not new:
            prev = blocks[-1]["daqs"][-1]
            if r["dt"] and prev["dt"] and (r["dt"] - prev["dt"]).total_seconds() > gap_min * 60:
                new = True
            if r["day"] != prev["day"]:
                new = True
            if r["type"] == "scan" and last_pv and r["scan_pv"] != last_pv:
                new = True
        if new:
            blocks.append({"daqs": [], "title": note.get("block_title", ""),
                           "description": note.get("block_description", "")})
            last_pv = None
        blocks[-1]["daqs"].append(r)
        if r["type"] == "scan":
            last_pv = r["scan_pv"]
    for b in blocks:
        auto_title, auto_desc = describe(b["daqs"])
        b["title"] = b["title"] or auto_title
        b["description"] = b["description"] or auto_desc
    return blocks


def describe(daqs):
    """Automatic block title + description from the scan PVs, types and cameras."""
    scans = [r for r in daqs if r["type"] == "scan"]
    dummies = [r for r in daqs if r["type"] == "dummy"]
    labels = list(OrderedDict.fromkeys(pv_label(r["scan_pv"]) for r in scans))
    if scans:
        title = ("Scan: " if len(scans) == 1 else "Scans: ") + ", ".join(labels)
        if dummies:
            title += f" (+{len(dummies)} dummy)"
    elif dummies:
        c = Counter(r["comment"] for r in dummies if r["comment"]).most_common(1)
        title = "Dummy DAQs" + (f": {c[0][0][:70]}" if c else "")
    else:
        title = "DAQs (no .mat read)"
    cams = Counter(c.strip() for r in daqs for c in r["cameras"].split(",") if c.strip())
    parts = []
    if scans:
        parts.append(f"{len(scans)} scan{'s' * (len(scans) > 1)} of " +
                     ", ".join(OrderedDict.fromkeys(r["scan_pv"] for r in scans)))
    if dummies:
        parts.append(f"{len(dummies)} dummy DAQ{'s' * (len(dummies) > 1)}")
    if cams:
        parts.append("cameras " + ", ".join(cams))
    return title, "; ".join(parts) + "."


def missing_daqs(shift, all_numbers):
    """DAQ numbers inside this shift's range with no folder in any of the scanned experiments."""
    nums = [r["daq"] for r in shift]
    return [n for n in range(min(nums), max(nums) + 1) if n not in all_numbers]


def shift_name(shift):
    d0, d1 = shift[0]["day"], shift[-1]["day"]
    if d0 == d1:
        return d0.strftime("%d %b %Y").lstrip("0")
    if d0.month == d1.month:
        return f"{d0.day}-{d1.day} {d1.strftime('%b %Y')}"
    return f"{d0.strftime('%d %b').lstrip('0')} - {d1.strftime('%d %b %Y').lstrip('0')}"


# ------------------------------------------------------------------ outputs

def write_xlsx(path, a, shifts, notes, all_numbers):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    F = "Arial"
    thin = Side(style="thin", color="D0D0D0")
    DAY = PatternFill("solid", fgColor="404040")
    BLOCK = PatternFill("solid", fgColor="DCE6F1")
    HDR = PatternFill("solid", fgColor="F2F2F2")
    wb = Workbook()
    ov = wb.active
    ov.title = "Overview"
    ov["A1"] = f"{a.expt} shifts, {a.start:%d %b %Y} to {a.end:%d %b %Y}"
    ov["A1"].font = Font(name=F, size=14, bold=True)
    ov["A2"] = (f"One row per shift (consecutive days with {a.expt} data"
                + (f", plus {', '.join(a.also)} DAQs on those days" if a.also else "") +
                "). Each shift has its own tab. Times are DAQ save times (data_struct.save_info.local_time).")
    ov["A2"].font = Font(name=F, size=9, italic=True, color="595959")
    ov.merge_cells("A2:J2")
    heads = ["Shift", "Go to tab", "Dates", "DAQs", "Scans", "Dummies", "DAQ range", "Data", "Cameras", "Blocks"]
    for j, h in enumerate(heads, 1):
        c = ov.cell(4, j, h)
        c.font = Font(name=F, size=10, bold=True)
        c.fill = HDR
    used = set()
    for i, shift in enumerate(shifts, 1):
        name = shift_name(shift)
        tab = re.sub(r"[\[\]:*?/\\]", "", name)[:28]
        while tab in used:
            tab = tab[:26] + f"_{i}"
        used.add(tab)
        blocks = split_blocks([r for r in shift if not notes.get(r["daq"], {}).get("skip")], a.block_gap, notes)
        cams = Counter(c.strip() for r in shift for c in r["cameras"].split(",") if c.strip())
        vals = [i, tab, name, len(shift), sum(r["type"] == "scan" for r in shift),
                sum(r["type"] == "dummy" for r in shift),
                f"{shift[0]['daq']}-{shift[-1]['daq']}", human(sum(r["size"] for r in shift)),
                ", ".join(c for c, _ in cams.most_common()),
                "\n".join(f"{k}. {b['title']}" for k, b in enumerate(blocks, 1))]
        for j, v in enumerate(vals, 1):
            c = ov.cell(4 + i, j, v)
            c.font = Font(name=F, size=10)
            c.alignment = Alignment(vertical="top", wrap_text=j in (9, 10))
            c.border = Border(bottom=thin)
        ov.cell(4 + i, 2).hyperlink = f"#'{tab}'!A1"
        ov.cell(4 + i, 2).font = Font(name=F, size=10, color="0563C1", underline="single")
        _shift_tab(wb, tab, name, a, shift, blocks, missing_daqs(shift, all_numbers), F, thin, DAY, BLOCK, HDR)
    tot = len(shifts) + 5
    ov.cell(tot + 1, 1, "Total").font = Font(name=F, size=10, bold=True)
    for col, letter in ((4, "D"), (5, "E"), (6, "F")):
        ov.cell(tot + 1, col, f"=SUM({letter}5:{letter}{tot - 1})").font = Font(name=F, size=10, bold=True)
    for col, w in zip("ABCDEFGHIJ", [6, 16, 20, 7, 7, 8, 13, 10, 30, 70]):
        ov.column_dimensions[col].width = w
    ov.freeze_panes = "A5"
    wb.save(path)


def _shift_tab(wb, tab, name, a, shift, blocks, missing, F, thin, DAY, BLOCK, HDR):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    ws = wb.create_sheet(tab)
    expts = list(OrderedDict.fromkeys(r["expt"] for r in shift))
    ws["A1"] = f"{a.expt} shift {name}"
    ws["A1"].font = Font(name=F, size=14, bold=True)
    ws["A2"] = (f"Experiments: {', '.join(expts)}. DAQs grouped into blocks automatically "
                f"(gap > {a.block_gap:g} min or a new scan PV); edit titles with --notes.")
    ws["A2"].font = Font(name=F, size=9, italic=True, color="595959")
    ws.merge_cells("A2:G2")
    cols = ["Time", "DAQ", "Expt", "Type", "Shots/step", "Cameras", "What was done"]
    r, cur_day, k = 4, None, 0
    for b in blocks:
        bday = b["daqs"][0]["day"]
        if bday != cur_day:
            if cur_day is not None:
                r += 1
            cur_day = bday
            ws.cell(r, 1, bday.strftime("%A %d %B %Y")).font = Font(name=F, size=12, bold=True, color="FFFFFF")
            for c in range(1, 8):
                ws.cell(r, c).fill = DAY
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
            r += 1
            for j, h in enumerate(cols, 1):
                c = ws.cell(r, j, h)
                c.font = Font(name=F, size=9, bold=True, color="404040")
                c.fill = HDR
            r += 1
        k += 1
        times = [d["dt"] for d in b["daqs"] if d["dt"]]
        span = "" if not times else (f"{min(times):%H:%M}" if min(times) == max(times)
                                     else f"{min(times):%H:%M}–{max(times):%H:%M}")
        ws.cell(r, 1, span)
        ws.cell(r, 2, f"{k}. {b['title']}")
        for c in range(1, 8):
            cell = ws.cell(r, c)
            cell.fill = BLOCK
            cell.font = Font(name=F, size=11, bold=True)
            cell.border = Border(top=Side(style="thin", color="8EA9C1"))
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
        r += 1
        ws.cell(r, 2, b["description"]).font = Font(name=F, size=9, italic=True, color="404040")
        ws.cell(r, 2).alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
        ws.row_dimensions[r].height = 15 * (1 + len(b["description"]) // 140)
        r += 1
        for d in b["daqs"]:
            what = a._notes.get(d["daq"], {}).get("what") or d["comment"] or "(no comment)"
            if d["type"] == "scan" and d["scan_pv"] and d["scan_pv"] not in what:
                what += f"  [scan {d['scan_pv']}, {d['steps']} steps]"
            if d["size"] < 50_000:
                what += f"  [only {human(d['size'])} saved]"
            vals = [d["dt"].time() if d["dt"] else "", d["daq"], d["expt"], d["type"], d["shots"],
                    d["cameras"], what]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                c.font = Font(name=F, size=10)
                c.border = Border(bottom=thin)
                c.alignment = Alignment(vertical="top", wrap_text=(j in (6, 7)))
            ws.cell(r, 1).number_format = "hh:mm:ss"
            ws.cell(r, 4).fill = PatternFill("solid", fgColor=TYPE_FILL.get(d["type"], "FFFFFF"))
            if d["time_source"] == "file":
                ws.cell(r, 1).font = Font(name=F, size=10, italic=True, color="808080")
            r += 1
        r += 1
    if missing:
        r += 1
        ws.cell(r, 1, "No data on S3DF (DAQ number used, nothing saved, or saved under another experiment)"
                ).font = Font(name=F, size=9, bold=True)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
        ws.cell(r + 1, 2, ", ".join(map(str, missing))).font = Font(name=F, size=9)
        ws.cell(r + 1, 2).alignment = Alignment(wrap_text=True)
        ws.merge_cells(start_row=r + 1, start_column=2, end_row=r + 1, end_column=7)
    for col, w in zip("ABCDEFG", [13, 9, 10, 8, 10, 27, 70]):
        ws.column_dimensions[col].width = w


def write_pptx(path, a, shifts, notes):
    try:
        from pptx import Presentation
        from pptx.dml.color import RGBColor
        from pptx.util import Inches, Pt
    except ImportError:
        print("python-pptx not installed: python3 -m pip install --user python-pptx", file=sys.stderr)
        return False
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    blank = prs.slide_layouts[6]
    DARK, GREY, BLUE = RGBColor(0x26, 0x26, 0x26), RGBColor(0x59, 0x59, 0x59), RGBColor(0x1F, 0x4E, 0x79)

    def title(slide, t, sub=None):
        tb = slide.shapes.add_textbox(Inches(0.5), Inches(0.35), Inches(12.3), Inches(0.8)).text_frame
        tb.text = t
        tb.paragraphs[0].runs[0].font.size = Pt(28)
        tb.paragraphs[0].runs[0].font.bold = True
        tb.paragraphs[0].runs[0].font.color.rgb = DARK
        if sub:
            p = tb.add_paragraph()
            p.text = sub
            p.runs[0].font.size = Pt(14)
            p.runs[0].font.color.rgb = GREY

    def table(slide, header, rows, widths, top=1.45):
        shp = slide.shapes.add_table(len(rows) + 1, len(header), Inches(0.5), Inches(top),
                                     Inches(sum(widths)), Inches(0.3 * (len(rows) + 1)))
        t = shp.table
        for j, w in enumerate(widths):
            t.columns[j].width = Inches(w)
        for j, h in enumerate(header):
            t.cell(0, j).text = h
        for i, row in enumerate(rows, 1):
            for j, v in enumerate(row):
                t.cell(i, j).text = str(v)
        for i in range(len(rows) + 1):
            for j in range(len(header)):
                for p in t.cell(i, j).text_frame.paragraphs:
                    for run in p.runs:
                        run.font.size = Pt(12 if i == 0 else 11)

    s = prs.slides.add_slide(blank)
    tb = s.shapes.add_textbox(Inches(0.8), Inches(2.6), Inches(11.7), Inches(2)).text_frame
    tb.text = f"{a.expt} shift summary"
    tb.paragraphs[0].runs[0].font.size = Pt(40)
    tb.paragraphs[0].runs[0].font.bold = True
    p = tb.add_paragraph()
    p.text = (f"{a.start:%B %Y} – {a.end:%B %Y}: {len(shifts)} shifts, "
              f"{sum(len(x) for x in shifts)} DAQs")
    p.runs[0].font.size = Pt(20)
    p.runs[0].font.color.rgb = BLUE

    ov = [[shift_name(x), len(x), sum(r["type"] == "scan" for r in x), f"{x[0]['daq']}-{x[-1]['daq']}",
           human(sum(r["size"] for r in x))] for x in shifts]
    for i in range(0, len(ov), 15):
        s = prs.slides.add_slide(blank)
        title(s, "Overview" + (" (cont.)" if i else ""))
        table(s, ["Shift", "DAQs", "Scans", "DAQ range", "Data"], ov[i:i + 15], [4.5, 1.3, 1.3, 2.6, 1.6])

    per = 12
    for x in shifts:
        blocks = split_blocks([r for r in x if not notes.get(r["daq"], {}).get("skip")], a.block_gap, notes)
        rows = []
        for k, b in enumerate(blocks, 1):
            ts = [d["dt"] for d in b["daqs"] if d["dt"]]
            nums = [d["daq"] for d in b["daqs"]]
            rows.append([f"{min(ts):%a %H:%M}" if ts else "", f"{k}. {b['title']}",
                         f"{nums[0]}" if len(nums) == 1 else f"{nums[0]}-{nums[-1]} ({len(nums)})"])
        for i in range(0, len(rows), per):
            s = prs.slides.add_slide(blank)
            title(s, f"{a.expt} shift {shift_name(x)}" + (" (cont.)" if i else ""),
                  f"{len(x)} DAQs, {', '.join(OrderedDict.fromkeys(r['expt'] for r in x))}")
            table(s, ["Start", "Block", "DAQs"], rows[i:i + per], [1.6, 8.6, 2.1], top=1.6)
    prs.save(path)
    return True


def write_notes_template(path, shifts, notes):
    """Every DAQ with its auto block, so titles/descriptions can be edited and fed back with --notes."""
    with open(path, "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["DAQ", "date", "time", "expt", "type", "scan_pv", "comment",
                    "block_title", "block_description", "what", "skip"])
        for x in shifts:
            for b in split_blocks(x, A.block_gap, notes):
                for i, d in enumerate(b["daqs"]):
                    nt = notes.get(d["daq"], {})
                    w.writerow([d["daq"], d["dt"].date() if d["dt"] else d["day"],
                                d["dt"].strftime("%H:%M:%S") if d["dt"] else "",
                                d["expt"], d["type"], d["scan_pv"], d["comment"],
                                b["title"] if i == 0 else "", b["description"] if i == 0 else "",
                                nt.get("what", ""), nt.get("skip", "")])


def main():
    global A
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--expt", help="experiment folder name, e.g. E338 or T638 (required unless --list-expts)")
    ap.add_argument("--also", nargs="*", default=[],
                    help="other experiment folders (e.g. TEST BEAMPHYS) to include on the same days")
    ap.add_argument("--start", type=parse_date, default=None, help="first day (default: 30 days before --end)")
    ap.add_argument("--end", type=parse_date, default=None, help="last day (default: today)")
    ap.add_argument("--root", default=ROOT)
    ap.add_argument("--out", default=None, help="output .xlsx (default <EXPT>_shift_summary.xlsx)")
    ap.add_argument("--pptx", default=None, help="also write a slide deck here")
    ap.add_argument("--notes", default=None, help="notes CSV with your block titles/descriptions")
    ap.add_argument("--block-gap", type=float, default=20, help="minutes of no DAQs that start a new block")
    ap.add_argument("--split-days", action="store_true", help="every date is its own shift")
    ap.add_argument("--cache", default=None, help="cache file (default: $FACET_DAQ_CACHE or "
                    "~/.cache/facet_daq_summary/cache.json)")
    ap.add_argument("--pv-labels", default=None, help="CSV of extra regex,label names for scan PVs")
    ap.add_argument("--list-expts", action="store_true", help="list experiments with data in the range and exit")
    a = ap.parse_args()
    A = a
    a.end = a.end or dt.date.today()
    a.start = a.start or a.end - dt.timedelta(days=30)
    if a.start > a.end:
        ap.error("--start is after --end")
    if a.pv_labels:
        PV_LABELS[:0] = load_pv_labels(a.pv_labels)

    if a.list_expts:
        for e in sorted(p.name for p in Path(a.root).iterdir() if p.is_dir()):
            if e.startswith("@"):
                continue
            days = day_dirs(a.root, e, a.start, a.end)
            if days:
                print(f"{e:12s} {len(days):4d} days  {days[0][0]} .. {days[-1][0]}")
        return

    if not a.expt:
        ap.error("--expt is required (use --list-expts to see which experiments have data)")
    a.out = a.out or f"{a.expt}_shift_summary_{a.start:%Y%m%d}-{a.end:%Y%m%d}.xlsx"
    a.cache = a.cache or default_cache()
    notes = load_notes(a.notes)
    a._notes = notes
    rows = collect(a)
    all_numbers = {r["daq"] for r in rows}
    shifts = split_shifts(rows, a.split_days)

    write_xlsx(a.out, a, shifts, notes, all_numbers)
    print(f"wrote {os.path.abspath(a.out)}: {len(shifts)} shifts, {len(rows)} DAQs")
    tmpl = a.notes or str(Path(a.out).with_name(Path(a.out).stem + "_notes.csv"))
    if not a.notes or not Path(a.notes).is_file():
        write_notes_template(tmpl, shifts, notes)
        print(f"wrote {os.path.abspath(tmpl)}: edit block_title / block_description / what, "
              f"then rerun with --notes {tmpl}")
    if a.pptx and write_pptx(a.pptx, a, shifts, notes):
        print(f"wrote {os.path.abspath(a.pptx)}")
    print()
    for i, x in enumerate(shifts, 1):
        print(f"{i:3d}. {shift_name(x):24s} {len(x):4d} DAQs  {x[0]['daq']}-{x[-1]['daq']}")


A = None
if __name__ == "__main__":
    main()
