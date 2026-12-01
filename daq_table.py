#!/usr/bin/env python
"""One table of every DAQ for the given dates and experiments: what it was and the DAQ comment.

Run on an S3DF data-transfer node (sdfdtn*) or an OnDemand terminal (not s3dflogin):
    python daq_table.py --date 10/17 10/18 --expt TEST BEAMPHYS T638
    python daq_table.py --date 2026-10-16 --expt E338
    python daq_table.py --date 10/17 --expt T638 --csv daqs.csv                    # also save as CSV (opens in Excel/Sheets)
    python daq_table.py --date 10/17 10/18 --expt T638 --times-tsv --skip-empty   # DAQ times only, to paste into a sheet

Columns: date | time | expt | DAQ | type | scan PV | steps | shots/step | cameras | size | comment
The comment is the text the DAQ posts to the elog (data_struct.params.comment in the DAQ .mat).
Needs scipy + h5py to read the .mat files (pip install -r requirements.txt).
The data folder defaults to the FACET-II S3DF path below; set FACET_DAQ_ROOT or pass --root to change it.
"""
import argparse
import csv
import datetime as dt
import os
import re
import sys
from pathlib import Path

ROOT = os.environ.get("FACET_DAQ_ROOT",
                      "/sdf/data/ad/fs/transition/nfs/slac/g/facet/matlab/data_prod/nas-li20-pm00")


def ymd(d, year):
    d = d.strip()
    if re.fullmatch(r"\d{8}", d):
        return d
    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})(?:/(\d{2,4}))?", d)
    if m:
        y = m.group(3) or str(year)
        return f"{'20' + y if len(y) == 2 else y}{int(m.group(1)):02d}{int(m.group(2)):02d}"
    m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", d)
    if m:
        return f"{m.group(1)}{int(m.group(2)):02d}{int(m.group(3)):02d}"
    sys.exit(f"bad date {d!r}: use 10/16, 2026-10-16 or 20261016")


def human(n):
    for u in ("B", "kB", "MB", "GB", "TB"):
        if n < 1000 or u == "TB":
            return f"{n:.0f} {u}" if u == "B" else f"{n:.1f} {u}"
        n /= 1000.0


def _flat(v):
    """Flatten lists / numpy arrays without needing numpy."""
    if hasattr(v, "ravel"):
        v = v.ravel().tolist()
    if isinstance(v, (list, tuple)):
        out = []
        for x in v:
            out += _flat(x)
        return out
    return [v]


def text(v):
    if v is None:
        return ""
    if isinstance(v, bytes):
        v = v.decode(errors="replace")
    if isinstance(v, str):
        return " ".join(v.split())
    return " ".join(t for t in (" ".join(str(x).split()) for x in _flat(v)) if t)


def first_int(v):
    try:
        return int(float(_flat(v)[0]))
    except Exception:
        return ""


def params_of(matfile):
    """data_struct.params as a dict (old-style or v7.3 .mat)."""
    try:
        import h5py
        if h5py.is_hdf5(matfile):
            with h5py.File(matfile, "r") as f:
                p = f.get("data_struct/params")
                if p is None:
                    return {}
                out = {}
                for k in ("comment", "scanPVs", "n_step", "n_shot", "scanDim"):
                    if k not in p:
                        continue
                    d = p[k]
                    if d.dtype.kind == "O":
                        out[k] = ["".join(chr(c) for c in f[r][()].ravel()) for r in d[()].ravel()]
                    elif d.attrs.get("MATLAB_class", b"") == b"char":
                        out[k] = "".join(chr(c) for c in d[()].ravel())
                    else:
                        out[k] = d[()]
                return out
    except ImportError:
        pass
    import scipy.io as sio
    m = sio.loadmat(matfile, variable_names=["data_struct"], simplify_cells=True)
    return (m.get("data_struct") or {}).get("params") or {}


TIME_KEY = re.compile(r"time|date|stamp|clock", re.I)
STR_FORMATS = ("%d-%b-%Y %H:%M:%S", "%d-%b-%Y %H:%M", "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S",
               "%Y/%m/%d %H:%M:%S", "%m/%d/%Y %H:%M:%S", "%Y%m%d_%H%M%S", "%Y%m%dT%H%M%S",
               "%a %b %d %H:%M:%S %Y")


def _to_dt(v):
    """A MATLAB datestr / ISO string, a datenum (~7.4e5), a datevec [Y M D h m s] or a unix time -> datetime."""
    if isinstance(v, bytes):
        v = v.decode(errors="replace")
    if isinstance(v, str):
        t = " ".join(v.split())
        for fmt in STR_FORMATS:
            try:
                return dt.datetime.strptime(t[:len(dt.datetime(2026, 10, 17, 1, 2, 3).strftime(fmt))], fmt)
            except ValueError:
                continue
        return None
    vals = _flat(v)
    try:
        nums = [float(x) for x in vals]
    except (TypeError, ValueError):
        return None
    if len(nums) >= 6 and 2000 < nums[0] < 2100 and 1 <= nums[1] <= 12:
        y, mo, d_, h, mi, sec = nums[:6]
        return dt.datetime(int(y), int(mo), int(d_), int(h), int(mi), int(sec))
    if len(nums) == 1:
        x = nums[0]
        if 7.3e5 < x < 7.5e5:                                   # MATLAB datenum
            return dt.datetime.fromordinal(int(x)) + dt.timedelta(days=x % 1) - dt.timedelta(days=366)
        if 1.6e9 < x < 2.2e9:                                   # unix seconds
            return dt.datetime.fromtimestamp(x)
    return None


def _walk(obj, path="", depth=0):
    if depth > 3:
        return
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k in ("scalars", "images"):                       # big per-shot data: skip
                continue
            yield from _walk(v, f"{path}.{k}" if path else k, depth + 1)
    else:
        yield path, obj


def time_in_mat(matfile):
    """(datetime, 'data_struct.<field>') for the first time-like field found in the DAQ .mat, else (None, '')."""
    try:
        import h5py
        if h5py.is_hdf5(matfile):
            found = []
            with h5py.File(matfile, "r") as f:
                def visit(name, o):
                    if isinstance(o, h5py.Dataset) and TIME_KEY.search(name.split("/")[-1]) \
                            and "scalars" not in name and "images" not in name:
                        d = o[()]
                        if o.attrs.get("MATLAB_class", b"") == b"char":
                            d = "".join(chr(c) for c in d.ravel())
                        found.append((name.replace("/", "."), d))
                f.visititems(visit)
            for name, v in found:
                t = _to_dt(v)
                if t:
                    return t, name
            return None, ""
    except ImportError:
        pass
    import scipy.io as sio
    m = sio.loadmat(matfile, variable_names=["data_struct"], simplify_cells=True)
    for path, v in _walk(m.get("data_struct") or {}, "data_struct"):
        if TIME_KEY.search(path.rsplit(".", 1)[-1]):
            t = _to_dt(v)
            if t:
                return t, path
    return None, ""


def file_times(d):
    """Earliest and latest modification time of the files in a DAQ folder (local time)."""
    ts = []
    for root, _, files in os.walk(d):
        for f in files:
            try:
                ts.append(os.stat(os.path.join(root, f)).st_mtime)
            except OSError:
                pass
    if not ts:
        return None, None
    return dt.datetime.fromtimestamp(min(ts)), dt.datetime.fromtimestamp(max(ts))


def size_and_cams(d):
    total, cams = 0, []
    for root, _, files in os.walk(d):
        for f in files:
            try:
                total += os.stat(os.path.join(root, f)).st_size
            except OSError:
                pass
    img = d / "images"
    if img.is_dir():
        cams = sorted(p.name for p in img.iterdir() if p.is_dir())
    return total, cams


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--date", nargs="+", required=True, help="dates: 10/17, 2026-10-17 or 20261017")
    ap.add_argument("--expt", nargs="+", required=True, help="experiment folders, e.g. T638 TEST BEAMPHYS")
    ap.add_argument("--year", type=int, default=dt.date.today().year, help="year for dates given as MM/DD")
    ap.add_argument("--root", default=ROOT)
    ap.add_argument("--csv", default=None, help="also write the table to this CSV")
    ap.add_argument("--skip-empty", action="store_true", help="leave out DAQs with no files on S3DF")
    ap.add_argument("--times-tsv", action="store_true",
                    help="print only DAQ / date / time / duration / source, tab-separated, to paste into a sheet")
    ap.add_argument("--comment-width", type=int, default=90, help="truncate comments in the printed table")
    a = ap.parse_args()

    rows, empty = [], []
    for date in [ymd(d, a.year) for d in a.date]:
        for expt in a.expt:
            day = Path(a.root) / expt / date[:4] / date
            pat = re.compile(rf"{re.escape(expt)}_(\d+)$")
            daqs = sorted((int(m.group(1)), p) for p in day.iterdir()
                          if p.is_dir() and (m := pat.match(p.name))) if day.is_dir() else []
            if not daqs:
                empty.append(f"{expt} {date}")
            for n, d in daqs:
                mats = sorted(d.glob(f"{expt}_{n}.mat")) or sorted(d.glob("*.mat"))
                try:
                    p = params_of(str(mats[0])) if mats else {}
                    err = "" if mats else "(no .mat)"
                except ImportError:
                    p, err = {}, "(needs numpy+scipy: run from your conda env)"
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
                t_in, t_src = (None, "")
                if mats and p:
                    try:
                        t_in, t_src = time_in_mat(str(mats[0]))
                    except Exception:
                        t_in, t_src = None, ""
                f0, f1 = file_times(d)
                folder_day = dt.date(int(date[:4]), int(date[4:6]), int(date[6:]))
                if t_in:
                    tm, src = t_in, t_src
                elif f0:
                    tm, src = f0, "file time (first file written)"
                    # S3DF copies: if the file times are the next morning's copy, they are not DAQ times
                    if f0.date() > folder_day:
                        src = "file time is AFTER the DAQ date: copy time, not DAQ time"
                else:
                    tm, src = None, ""
                dur = ""
                if f0 and f1 and src.startswith("file time (first"):
                    dur = f"{(f1 - f0).total_seconds() / 60:.0f} min"
                if a.skip_empty and size == 0:
                    continue
                rows.append({"date": f"{date[4:6]}/{date[6:]}", "year": date[:4],
                             "time": tm.strftime("%H:%M:%S") if tm and "AFTER" not in src else "",
                             "duration": dur, "time_source": src,
                             "expt": expt, "daq": n, "type": kind,
                             "scan_pv": pv, "steps": steps, "shots_per_step": first_int(p.get("n_shot")),
                             "cameras": ", ".join(cams), "size": human(size),
                             "comment": text(p.get("comment")) or err or "(empty)"})

    rows.sort(key=lambda r: (r["year"], r["date"], r["daq"]))
    if a.times_tsv:
        print("DAQ\tDate\tTime\tDuration\tTime source")
        for r in rows:
            print(f"{r['daq']}\t{r['year']}-{r['date'].replace('/', '-')}\t{r['time']}\t{r['duration']}\t{r['time_source']}")
        return
    srcs = sorted({r["time_source"] for r in rows if r["time_source"]})
    cols = [("date", "date"), ("time", "time"), ("expt", "expt"), ("daq", "DAQ"), ("type", "type"), ("scan_pv", "scan PV"),
            ("steps", "steps"), ("shots_per_step", "shots"), ("cameras", "cameras"), ("size", "size"),
            ("comment", "comment")]
    cut = lambda s: s if len(s) <= a.comment_width else s[:a.comment_width - 1] + "…"   # noqa: E731
    table = [[str(r[k]) if k != "comment" else cut(r[k]) for k, _ in cols] for r in rows]
    widths = [max([len(h)] + [len(t[i]) for t in table]) for i, (_, h) in enumerate(cols)]
    line = lambda vals: "  ".join(v.ljust(w) for v, w in zip(vals, widths)).rstrip()   # noqa: E731
    print(line([h for _, h in cols]))
    print(line(["-" * w for w in widths]))
    for t in table:
        print(line(t))
    print(f"\n{len(rows)} DAQs" + (f"; no data for: {', '.join(empty)}" if empty else ""))
    if srcs:
        print("time source: " + "; ".join(srcs))

    if a.csv:
        with open(a.csv, "w", newline="") as f:
            w = csv.DictWriter(f, fieldnames=[k for k, _ in cols] + ["duration", "time_source"], extrasaction="ignore")
            w.writeheader()
            w.writerows(rows)
        print(f"wrote {os.path.abspath(a.csv)} (full comments)")


if __name__ == "__main__":
    main()
