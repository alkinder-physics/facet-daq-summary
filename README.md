# facet-daq-summary

Summaries of FACET-II DAQs saved on S3DF: one table of DAQs for a few days, or a shift-by-shift
spreadsheet (and optional slide deck) for a whole experiment over a date range.

Each DAQ's type (scan or dummy), scan PV, steps, shots, cameras, size and elog comment are read
straight from its `.mat` file and folder. The DAQs are then grouped into shifts and blocks.

| Script | What it makes |
|---|---|
| `shift_summary.py` | `.xlsx` with an overview tab and one tab per shift (day banners, numbered blocks with time ranges and descriptions, one row per DAQ, aborted DAQ numbers at the bottom); optional `.pptx`; a notes CSV for your own block titles |
| `daq_table.py` | a plain table of every DAQ on the given dates, printed or saved as CSV |

## Setup

Run on an S3DF data-transfer node (`ssh sdfdtn001`) or an OnDemand terminal. The login nodes
can't reliably see the data.

```bash
git clone https://github.com/alkinder-physics/facet-daq-summary.git
cd facet-daq-summary
python3 -m pip install --user -r requirements.txt     # or into your own conda env
```

## shift_summary.py

```bash
python shift_summary.py --expt T638                                  # last 30 days of T638
python shift_summary.py --expt T638 --start 2026-10-29 --end 2026-11-05
python shift_summary.py --expt E338 --also TEST BEAMPHYS \
       --start 2025-09-01 --end 2026-06-30 --pptx E338.pptx          # include TEST/BEAMPHYS DAQs on E338 days
python shift_summary.py --list-expts --start 2026-10-01              # which experiments have data in a range
```

| Option | Meaning |
|---|---|
| `--expt` | experiment folder (required) |
| `--also` | other experiment folders to include on the same days, e.g. `TEST BEAMPHYS` |
| `--start`, `--end` | date range (default: the 30 days up to today) |
| `--out` | output `.xlsx` (default `<EXPT>_shift_summary_<start>-<end>.xlsx`) |
| `--pptx` | also write a slide deck |
| `--notes` | your notes CSV (see below) |
| `--block-gap` | minutes without a DAQ that start a new block (default 20) |
| `--split-days` | make every date its own shift (by default an owl shift past midnight stays one shift) |
| `--pv-labels` | CSV of extra `regex,label` names for scan PVs (see `pv_labels.example.csv`) |
| `--cache` | cache file (see below) |

Upload the `.xlsx` or `.pptx` to Google Drive and it opens as a Google Sheet or Google Slides.

### Your own block titles and descriptions

The first run also writes `<out>_notes.csv`, which lists every DAQ with its automatic block title.
Edit the `block_title`, `block_description` and `what` columns, put anything in `skip` to drop a
DAQ, then rerun with `--notes <that file>`. A DAQ with a `block_title` always starts a new block.

### Cache

Reading every `.mat` over a long range is slow, so each DAQ is cached and only new or changed DAQ
folders are read again. The cache is at `~/.cache/facet_daq_summary/cache.json` unless you set
`--cache` or `FACET_DAQ_CACHE`.

A group can share one cache, so a DAQ read by one person is instant for everyone else:

```bash
export FACET_DAQ_CACHE=/sdf/group/facet/<shared folder>/daq_summary_cache.json   # in ~/.bashrc
```

Writes merge with what is already there and use a temp file plus rename, so two people running
at once don't corrupt the cache. The file is kept group-writable.

## daq_table.py

```bash
python daq_table.py --date 10/17 10/18 --expt TEST BEAMPHYS T638
python daq_table.py --date 2026-10-29 --expt T638 --csv daqs.csv
python daq_table.py --date 10/17 --expt T638 --times-tsv --skip-empty     # DAQ / date / time, to paste into a sheet
```

## Times

Each DAQ's time comes from the first time field found in its `.mat` (normally
`data_struct.save_info.local_time`). If there is none, the file's modification time is used and
shown in grey italics. File times later than the DAQ's folder date are S3DF copy times, so they
are left blank.

## Other data locations

Both scripts read `/sdf/data/ad/fs/transition/nfs/slac/g/facet/matlab/data_prod/nas-li20-pm00`
by default, laid out as `<EXPT>/<YYYY>/<YYYYMMDD>/<EXPT>_<n>/`. Use `--root` or `FACET_DAQ_ROOT`
for another copy with the same layout.
