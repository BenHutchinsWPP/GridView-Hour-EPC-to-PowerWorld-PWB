"""
The whole run, settings in settings.toml:
  step 01, prepare: the seed PWB (./Seed/) -> ./Prepared/Prepared.pwb. Skipped while Prepared.pwb was made from the
           same settings and seed (Prepared_Settings.json): change the mode, say, and it is redone.
  step 02, scale: Prepared.pwb to each GridView hour EPC in ./HourEPCs/ -> ./Output/<hour>.pwb and <hour>_Log.xlsx.
           [run] workers = N scales N hours at once, each in its own PowerWorld instance (console: Output/<hour>_Console.txt).
  step 03, merge: every Output/<hour>_Log.xlsx -> '03 Merge Reports.xlsx'.
With no arguments it runs the [run] steps (all three by default). `python pcm_to_pf.py scale merge` runs those steps
only. Parallel scaling is set in settings.toml only: [run] workers.
mode = "area": per-area load and per-area & GenType generation (Scripts/area.py).
mode = "topology": step 01 also makes the seed match the GridView topology (needs the EPCs); step 02 sets every gen &
load to its own EPC value (topology.build_targets()).
"""
import argparse
from collections.abc import Sequence
import gc
import os
from pathlib import Path
import time
import traceback
import numpy as np
import pandas as pd
from Scripts import hour, hour_log, hydro, parallel, pw, seed, settings

cur_dir = Path(__file__).parent

# At import, not under __main__: the worker processes (pretest_gens, workers > 1) re-import this module, and need the
# settings too. SETTINGS_ENV points the hours' processes at the copy scale_hours() made, so editing settings.toml meanwhile
# doesn't change them.
SETTINGS_ENV = 'PCM_TO_PF_SETTINGS'
settings_fp = Path(os.environ.get(SETTINGS_ENV, settings.DEFAULT_FP))
settings_text = settings_fp.read_text(encoding='utf-8')
run = settings.load(settings_fp)

# ------------------ Folders ------------------
seed_dir = cur_dir / 'Seed'                 # Step 01 input: the first PWB in it.
gv_dir = cur_dir / 'HourEPCs'               # The hour EPCs.
prepared_dir = cur_dir / 'Prepared'         # Step 01 output, step 02 input.
out_dir = cur_dir / 'Output'                # Step 02 output, step 03 input.

STEPS = settings.STEPS      # ('prepare', 'scale', 'merge')

def seed_settings() -> seed.SeedSettings:
    """From this run's settings and folders, read when called."""
    return seed.SeedSettings(**{k: run[k] for k in seed.RUN_KEYS}, seed_dir=seed_dir, gv_dir=gv_dir, prepared_dir=prepared_dir)

# ================== Step 02: scale to each hour ==================
def hour_settings() -> hour.HourSettings:
    """From this run's settings and paths, read when called."""
    s = seed_settings()
    return hour.HourSettings(mode=run['mode'], case_format=run['case_format'], pretest_gens=run['pretest_gens'], use_pvqv=run['use_pvqv'],
                             balance_swing=run['balance_swing'], pw_fp=s.pw_fp, pvqv_fp=s.pvqv_fp, dummy_bus_fp=s.dummy_bus_fp)

def check_inputs() -> None:
    """Stops with a clear message if step 01 didn't leave what this run's settings need."""
    s = seed_settings()
    if not s.pw_fp.exists():
        raise SystemExit(f'Step 02 needs {s.pw_fp}: run step 01 (prepare) first.')
    changes = seed.prepared_changes(s)
    if changes and s.stamp_fp.exists():
        raise SystemExit(f'{s.pw_fp.name} was made from other settings or inputs than now: ' + '; '.join(changes)
                         + '. Run step 01 (prepare): it redoes it.')
    if changes:     # Made before the record existed: it may be fine.
        print(f'WARNING: {changes[0]}: if settings.toml or the seed changed since it was made, run step 01 (prepare).')
    if run['use_pvqv'] and not (run['compute_pvqv'] and s.pvqv_fp.exists()):     # Without compute_pvqv, a file there is an old seed's.
        raise SystemExit(f'use_pvqv needs {s.pvqv_fp}: run step 01 with compute_pvqv = true.')
    if run['mode'] == 'topology' and not s.dummy_bus_fp.exists():
        raise SystemExit(f'Topology mode needs {s.dummy_bus_fp}: run step 01 in topology mode.')
    if run['mode'] == 'topology' and hydro.MODE != 'off':
        print(f'WARNING: [hydro] mode = "{hydro.MODE}" is for area mode only: topology mode ignores it.')
    if run['mode'] == 'area' and hydro.MODE != 'off':     # Read once here so a bad file stops the run before any hour.
        if not hydro.file_path().exists():
            raise SystemExit(f'[hydro] mode = "{hydro.MODE}" needs its priority file {hydro.file_path()}.')
        try:
            hydro.read_priority()
        except ValueError as e:
            raise SystemExit(f'[hydro] priority file: {e}')

def hours_to_scale() -> list[tuple[Path, Path]]:
    """(EPC, output PWB) for every hour EPC without an output PWB yet."""
    todo = []
    for gv_fp in sorted(gv_dir.glob('*.epc')):
        out_fp = out_dir / (gv_fp.stem + '.pwb')
        if out_fp.exists():
            print(f'Skipping {gv_fp.name}: {out_fp.name} already exists. Delete it to re-run.')
        else:
            todo.append((gv_fp, out_fp))
    return todo

RECONNECT_WAITS = (5, 15, 30)       # Seconds between the tries of reconnect().

def reconnect() -> pw.SimAutoApi:
    """A new PowerWorld after a failed hour, whose own may have died. Retries: the old one's seat may take a while to free."""
    gc.collect()        # Lets go of the old one first.
    for wait in RECONNECT_WAITS:
        try:
            return pw.connect()
        except Exception as e:
            print(f'Could not start PowerWorld: {e!r}. Trying again in {wait} s.')
            time.sleep(wait)
    return pw.connect()

def scale_hours(workers: int = 1) -> None:
    check_inputs()
    todo = hours_to_scale()
    if not todo:
        print('No hours to scale.')
        return
    out_dir.mkdir(exist_ok=True)
    # Before any hour connects or starts: an earlier run's log must not stand in for an hour which fails before its plan is written.
    for gv_fp, _ in todo:
        log_fp = out_dir / (gv_fp.stem + '_Log.xlsx')
        try:
            log_fp.unlink(missing_ok=True)
        except OSError as e:
            print(f'WARNING: could not delete the old {log_fp.name} (open in Excel?): {e!r}. If this hour fails, step 03 still merges it.')
    workers = min(workers, len(todo))
    if workers > 1:
        used_fp = out_dir / 'Settings_Used.toml'
        used_fp.write_text(settings_text, encoding='utf-8')
        os.environ[SETTINGS_ENV] = str(used_fp.resolve())
        try:
            return parallel.scale_hours(todo, workers, hour_settings(), out_dir)
        finally:
            del os.environ[SETTINGS_ENV]
    SimAuto: pw.SimAutoApi | None = pw.connect()
    for n, (gv_fp, out_fp) in enumerate(todo, 1):
        print(f'=== {gv_fp.name} ({n} of {len(todo)}) ===')
        # Keep going with the remaining hours if one fails.
        try:
            if SimAuto is None:
                SimAuto = reconnect()
            hour.scale_hour(SimAuto, gv_fp, out_fp, hour_settings())
        except Exception:
            print(f'FAILED: {gv_fp.name}')
            traceback.print_exc()
            SimAuto = None          # PowerWorld may have died with it: a new one for the next hour.

# ================== Step 03: merge the hour logs ==================
EXCEL_MAX_ROWS = 1_048_576
MERGED_SHEETS = ['areas', 'exceptions', 'runs', 'shortfall', 'hydro', 'epc_only']   # Fixed sheet names written by step 02 (topology mode: no areas, shortfall, hydro; area mode: no epc_only).
def merge(out_dir: Path = out_dir) -> Path:
    """
    Merges every <hour>_Log.xlsx in out_dir. Returns the workbook path ('03 Merge Reports.xlsx', beside out_dir).
    Sheets: `hours` (one row per hour, and per EPC in gv_dir with no log: Status 'no log'; Status 'incomplete' = no `main` run in its log: the hour's areas rows are still
    merged, but show the plan; 'unreadable log' = a damaged file; 'check' = scaled, but a later run failed or stopped, so the swing may be off its goal),
    then each of MERGED_SHEETS with an Hour column first. A merged sheet over Excel's row limit is written as a CSV
    beside the workbook instead, and printed.
    """
    files = sorted(f for f in Path(out_dir).glob('*_Log.xlsx') if not f.name.startswith('~$'))  # Not Excel's lock files.
    hours_with_log = {f.name[:-len('_Log.xlsx')] for f in files}
    no_log = sorted(fp.stem for fp in gv_dir.glob('*.epc') if fp.stem not in hours_with_log)   # Failed early, or not run yet.
    if not files and not no_log:
        raise SystemExit(f'No *_Log.xlsx files found in {out_dir}, and no EPCs in {gv_dir}')
    target_fp = Path(out_dir).parent / '03 Merge Reports.xlsx'

    frames: dict[str, list[pd.DataFrame]] = {name: [] for name in MERGED_SHEETS}
    hour_rows = []
    for file in files:
        hour = file.stem[:-len('_Log')]
        try:
            # As stored: pandas would otherwise read ID '01' as 1 and 'NA' as blank.
            sheets = {name: df.infer_objects() for name, df in
                      pd.read_excel(file, sheet_name=None, dtype=object, keep_default_na=False, na_values=['']).items()}
            row = hour_log.hour_row(hour, sheets)
        except Exception as e:      # One damaged log mustn't cost the other hours.
            print(f'WARNING: could not read {file.name}: {e!r}. Merging without it.')
            hour_rows.append({**dict.fromkeys(hour_log.HOUR_COLUMNS, np.nan), 'Hour': hour, 'Status': 'unreadable log'})
            continue
        hour_rows.append(row)
        for name in MERGED_SHEETS:
            df = sheets.get(name)
            if df is None or df.empty:
                continue
            df.insert(0, 'Hour', hour)
            frames[name].append(df)

    hour_rows += [{**dict.fromkeys(hour_log.HOUR_COLUMNS, np.nan), 'Hour': hour, 'Status': 'no log'} for hour in no_log]
    hour_rows.sort(key=lambda row: row['Hour'])
    out: dict[str, pd.DataFrame] = {'hours': pd.DataFrame(hour_rows, columns=hour_log.HOUR_COLUMNS)}
    for name in MERGED_SHEETS:
        if not frames[name]:
            out[name] = pd.DataFrame(columns=['Hour'])
            continue
        merged = pd.concat(frames[name], ignore_index=True)
        if len(merged) + 1 > EXCEL_MAX_ROWS:
            csv_fp = Path(out_dir).parent / f'03 Merge {name}.csv'
            merged.to_csv(csv_fp, index=False)
            print(f"'{name}' has {len(merged)} rows, over Excel's limit. Written to '{csv_fp}' instead.")
        else:
            out[name] = merged
    pw.write_excel(target_fp, out)
    print(f"Concatenation complete. Data saved to '{target_fp}'.")
    return target_fp

# ================== The run ==================
def main(argv: Sequence[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description=(__doc__ or '').strip().splitlines()[0])
    parser.add_argument('steps', nargs='*', metavar='STEP',
                        help=f'Steps to run, from {", ".join(STEPS)}. Default: [run] steps in settings.toml.')
    args = parser.parse_args(argv)
    steps = args.steps or run['steps']
    if set(steps) - set(STEPS):
        parser.error(f'unknown steps {sorted(set(steps) - set(STEPS))}: choose from {", ".join(STEPS)}')
    workers = run['workers']
    print(f'Mode: {run["mode"]}; steps: {", ".join(s for s in STEPS if s in steps)}')

    if 'prepare' in steps:
        print('=== Step 01: prepare ===')
        seed.prepare_if_needed(seed_settings(), out_dir)
    if 'scale' in steps:
        print(f'=== Step 02: scale ({workers} at a time) ===')
        scale_hours(workers)
    if 'merge' in steps:
        print('=== Step 03: merge ===')
        merge(out_dir)
    print('done')

if __name__ == '__main__':
    main()
