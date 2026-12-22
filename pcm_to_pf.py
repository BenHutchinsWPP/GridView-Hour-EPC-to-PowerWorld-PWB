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
from collections.abc import Callable, Sequence
import gc
import json
from pathlib import Path
import time
from typing import Any
import traceback
import numpy as np
import pandas as pd
from Scripts import hour, hour_log, hydro, islands, parallel, prep, pw, settings, topology
from Scripts.swing import slack_buses

cur_dir = Path(__file__).parent

# At import, not under __main__: the worker processes (pretest_gens, workers > 1) re-import this module, and need the
# settings too.
run = settings.load()

# ------------------ Folders and files ------------------
seed_dir = cur_dir / 'Seed'                 # Step 01 input: the first PWB in it.
gv_dir = cur_dir / 'HourEPCs'               # The hour EPCs.
prepared_dir = cur_dir / 'Prepared'         # Step 01 output, step 02 input.
pw_fp = prepared_dir / 'Prepared.pwb'
pvqv_fp = prepared_dir / 'pvqv.csv'
dummy_bus_fp = prepared_dir / 'DummyBus.aux'
fault_fp = prepared_dir / 'fault_duty.csv'
prep_log_fp = prepared_dir / 'Prepared_Log.xlsx'
created_elements_fp = prepared_dir / 'Prepared_CreatedElements.xlsx'
prep_stamp_fp = prepared_dir / 'Prepared_Settings.json'   # What Prepared.pwb was made from (prep_stamp()).
out_dir = cur_dir / 'Output'                # Step 02 output, step 03 input.

STEPS = settings.STEPS      # ('prepare', 'scale', 'merge')

# ================== Step 01: prepare the seed ==================
# The [run] settings step 01 reads. With [prep], [topology] and [pw], the seed file and (topology mode) the EPCs, they
# are what Prepared.pwb depends on.
PREP_RUN_KEYS = ('mode', 'case_format', 'create_giant_swing', 'swing_bus', 'adjust_seed_shunts',
                 'gen_terminal_voltage_control', 'compute_pvqv')

# Raise it when a code change makes step 01 write another Prepared.pwb from the same inputs, so that old ones are redone.
PREP_VERSION = 2

def prep_stamp() -> dict:
    """What step 01 would make Prepared.pwb from now, as plain JSON values."""
    stamp: dict[str, Any] = {k: run[k] for k in PREP_RUN_KEYS}
    stamp['prep_version'] = PREP_VERSION
    for section in ('prep', 'topology', 'pw'):
        module = settings.MODULES[section]
        stamp[section] = {k: getattr(module, k.upper()) for k in sorted(settings.SETTINGS[section])}
    file_stamp = lambda fp: [fp.name, fp.stat().st_size, fp.stat().st_mtime_ns]
    seed = sorted(seed_dir.glob('*.pwb'))
    stamp['seed'] = file_stamp(seed[0]) if seed else None
    if run['mode'] == 'topology':       # The topology and the XN loads come from the EPCs.
        stamp['epcs'] = [file_stamp(fp) for fp in sorted(gv_dir.glob('*.epc'))]
    return json.loads(json.dumps(stamp, default=sorted))       # Sets as sorted lists, tuples as lists.

def _epc_changes(old: list, new: list) -> str:
    """The names of the EPCs added, removed or replaced between two stamps (an older stamp holds names only)."""
    names = sorted({e if isinstance(e, str) else e[0] for e in [*old, *new] if e not in old or e not in new})
    return f'epcs: {len(names)} added, removed or replaced, or recorded by name only: ' + ', '.join(names[:5]) + (' ...' if len(names) > 5 else '')

def prepared_changes() -> list[str]:
    """Why Prepared.pwb doesn't match settings.toml and its inputs now; [] if it does, or if there is none."""
    if not pw_fp.exists():
        return []
    try:
        old = json.loads(prep_stamp_fp.read_text(encoding='utf-8'))
    except FileNotFoundError:
        return [f'no {prep_stamp_fp.name} records what it was made from']
    except ValueError:
        return [f'{prep_stamp_fp.name} is unreadable']
    new = prep_stamp()
    return [_epc_changes(old.get(k) or [], new.get(k) or []) if k == 'epcs' else f'{k}: {old.get(k)!r} -> {new.get(k)!r}'
            for k in sorted(set(old) | set(new)) if old.get(k) != new.get(k)]

def prepare_if_needed() -> None:
    """Step 01, unless Prepared.pwb was made from the same settings and inputs."""
    changes = prepared_changes()
    if pw_fp.exists() and not changes:
        print(f'Skipping step 01: {pw_fp.name} matches settings.toml and the seed. Delete it to re-prepare anyway.')
        return
    if changes:
        print(f'Redoing step 01: {pw_fp.name} was made from other settings or inputs: ' + '; '.join(changes))
        done = sorted(out_dir.glob('*.pwb'))
        if done:
            print(f'WARNING: {len(done)} hours in {out_dir} were scaled from the old {pw_fp.name}, and step 02 skips '
                  'them: delete them to rescale.')
    prepare()

def write_prep_excel(fp: Path, sheets: dict[str, pd.DataFrame]) -> None:
    """Step 01's side logs: a workbook left open in Excel only costs a warning, never the run."""
    try:
        pw.write_excel(fp, sheets)
    except Exception as e:
        print(f'WARNING: could not write {fp.name} (open in Excel?): {e!r}. Carrying on without it.')

def prepare() -> None:
    stamp = prep_stamp()        # Before it runs: a seed changed meanwhile shows up as stale next time.
    topo_mode = run['mode'] == 'topology'
    # First PowerWorld PWB. Topology mode: also the first GridView EPC (alphabetically), and all of them for XN loads.
    seed_fps = sorted(seed_dir.glob('*.pwb'))
    if len(seed_fps) == 0:
        raise SystemExit(f'No PowerWorld PWB found in {str(seed_dir)}')
    seed_fp = seed_fps[0]
    print(f'PW Input: {str(seed_fp)}')
    gv_fps = sorted(gv_dir.glob('*.epc'))
    if topo_mode:
        if len(gv_fps) == 0:
            raise SystemExit(f'No GridView EPC found in {str(gv_dir)}')
        print(f'GV Input: {str(gv_fps[0])}')

    SimAuto = pw.connect()
    # Only now that it can start (inputs found, PowerWorld connected): nothing stale is left behind if it fails from here.
    for old_fp in (pw_fp, prep_stamp_fp, pvqv_fp):
        old_fp.unlink(missing_ok=True)
    log = {}
    step = iter(range(1, 100))

    def save(step_name: str) -> Path:
        fp = prepared_dir / f'{next(step):02d}_{step_name}.pwb'
        pw.save_case(SimAuto, fp, run['case_format'])
        return fp

    def try_step(step_name: str, fn: Callable[[], Any], required: bool = False) -> Any:
        """Runs fn; rolls it back if the case no longer solves. required: stop instead of going on without it."""
        with pw.trial(SimAuto) as t:
            result = fn()
        if not t.ok:
            print(f'WARNING: Did not solve after {step_name} !!! Rolled back.')
            if required:
                raise SystemExit(f'The case did not solve after {step_name}, so it was rolled back. Fix that, or set create_giant_swing = false.')
        return result

    pw.open_case(SimAuto, seed_fp)
    if not pw.solve(SimAuto):
        raise SystemExit(f'The seed case does not solve: {seed_fp}')

    if topo_mode:
        print('create_dummy_bus_aux')
        topology.create_dummy_bus_aux(SimAuto, dummy_bus_fp)

        print('create_missing_elements')
        topology.open_gv_case(SimAuto, gv_fps[0], dummy_bus_fp)
        gv_case_dict = topology.get_case_data(SimAuto)
        pw.open_case(SimAuto, seed_fp)
        pw_case_dict = topology.get_case_data(SimAuto)
        missing_dict = topology.create_missing_elements(SimAuto, gv_case_dict, pw_case_dict)
        write_prep_excel(created_elements_fp, missing_dict)
        # Every later step keeps only what solves, so from here an unsolved case would fail each of their trials.
        if not pw.solve(SimAuto):
            raise SystemExit("The seed case does not solve once GridView's missing elements are created (Open): see "
                             f'{created_elements_fp.name}.')
        save('create_missing_elements')

        print('fix_transformer_taps')
        log['bad_transformer_tap'] = topology.fix_transformer_taps(SimAuto)
        save('fix_transformer_taps')

        print('set_created_line_shunts')
        log['line_shunt_failed'] = topology.set_created_line_shunts(SimAuto, missing_dict['LineShunt'])

        print('set_branch_statuses')
        pw_case_dict = topology.get_case_data(SimAuto)
        [log['branch_st_targets'], log['branch_st_change_failed']] = topology.set_branch_statuses(
            SimAuto, gv_case_dict, pw_case_dict, created=missing_dict['Branch']['ObjectID'])
        save('set_branch_statuses')

    if run['adjust_seed_shunts']:
        print('adjust_shunts')
        prep.adjust_shunts(SimAuto)
        save('adjust_shunts')

    if run['gen_terminal_voltage_control']:
        print('GenTerminalVoltageControl')
        try_step('GenTerminalVoltageControl.aux', lambda: pw.run(SimAuto, f'LoadAux("{cur_dir / "Scripts" / "GenTerminalVoltageControl.aux"}",YES);'))
        save('GenTerminalVoltageControl')

    prep.disable_area_agc(SimAuto)
    if not pw.solve(SimAuto):
        raise SystemExit('The case does not solve with Area AGC off. Fix that before step 02.')

    print('convert_loads_to_constant_power')
    log.update(prep.convert_loads_to_constant_power(SimAuto))
    save('convert_loads')

    if run['compute_pvqv']:
        print('get_pvqv')
        prep.get_pvqv(SimAuto).to_csv(pvqv_fp, index=False)

    if run['create_giant_swing']:
        swing_bus = run['swing_bus']
        main = islands.main_island_buses(SimAuto)       # create_giant_swing() takes every other bus's Slack away.
        if swing_bus == 'max_fault_duty':
            print('get_fault_duty')
            fault_df = prep.get_fault_duty(SimAuto)
            fault_df.to_csv(fault_fp, index=False)
            fault_df = fault_df[fault_df['BusNumber'].isin(main)]
            swing_bus = prep.max_fault_duty_bus(fault_df) if len(fault_df) else None
        elif swing_bus == 'slack':
            swing_bus = next((b for b in slack_buses(SimAuto) if b in main), None)
        if swing_bus not in main:
            raise SystemExit(f'The giant swing needs a bus in the main island (IslandNumber {islands.MAIN_ISLAND}): '
                             + (f'swing_bus = "{run["swing_bus"]}" finds none there.' if swing_bus is None else f'bus {swing_bus} is not in it, or not in the case.')
                             + ' Set swing_bus to a bus number there.')
        print(f'create_giant_swing on bus {swing_bus}')
        log['swing'] = try_step('create_giant_swing()', lambda: prep.create_giant_swing(SimAuto, swing_bus), required=True)
    fp = save('create_giant_swing' if run['create_giant_swing'] else 'disable_area_agc')

    if topo_mode:
        print('create_distgen_XN_loads')
        gv_load_df = topology.get_gv_loads(SimAuto, gv_fps, dummy_bus_fp)
        pw.open_case(SimAuto, fp)
        log['distgen_loads'] = try_step('create_distgen_XN_loads()', lambda: topology.create_distgen_XN_loads(SimAuto, gv_load_df))

    pw.save_case(SimAuto, pw_fp, run['case_format'])
    prep_stamp_fp.write_text(json.dumps(stamp, indent=2), encoding='utf-8')

    print('Writing log.')
    if log:
        write_prep_excel(prep_log_fp, log)

    SimAuto.CloseCase()

# ================== Step 02: scale to each hour ==================
def hour_settings() -> hour.HourSettings:
    """From this run's settings and paths, read when called."""
    return hour.HourSettings(mode=run['mode'], case_format=run['case_format'], pretest_gens=run['pretest_gens'], use_pvqv=run['use_pvqv'],
                             balance_swing=run['balance_swing'], pw_fp=pw_fp, pvqv_fp=pvqv_fp, dummy_bus_fp=dummy_bus_fp)

def check_inputs() -> None:
    """Stops with a clear message if step 01 didn't leave what this run's settings need."""
    if not pw_fp.exists():
        raise SystemExit(f'Step 02 needs {pw_fp}: run step 01 (prepare) first.')
    changes = prepared_changes()
    if changes and prep_stamp_fp.exists():
        raise SystemExit(f'{pw_fp.name} was made from other settings or inputs than now: ' + '; '.join(changes)
                         + '. Run step 01 (prepare): it redoes it.')
    if changes:     # Made before the record existed: it may be fine.
        print(f'WARNING: {changes[0]}: if settings.toml or the seed changed since it was made, run step 01 (prepare).')
    if run['use_pvqv'] and not (run['compute_pvqv'] and pvqv_fp.exists()):     # Without compute_pvqv, a file there is an old seed's.
        raise SystemExit(f'use_pvqv needs {pvqv_fp}: run step 01 with compute_pvqv = true.')
    if run['mode'] == 'topology' and not dummy_bus_fp.exists():
        raise SystemExit(f'Topology mode needs {dummy_bus_fp}: run step 01 in topology mode.')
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
        return parallel.scale_hours(todo, workers, hour_settings(), out_dir)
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
            sheets = pd.read_excel(file, sheet_name=None)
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
        prepare_if_needed()
    if 'scale' in steps:
        print(f'=== Step 02: scale ({workers} at a time) ===')
        scale_hours(workers)
    if 'merge' in steps:
        print('=== Step 03: merge ===')
        merge(out_dir)
    print('done')

if __name__ == '__main__':
    main()
