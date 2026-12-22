"""
Step 01: makes Prepared.pwb, which every hour is scaled from, out of the seed PWB (prepare()), and tells whether the one there
still matches the settings and inputs (prepared_changes()). Its steps are in prep.py (both modes) and topology.py.
"""
from collections.abc import Callable
from dataclasses import dataclass, fields
import json
from pathlib import Path
from typing import Any
import pandas as pd
from . import islands, prep, pw, settings, topology
from .swing import slack_buses

@dataclass(frozen=True)
class SeedSettings:
    """What step 01 needs beyond the modules' own settings: [run] settings by their own names, and the folders."""
    mode: str               # 'area' or 'topology'
    case_format: str
    create_giant_swing: bool
    swing_bus: str | int    # 'slack', 'max_fault_duty', or a bus number
    adjust_seed_shunts: bool
    gen_terminal_voltage_control: bool
    compute_pvqv: bool
    seed_dir: Path          # The first PWB in it is the seed.
    gv_dir: Path            # The hour EPCs. Topology mode only.
    prepared_dir: Path      # Everything step 01 writes.

    # What step 02 reads.
    @property
    def pw_fp(self) -> Path:
        return self.prepared_dir / 'Prepared.pwb'
    @property
    def pvqv_fp(self) -> Path:
        return self.prepared_dir / 'pvqv.csv'
    @property
    def dummy_bus_fp(self) -> Path:
        return self.prepared_dir / 'DummyBus.aux'
    @property
    def stamp_fp(self) -> Path:
        """What Prepared.pwb was made from (prep_stamp())."""
        return self.prepared_dir / 'Prepared_Settings.json'

# The [run] settings step 01 reads. With [prep], [topology] and [pw], the seed file and (topology mode) the EPCs, they
# are what Prepared.pwb depends on.
RUN_KEYS = [f.name for f in fields(SeedSettings) if f.name in settings.RUN_DEFAULTS]

# Raise it when a code change makes step 01 write another Prepared.pwb from the same inputs, so that old ones are redone.
PREP_VERSION = 2

def prep_stamp(s: SeedSettings) -> dict:
    """What step 01 would make Prepared.pwb from now, as plain JSON values."""
    stamp: dict[str, Any] = {k: getattr(s, k) for k in RUN_KEYS}
    stamp['prep_version'] = PREP_VERSION
    for section in ('prep', 'topology', 'pw'):
        module = settings.MODULES[section]
        stamp[section] = {k: getattr(module, k.upper()) for k in sorted(settings.SETTINGS[section])}
    file_stamp = lambda fp: [fp.name, fp.stat().st_size, fp.stat().st_mtime_ns]
    seed = sorted(s.seed_dir.glob('*.pwb'))
    stamp['seed'] = file_stamp(seed[0]) if seed else None
    if s.mode == 'topology':       # The topology and the XN loads come from the EPCs.
        stamp['epcs'] = [file_stamp(fp) for fp in sorted(s.gv_dir.glob('*.epc'))]
    return json.loads(json.dumps(stamp, default=sorted))       # Sets as sorted lists, tuples as lists.

def _epc_changes(old: list, new: list) -> str:
    """The names of the EPCs added, removed or replaced between two stamps (an older stamp holds names only)."""
    names = sorted({e if isinstance(e, str) else e[0] for e in [*old, *new] if e not in old or e not in new})
    return f'epcs: {len(names)} added, removed or replaced, or recorded by name only: ' + ', '.join(names[:5]) + (' ...' if len(names) > 5 else '')

def prepared_changes(s: SeedSettings) -> list[str]:
    """Why Prepared.pwb doesn't match settings.toml and its inputs now; [] if it does, or if there is none."""
    if not s.pw_fp.exists():
        return []
    try:
        old = json.loads(s.stamp_fp.read_text(encoding='utf-8'))
    except FileNotFoundError:
        return [f'no {s.stamp_fp.name} records what it was made from']
    except ValueError:
        return [f'{s.stamp_fp.name} is unreadable']
    new = prep_stamp(s)
    return [_epc_changes(old.get(k) or [], new.get(k) or []) if k == 'epcs' else f'{k}: {old.get(k)!r} -> {new.get(k)!r}'
            for k in sorted(set(old) | set(new)) if old.get(k) != new.get(k)]

def prepare_if_needed(s: SeedSettings, out_dir: Path) -> None:
    """Step 01, unless Prepared.pwb was made from the same settings and inputs. out_dir: the scaled hours, for a warning."""
    changes = prepared_changes(s)
    if s.pw_fp.exists() and not changes:
        print(f'Skipping step 01: {s.pw_fp.name} matches settings.toml and the seed. Delete it to re-prepare anyway.')
        return
    if changes:
        print(f'Redoing step 01: {s.pw_fp.name} was made from other settings or inputs: ' + '; '.join(changes))
        done = sorted(out_dir.glob('*.pwb'))
        if done:
            print(f'WARNING: {len(done)} hours in {out_dir} were scaled from the old {s.pw_fp.name}, and step 02 skips '
                  'them: delete them to rescale.')
    prepare(s)

def write_prep_excel(fp: Path, sheets: dict[str, pd.DataFrame]) -> None:
    """Step 01's side logs: a workbook left open in Excel only costs a warning, never the run."""
    try:
        pw.write_excel(fp, sheets)
    except Exception as e:
        print(f'WARNING: could not write {fp.name} (open in Excel?): {e!r}. Carrying on without it.')

def prepare(s: SeedSettings) -> None:
    stamp = prep_stamp(s)       # Before it runs: a seed changed meanwhile shows up as stale next time.
    topo_mode = s.mode == 'topology'
    # First PowerWorld PWB. Topology mode: also the first GridView EPC (alphabetically), and all of them for XN loads.
    seed_fps = sorted(s.seed_dir.glob('*.pwb'))
    if len(seed_fps) == 0:
        raise SystemExit(f'No PowerWorld PWB found in {str(s.seed_dir)}')
    seed_fp = seed_fps[0]
    print(f'PW Input: {str(seed_fp)}')
    gv_fps = sorted(s.gv_dir.glob('*.epc'))
    if topo_mode:
        if len(gv_fps) == 0:
            raise SystemExit(f'No GridView EPC found in {str(s.gv_dir)}')
        print(f'GV Input: {str(gv_fps[0])}')

    SimAuto = pw.connect()
    # Only now that it can start (inputs found, PowerWorld connected): nothing stale is left behind if it fails from here.
    for old_fp in (s.pw_fp, s.stamp_fp, s.pvqv_fp):
        old_fp.unlink(missing_ok=True)
    log = {}
    step = iter(range(1, 100))

    def save(step_name: str) -> Path:
        fp = s.prepared_dir / f'{next(step):02d}_{step_name}.pwb'
        pw.save_case(SimAuto, fp, s.case_format)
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
        topology.create_dummy_bus_aux(SimAuto, s.dummy_bus_fp)

        print('create_missing_elements')
        topology.open_gv_case(SimAuto, gv_fps[0], s.dummy_bus_fp)
        gv_case_dict = topology.get_case_data(SimAuto)
        pw.open_case(SimAuto, seed_fp)
        pw_case_dict = topology.get_case_data(SimAuto)
        missing_dict = topology.create_missing_elements(SimAuto, gv_case_dict, pw_case_dict)
        created_elements_fp = s.prepared_dir / 'Prepared_CreatedElements.xlsx'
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

    if s.adjust_seed_shunts:
        print('adjust_shunts')
        prep.adjust_shunts(SimAuto)
        save('adjust_shunts')

    if s.gen_terminal_voltage_control:
        print('GenTerminalVoltageControl')
        try_step('GenTerminalVoltageControl.aux', lambda: pw.run(SimAuto, f'LoadAux("{Path(__file__).with_name("GenTerminalVoltageControl.aux")}",YES);'))
        save('GenTerminalVoltageControl')

    prep.disable_area_agc(SimAuto)
    if not pw.solve(SimAuto):
        raise SystemExit('The case does not solve with Area AGC off. Fix that before step 02.')

    print('convert_loads_to_constant_power')
    log.update(prep.convert_loads_to_constant_power(SimAuto))
    save('convert_loads')

    if s.compute_pvqv:
        print('get_pvqv')
        prep.get_pvqv(SimAuto).to_csv(s.pvqv_fp, index=False)

    if s.create_giant_swing:
        swing_bus = s.swing_bus
        main = islands.main_island_buses(SimAuto)       # create_giant_swing() takes every other bus's Slack away.
        if swing_bus == 'max_fault_duty':
            print('get_fault_duty')
            fault_df = prep.get_fault_duty(SimAuto)
            fault_df.to_csv(s.prepared_dir / 'fault_duty.csv', index=False)
            fault_df = fault_df[fault_df['BusNumber'].isin(main)]
            swing_bus = prep.max_fault_duty_bus(fault_df) if len(fault_df) else None
        elif swing_bus == 'slack':
            swing_bus = next((b for b in slack_buses(SimAuto) if b in main), None)
        if swing_bus not in main:
            raise SystemExit(f'The giant swing needs a bus in the main island (IslandNumber {islands.MAIN_ISLAND}): '
                             + (f'swing_bus = "{s.swing_bus}" finds none there.' if swing_bus is None else f'bus {swing_bus} is not in it, or not in the case.')
                             + ' Set swing_bus to a bus number there.')
        print(f'create_giant_swing on bus {swing_bus}')
        log['swing'] = try_step('create_giant_swing()', lambda: prep.create_giant_swing(SimAuto, swing_bus), required=True)
    fp = save('create_giant_swing' if s.create_giant_swing else 'disable_area_agc')

    if topo_mode:
        print('create_distgen_XN_loads')
        gv_load_df = topology.get_gv_loads(SimAuto, gv_fps, s.dummy_bus_fp)
        pw.open_case(SimAuto, fp)
        log['distgen_loads'] = try_step('create_distgen_XN_loads()', lambda: topology.create_distgen_XN_loads(SimAuto, gv_load_df))

    pw.save_case(SimAuto, s.pw_fp, s.case_format)
    s.stamp_fp.write_text(json.dumps(stamp, indent=2), encoding='utf-8')

    print('Writing log.')
    if log:
        write_prep_excel(s.prepared_dir / 'Prepared_Log.xlsx', log)

    SimAuto.CloseCase()
