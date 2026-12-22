"""Step 02 for one hour: plan, scale, correct, save, log. Never loses the hour over its log, make-up, dist gen or balance."""
from collections.abc import Callable, Collection, Sequence
from dataclasses import dataclass
from pathlib import Path
import pandas as pd
from . import area, area_gen, balance, case_tables, hour_log, islands, pw, scale, topology
from .swing import slack_buses, swing_mw

@dataclass(frozen=True)
class HourSettings:
    """What an hour needs beyond the modules' own settings. No defaults: the script gives them all."""
    mode: str               # 'area' or 'topology'
    case_format: str
    pretest_gens: bool
    use_pvqv: bool
    balance_swing: bool
    pw_fp: Path             # Prepared.pwb
    pvqv_fp: Path           # Read only with use_pvqv.
    dummy_bus_fp: Path      # Topology mode only.

def dist_gen_cleanup(case_load: pd.DataFrame) -> pd.DataFrame:
    """
    Every load with distributed generation still on: set it Open & 0. GridView ignores distributed generation, so no
    hour keeps any. A safety net: on a Prepared.pwb converted by step 01 it finds only loads whose conversion (or dist
    gen clearing) diverged there. Step 02 writes it after the main scaling, before the final balance (which takes up
    what it removes):
    by then it is left only on loads the scaling never touched (Open, non-conforming without an EPC key) or didn't
    finish (held, excluded).
    dist_gen_removed() is what that takes off the case.
    """
    on = (case_load['DistStatus'] == 'Closed') | (case_load['DistMWInput'] != 0) | (case_load['DistMvarInput'] != 0)
    df = case_load[on]
    return df.assign(DistStatus='Open', DistMWInput=0.0, DistMvarInput=0.0, DistMW_Seed=df['DistMWInput'].where(
        case_tables.closed(df) & (df['DistStatus'] == 'Closed'), 0.0))

def dist_gen_removed(cleanup: pd.DataFrame) -> float:
    """MW of distributed generation a dist_gen_cleanup() table takes off the case (it injected only where Closed)."""
    return float(cleanup['DistMW_Seed'].sum()) if len(cleanup) else 0.0

def unconverted_loads(case_load: pd.DataFrame) -> pd.DataFrame:
    """
    Closed loads still carrying constant current/impedance or distributed generation: what step 01 leaves none of, except
    loads it couldn't converge. An old Prepared.pwb (from before the constant-power conversion) has them all.
    """
    cols = ['IMW', 'IMvar', 'ZMW', 'ZMvar', 'DistMWInput', 'DistMvarInput']
    on = (case_load[cols] != 0).any(axis=1) | (case_load['DistStatus'] == 'Closed')
    return case_load[case_tables.closed(case_load) & on]

def warn_unconverted_loads(case_load: pd.DataFrame) -> int:
    """Prints one warning if unconverted_loads() finds any (step 02 carries on: it ramps them to 0). Returns their count."""
    df = unconverted_loads(case_load)
    if len(df):
        dist = df['DistMWInput'].where(df['DistStatus'] == 'Closed', 0.0).sum()
        print(f'WARNING: Prepared.pwb has {len(df)} Closed loads with constant current/impedance or dist gen '
              f'({(df["IMW"] + df["ZMW"]).sum():,.0f} MW of I+Z, {dist:,.0f} MW of dist gen). '
              'Rerun step 01 (delete Prepared.pwb first if your settings haven\'t changed): it converts every load to constant power.')
    return len(df)

def clear_dist_gen(SimAuto: pw.SimAutoApi, swing: Callable[[], float]) -> list[scale.Run]:
    """
    Safety net: GridView ignores distributed generation, so sets it Open & 0 on every load still carrying it. On a seed
    converted by step 01 that finds only loads whose conversion (or dist gen clearing) diverged there. One solve-checked
    edit, bisected if it diverges. The final balance (if balance_swing) takes up the MW. Returns a `distgen` run for the
    runs sheet (none if nothing was left), whose Note names the loads which kept theirs.
    """
    left = dist_gen_cleanup(pw.get_df(SimAuto, 'Load', case_tables.LOAD_FIELDS))
    if not len(left):
        return []
    before = swing()
    failed = pw.set_df_bisect(SimAuto, 'Load', left, ['BusNum', 'ID', 'DistStatus', 'DistMWInput', 'DistMvarInput'])
    done = left.drop(index=failed)
    kept = (f'{len(failed)} kept theirs (the case diverged without it): ' + ', '.join(left.loc[failed, 'ObjectID'].head(5))
            + (' ...' if len(failed) > 5 else '')) if failed else ''
    note = '; '.join(filter(None, [f'dist gen cleared on {len(done)} loads ({dist_gen_removed(done):,.0f} MW)', kept]))
    print(note[0].upper() + note[1:] + '.')
    return [scale.Run('distgen', before=before, after=swing(), note=note)]

def scale_hour(SimAuto: pw.SimAutoApi, gv_fp: Path, out_fp: Path, s: HourSettings) -> str | None:
    """Scales one hour. Returns its summary line (None if its log couldn't be built)."""
    pw.print_opened = pw.print_solve_errors = False     # Quiet the three opens an hour (step 01 keeps the line).
    area_mode = s.mode != 'topology'
    if area_mode:
        targets, reports = area.compute_targets(SimAuto, gv_fp, s.pw_fp)
    else:
        targets, reports = topology.compute_pw_targets(SimAuto, gv_fp, s.pw_fp, s.dummy_bus_fp)
    pretest = []
    if s.pretest_gens:
        gen_df = targets['Gen'] = scale.test_gen_targets_parallel(s.pw_fp, targets['Gen'])
        # Exclude generation changes which do not solve successfully on their own.
        scale.exclude(gen_df, ~gen_df['Success'], 'Individual Gen Test Diverged')
        # Only for the plan written below: the main run's log lists these rows again, once scaling has run.
        pretest = [scale.Run('pretest', {'gen': gen_df[~gen_df['Success']]})]
    scale.report_gen_load_balance(targets)
    pre_runs = []
    if s.balance_swing:
        # Fold the targets' own imbalance in now, so the swing doesn't drift (and set off balances) as they scale.
        losses = reports.get('area_loss')       # Area mode only.
        loss_change = float((losses['Est. Loss MW'] - losses['Seed Loss MW']).sum()) if losses is not None else 0.0
        if losses is not None and len(losses):
            print(f'Losses: seed {losses["Seed Loss MW"].sum():,.0f} MW, estimated {losses["Est. Loss MW"].sum():,.0f} MW '
                  f'at the target load (loss_exponent {area.LOSS_EXPONENT:g}).')
        # The case's own slack gens whose key is in the EPC end at their EPC MW: the other gens make up their move.
        swing_change = float((reports['swing']['Seed MW'] - reports['swing']['EPC MW']).sum())
        moved = balance.prebalance_targets(targets, loss_change, swing_change=swing_change)
        if moved is not None:
            pre_runs = [scale.Run('prebalance', moved=moved, note='targets moved before scaling')]
    log_fp = out_fp.with_name(gv_fp.stem + '_Log.xlsx')

    def build_log(runs: list[scale.Run], final: dict[str, pd.DataFrame] | None, swing_buses: Collection[int] = (),
                  exception_runs: Sequence[scale.Run] = (), final_loss: pd.Series | None = None) -> dict[str, pd.DataFrame]:
        log = {'exceptions': hour_log.exceptions([*exception_runs, *runs], targets, final), 'runs': hour_log.runs_sheet(runs)}
        if not area_mode:
            log['epc_only'] = reports['epc_only']       # The EPC's gens and loads that are not in the case: not scaled.
        if area_mode:
            # Before scaling (final None) nothing has been reached or balanced yet: the plan alone.
            scaled = targets if final is not None else None
            log = {'areas': hour_log.areas(final, reports, scaled, runs, swing_buses, final_loss), **log, 'shortfall': reports['shortfall'],
                   'hydro': reports['hydro']}
        return log

    # The plan first, so that a failure during the hour's long scaling still leaves it.
    try:
        # Units left out as outside the main island, listed as the main run's log will list them.
        islanded = scale.Run('main', {t.lower(): df[df['Islanded']] for t, df in targets.items()})
        pw.write_excel(log_fp, build_log([], None, exception_runs=[*pretest, islanded]))
    except Exception as e:     # Never lose the hour over its log.
        print(f'WARNING: could not write {log_fp.name} (open in Excel?): {e!r}.')

    pw.open_case(SimAuto, s.pw_fp)
    islands.turn_off_islanded(SimAuto, targets)     # Everything outside the main island goes Open, before scaling.
    try:        # An old Prepared.pwb: rerun step 01. Only a warning, so it never costs the hour.
        warn_unconverted_loads(pw.get_df(SimAuto, 'Load', case_tables.LOAD_FIELDS))
    except Exception as e:
        print(f'WARNING: could not check the loads for current/impedance/dist gen: {e!r}.')
    pvqv = pd.read_csv(s.pvqv_fp) if s.use_pvqv else None
    slack = slack_buses(SimAuto)
    swing = lambda: swing_mw(pw.get_df(SimAuto, 'Gen', case_tables.GEN_FIELDS), slack)[0]
    before = swing()
    # Balance the swing whenever it drifts far during scaling, and again at the end.
    after_step, midrun_runs = balance.midrun_balancer(SimAuto, reports['swing']) if s.balance_swing else (None, [])
    log = scale.iterate_to_gen_load_targets(SimAuto, targets, pvqv, after_step)
    # Main last of the runs during scaling (its midrun balances happened inside it), so its After is where scaling left
    # the swing; the final balance rounds follow. The last row's After is where the swing ended.
    runs = [*pre_runs, *midrun_runs, scale.Run('main', log, before=before, after=swing())]
    try:
        runs += clear_dist_gen(SimAuto, swing)
    except Exception as e:     # Never lose the hour over its dist gen: it stays on the loads which kept it.
        print(f'WARNING: clearing dist gen failed: {e!r}. Carrying on without it.')
        runs.append(scale.Run('distgen', note=f'failed: {e!r}'))
    if area_mode and area_gen.MAKEUP:
        # What excluded units didn't reach goes onto their group's other units, before the final balance.
        try:
            runs += balance.makeup(SimAuto, targets, nonconforming=reports['nonconforming'])
        except Exception as e:     # Never lose the hour over its make-up: the final balance still runs.
            print(f'WARNING: make-up failed: {e!r}. Carrying on without it.')
            runs.append(scale.Run('makeup', note=f'failed: {e!r}'))
    if s.balance_swing:
        try:
            runs += balance.balance_swing(SimAuto, targets, epc=reports['swing'])
        except Exception as e:     # Last resort: balance_swing() keeps its own failed rounds; never lose the hour.
            print(f'WARNING: final balance failed: {e!r}. Saving the case as it is.')
            runs.append(scale.Run('balance', note=f'failed: {e!r}'))
    # Read back from PowerWorld, so the log shows what the case holds rather than what the scaling meant to do.
    final = case_tables.read_case(SimAuto) if area_mode else {t: pw.get_df(SimAuto, t, f) for t, f in topology.TARGET_FIELDS.items()}
    final_loss = area.area_losses(SimAuto) if area_mode else None      # The areas sheet's Final Loss MW.
    swing_buses = slack_buses(SimAuto)
    if not pw.solve(SimAuto):
        print('WARNING: the case does not solve at the end of scaling. Saved as it is.')
        runs[-1].add_note('stopped: the case does not solve at the end')     # Status 'check'.
    else:
        try:
            islands.mark_cut_off(final, targets, islands.checked_islands(SimAuto, swing_buses))
        except Exception as e:     # Never lose the hour over its log.
            print(f'WARNING: could not check for gens and loads cut off while scaling: {e!r}.')
    # Save the case first: a log which can't be built or written (e.g. open in Excel) mustn't cost the solved hour.
    pw.save_case(SimAuto, out_fp, s.case_format)
    summary = None
    try:
        log = build_log(runs, final, swing_buses, final_loss=final_loss)
        summary = hour_log.summary_line(gv_fp.stem, log)
        print(summary)
        pw.write_excel(log_fp, log)
    except Exception as e:     # Never lose the hour over its log.
        print(f'WARNING: could not write {log_fp.name} (open in Excel?): {e!r}. The case was saved; '
              f'delete {out_fp.name} to rerun this hour with its log.')

    SimAuto.CloseCase()
    return summary
