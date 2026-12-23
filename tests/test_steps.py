"""
Tests for seed.py (step 01), hour.py (scale_hour) and pcm_to_pf.py: merge, main, workers, progress and Prepared_Settings. Needs no PowerWorld.
    python tests/run.py [name part]
"""
import contextlib
import importlib.util
import io
import json
import multiprocessing
import os
import shutil
import sys
import tempfile
import threading
from pathlib import Path
from typing import Any
import numpy as np
import pandas as pd
from helpers import conforming_only, cell, FakeSimAuto, SwingSimAuto, gens, hour_files, load_step_02, load_step_02_module, loads, module_settings, restore_settings, saved_settings, seed_files, swing_case
from Scripts import area, hour, parallel, pw, prep, scale, seed, balance, hour_log, topology, case_tables, area_gen

def saved_name(fp):
    """The name a case being saved ends up under (pw.save_case() renames it)."""
    return Path(fp).name.replace('.tmp.pwb', '.pwb')

class CaseSimAuto(SwingSimAuto):
    """SwingSimAuto which also opens and saves cases: `cases` maps a file name to its (gen, load) tables."""
    def __init__(self, cases, slack=()):
        super().__init__(*next(iter(cases.values())), slack=slack)
        self.cases, self.saved = cases, {}

    def OpenCase(self, fp):
        gen, load = self.cases[Path(fp).name]
        self.base = {'Gen': gen.set_index('BusNum', drop=False), 'Load': load.set_index('BusNum', drop=False)}
        self.applied = {}
        return ('',)

    def SaveCase(self, fp, case_format, overwrite):
        self.saved[saved_name(fp)] = {'Gen': self.table('Gen').set_index('ObjectID'), 'Load': self.table('Load').set_index('ObjectID')}
        Path(fp).write_text('')
        return ('',)

    def CloseCase(self):
        return ('',)

def two_cases():
    """The PWB: giant swing xx (bus 99), g1 thermal, h1 hydro, load l1. The EPC: other keys in area mode; the same in topology mode."""
    gen = gens([('xx', 1, 'xx', 'Closed', '', 0.0, 2e4, -2e4), ('g1', 1, '1', 'Closed', 'GT', 100.0, 1000.0, 0.0),
                ('h1', 1, '1', 'Closed', 'HY', 100.0, 1000.0, 0.0)]).assign(BusNum=[99, 1, 2], MW=0.0, NomkV=230.0, BusName='b')
    load = loads([('l1', 1, 'Closed', 200.0, 0.0, 0.0, 20.0)]).assign(BusNum=3, NomkV=230.0, BusName='b')
    return gen, load

def test_step_02_area_mode_end_to_end():
    gen, load = two_cases()
    epc_gen = gens([('e1', 1, '1', 'Closed', 'GT', 150.0, 1000.0, 0.0), ('e2', 1, '2', 'Closed', 'HY', 50.0, 1000.0, 0.0)]).assign(BusNum=[1, 2], MW=0.0, NomkV=230.0, BusName='b')
    epc_load = loads([('e1', 1, 'Closed', 300.0, 0.0, 0.0, 30.0)]).assign(BusNum=3, NomkV=230.0, BusName='b')
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        s, gv_fp, out_fp = hour_files(Path(d), 'area')
        sa = CaseSimAuto({'h1.epc': (epc_gen, epc_load), 'Prepared.pwb': (gen, load)}, slack=[99])
        hour.scale_hour(sa, gv_fp, out_fp, s)
        assert out_fp.exists()
        sheets = pd.read_excel(out_fp.parent / 'h1_Log.xlsx', sheet_name=None)
        assert set(sheets) == {'areas', 'exceptions', 'runs', 'shortfall', 'hydro'}
        assert sheets['shortfall'].empty and 'PWB ID' in sheets['shortfall']     # Every group's PWB units cover it.
        assert sheets['runs']['Run'].tolist()[:2] == ['prebalance', 'main']        # Targets 100 MW short of load: balanced first.
        assert sorted(fp.name for fp in out_fp.parent.glob('*.xlsx')) == ['h1_Log.xlsx']
    out = sa.saved['h1.pwb']
    assert ('Gen', '99') not in sa.applied                                      # The swing was never written.
    assert abs(out['Gen'].loc['xx', 'MW']) < balance.BALANCE_TOL_MW                # Balanced to ~0 MW.
    assert (out['Load']['DistStatus'] == 'Open').all() and (out['Load']['Status'] == 'Closed').all()
    areas = sheets['areas'].set_index('Group')
    assert areas['Target MW'].to_dict() == {'Hydro': 50.0, 'Load': 300.0, 'Thermal': 150.0}
    assert areas['Final MW'].notna().all()

def test_step_02_counts_load_units_as_area_load_and_never_balances_them():
    # Motors (MP): m1 keyed (-80 -> EPC -120), m2 PWB-only (-50, scaled with the load), m3 EPC-only (-30). All load.
    gen, load = two_cases()
    gen = pd.concat([gen, gens([('m1', 1, '3', 'Closed', 'MP', -80.0, 0.0, -200.0), ('m2', 1, '4', 'Closed', 'MP', -50.0, 0.0, -200.0)]
                               ).assign(BusNum=[5, 6], MW=[-80.0, -50.0], NomkV=230.0, BusName='b')], ignore_index=True)
    epc_gen = gens([('e1', 1, '1', 'Closed', 'GT', 150.0, 1000.0, 0.0), ('e2', 1, '2', 'Closed', 'HY', 50.0, 1000.0, 0.0),
                    ('m1', 1, '3', 'Closed', 'MP', -120.0, 0.0, -200.0), ('m3', 1, '5', 'Closed', 'MP', -30.0, 0.0, -200.0)]
                   ).assign(BusNum=[1, 2, 5, 7], MW=0.0, NomkV=230.0, BusName='b')
    epc_load = loads([('e1', 1, 'Closed', 300.0, 0.0, 0.0, 30.0)]).assign(BusNum=3, NomkV=230.0, BusName='b')
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        s, gv_fp, out_fp = hour_files(Path(d), 'area')
        sa = CaseSimAuto({'h1.epc': (epc_gen, epc_load), 'Prepared.pwb': (gen, load)}, slack=[99])
        seen = []
        real = balance.balance_targets
        balance.balance_targets = lambda *a, **k: seen.append(real(*a, **k)) or seen[-1]
        try:
            hour.scale_hour(sa, gv_fp, out_fp, s)
        finally:
            balance.balance_targets = real
        sheets = pd.read_excel(out_fp.parent / 'h1_Log.xlsx', sheet_name=None)
    out = sa.saved['h1.pwb']
    assert out['Gen'].loc['m1', 'MWSetPoint'] == -120.0                          # Keyed: the EPC's MW.
    areas = sheets['areas'].set_index('Group')
    target, seed, final, note = (cell(areas, 'Load', c) for c in ('Target MW', 'Seed MW', 'Final MW', 'Note'))
    assert target == 300.0 + 30.0 + 120.0 and seed == 200.0 + 80.0 + 50.0, areas
    assert abs(final - target) < 1e-6, areas                                     # l1 and m2 carry the rest of the 330.
    assert 'unexplained' not in note and 'load units (MP) set to EPC: 120.0 MW (1)' in note, note
    assert 'Load unit' not in sheets['areas']['Group'].tolist() and 'Unknown' not in sheets['areas']['Group'].tolist()
    assert not sheets['areas']['Note'].fillna('').str.contains('unexplained').any()
    assert seen and all(m not in t.index for t in (r['Gen'] for r in seen) for m in ('m1', 'm2'))   # Never moved by a balance.

def test_step_02_topology_mode_end_to_end():
    gen, load = two_cases()
    epc_gen = gen.assign(MWSetPoint=[0.0, 150.0, 50.0]).iloc[1:]
    epc_gen = pd.concat([epc_gen, gens([('e9', 1, '1', 'Closed', 'GT', 25.0, 100.0, 0.0)]).assign(BusNum=8, MW=0.0, NomkV=230.0, BusName='b9')], ignore_index=True)   # Not in the case.
    epc_load = load.assign(SMW=300.0)
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        s, gv_fp, out_fp = hour_files(Path(d), 'topology', balance_swing=False)
        sa = CaseSimAuto({'h1.epc': (epc_gen, epc_load), 'Prepared.pwb': (gen, load)}, slack=[99, 2])   # h1 is on a slack bus.
        hour.scale_hour(sa, gv_fp, out_fp, s)
        log = pd.read_excel(out_fp.parent / 'h1_Log.xlsx', sheet_name=None)
        assert set(log) == {'exceptions', 'runs', 'epc_only'} and list(log['runs']['Run']) == ['main']
        assert log['epc_only']['ObjectID'].tolist() == ['e9'] and log['epc_only']['MW'].tolist() == [25.0], log['epc_only']
        assert sorted(fp.name for fp in out_fp.parent.glob('*.xlsx')) == ['h1_Log.xlsx']
    out = sa.saved['h1.pwb']
    assert out['Gen']['MWSetPoint'].round(6).to_dict() == {'xx': 0.0, 'g1': 150.0, 'h1': 100.0}   # h1: left alone.
    assert out['Load']['SMW'].round(6).tolist() == [300.0]
    assert ('Gen', '99') not in sa.applied and ('Gen', '2') not in sa.applied   # The swing was never written.

def test_step_02_topology_mode_aims_its_own_slack_at_its_epc_value():
    # No giant swing. s1 (bus 2, MWMin blank = unlimited below) is the main island's slack; s2 (bus 5, island 2) is another
    # island's slack. Both are in the EPC, but only s1 has a goal: its EPC MW, 300 (the blank MWMin must not clip it to MWMax).
    gen = gens([('s1', 1, '1', 'Closed', 'GT', 100.0, 1000.0, np.nan), ('s2', 1, '2', 'Closed', 'GT', 0.0, 1000.0, 0.0),
                ('g1', 1, '3', 'Closed', 'GT', 100.0, 5000.0, 0.0)]).assign(BusNum=[2, 5, 1], MW=0.0, NomkV=230.0, BusName='b')
    load = loads([('l1', 1, 'Closed', 200.0, 0.0, 0.0, 20.0)]).assign(BusNum=3, NomkV=230.0, BusName='b')
    epc_gen, epc_load = gen.assign(MWSetPoint=[300.0, 400.0, 100.0]), load.assign(SMW=500.0)
    class TwoIslands(CaseSimAuto):
        def table(self, name):
            df = super().table(name)
            if name == 'Gen':
                df.loc[df['BusNum'] == 5, 'MW'] = 0.0         # Island 2 balances itself: nothing reaches the main island's swing.
            return df
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        s, gv_fp, out_fp = hour_files(Path(d), 'topology', balance_swing=True)
        balance.BALANCE_TRIGGER_MW = 100.0
        sa = TwoIslands({'h1.epc': (epc_gen, epc_load), 'Prepared.pwb': (gen, load)}, slack=[2, 5])
        sa.islands = {5: '2'}
        real, got = topology.compute_pw_targets, {}
        def spy(*args):
            got['args'] = args
            got['targets'], got['reports'] = real(*args)
            return got['targets'], got['reports']
        topology.compute_pw_targets = spy
        try:
            hour.scale_hour(sa, gv_fp, out_fp, s)
        finally:
            topology.compute_pw_targets = real
        runs = pd.read_excel(out_fp.parent / 'h1_Log.xlsx', sheet_name='runs')
    assert got['args'][1:] == (gv_fp, s.pw_fp, s.dummy_bus_fp)
    swing = got['reports']['swing']
    assert swing.index.tolist() == ['s1'] and swing['EPC MW'].tolist() == [300.0], swing
    assert abs(runs['Swing MW After'].iloc[-1] - 300.0) <= balance.BALANCE_TOL_MW, runs
    # The pre-balance counts the slack's planned +200 MW: the other gens take only the rest of the load's +300 (105 with dist gen)...
    assert runs['Run'].iloc[0] == 'prebalance' and abs(runs['Gen MW Moved'].iloc[0] - 105.0) < 1e-6, runs
    # ...and the midrun balancer expects the slack to ride up to 300 MW with the scaling (trigger 100), so it never balances.
    assert not runs['Run'].str.startswith('midrun').any(), runs

def test_step_02_saves_the_case_when_the_log_fails():
    # The final log write fails (open in Excel), or the log cannot be built: either way the saved case is kept.
    gen, load = two_cases()
    for failure in ('write', 'build'):
        with saved_settings(), tempfile.TemporaryDirectory() as d:
            s, gv_fp, out_fp = hour_files(Path(d), 'area')
            sa = CaseSimAuto({'h1.epc': (gen, load), 'Prepared.pwb': (gen, load)}, slack=[99])
            real_write, real_areas = pw.write_excel, hour_log.areas
            def locked(fp, sheets):
                if fp.name.endswith('_Log.xlsx') and fp.exists():     # Open in Excel at the final write.
                    raise PermissionError(fp)
                return real_write(fp, sheets)
            def broken(final, *args, **kwargs):
                if final is not None:
                    raise ValueError('bug in the log')
                return real_areas(final, *args, **kwargs)
            pw.write_excel, hour_log.areas = (locked, real_areas) if failure == 'write' else (real_write, broken)
            console = io.StringIO()
            try:
                with contextlib.redirect_stdout(console):
                    hour.scale_hour(sa, gv_fp, out_fp, s)   # Must not raise.
            finally:
                pw.write_excel, hour_log.areas = real_write, real_areas
            assert 'h1.pwb' in sa.saved, failure
            assert 'WARNING: could not write' in console.getvalue(), failure

def area_hour_case():
    gen, load = two_cases()
    epc_gen = gens([('e1', 1, '1', 'Closed', 'GT', 150.0, 1000.0, 0.0), ('e2', 1, '2', 'Closed', 'HY', 50.0, 1000.0, 0.0)]).assign(BusNum=[1, 2], MW=0.0, NomkV=230.0, BusName='b')
    epc_load = loads([('e1', 1, 'Closed', 300.0, 0.0, 0.0, 30.0)]).assign(BusNum=3, NomkV=230.0, BusName='b')
    return CaseSimAuto({'h1.epc': (epc_gen, epc_load), 'Prepared.pwb': (gen, load)}, slack=[99])

def test_step_02_marks_an_hour_that_does_not_solve_at_the_end_as_check():
    with saved_settings(), tempfile.TemporaryDirectory() as d, contextlib.redirect_stdout(io.StringIO()):
        s, gv_fp, out_fp = hour_files(Path(d), 'area')
        sa = area_hour_case()
        real_solve = pw.solve
        # Only the solve scale_hour() itself makes (the last one) fails.
        pw.solve = lambda *args, **kwargs: real_solve(*args, **kwargs) and sys._getframe(1).f_code.co_name != 'scale_hour'
        try:
            hour.scale_hour(sa, gv_fp, out_fp, s)
        finally:
            pw.solve = real_solve
        assert out_fp.exists()
        sheets = pd.read_excel(out_fp.parent / 'h1_Log.xlsx', sheet_name=None)
    assert 'stopped: the case does not solve at the end' in sheets['runs']['Note'].iloc[-1], sheets['runs']
    assert hour_log.hour_row('h1', sheets)['Status'] == 'check'

def test_step_02_deletes_the_old_logs_before_any_hour_connects():
    old = {'runs': pd.DataFrame({'Run': ['main'], 'Swing MW After': [0.0], 'Note': ['']})}
    for workers in (1, 2):
        with saved_settings(), tempfile.TemporaryDirectory() as d, contextlib.redirect_stdout(io.StringIO()) as out:
            step = load_step_02(Path(d), 'area')
            (step.gv_dir / 'h2.epc').write_text('')
            (step.gv_dir / 'h3.epc').write_text('')
            (step.out_dir / 'h3.pwb').write_text('')                # Done: keeps its log.
            for h in ('h1', 'h3'):
                pw.write_excel(step.out_dir / f'{h}_Log.xlsx', old)
            (step.out_dir / 'h2_Log.xlsx').mkdir()                  # Cannot be deleted (open in Excel on Windows; here a folder): a warning.
            def no_seat(*args):
                raise pw.SimAutoError('no free SimAuto seat')
            real, pw.connect, parallel.scale_hours = (pw.connect, parallel.scale_hours), no_seat, no_seat
            try:
                step.scale_hours(workers)
                assert False
            except pw.SimAutoError:
                pass
            finally:
                pw.connect, parallel.scale_hours = real
            assert not (step.out_dir / 'h1_Log.xlsx').exists() and (step.out_dir / 'h3_Log.xlsx').exists()
            assert 'WARNING: could not delete the old h2_Log.xlsx' in out.getvalue()

def test_merge_lists_an_hour_without_a_log_as_no_log():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        step = load_step_02(Path(d), 'area')
        for name in ('h0', 'h2'):
            (step.gv_dir / f'{name}.epc').write_text('')
        runs = pd.DataFrame({'Run': ['main'], 'Swing MW After': [1.0]}).reindex(columns=hour_log.RUN_COLUMNS)
        pw.write_excel(step.out_dir / 'h1_Log.xlsx', {'runs': runs})
        hours = pd.read_excel(step.merge(step.out_dir), sheet_name='hours')
        assert hours['Hour'].tolist() == ['h0', 'h1', 'h2'] and hours['Status'].tolist() == ['no log', 'ok', 'no log'], hours
        assert bool(hours.loc[0, ['Final Swing MW', 'Exceptions Gen/Load']].isna().all())
        (step.out_dir / 'h1_Log.xlsx').unlink()             # Every hour failed: still listed.
        assert pd.read_excel(step.merge(step.out_dir), sheet_name='hours')['Status'].tolist() == ['no log'] * 3
        pw.write_excel(step.out_dir / 'h1_Log.xlsx', {'runs': runs})
        shutil.rmtree(step.gv_dir)                          # No folder of EPCs: no extra rows, no error.
        assert pd.read_excel(step.merge(step.out_dir), sheet_name='hours')['Hour'].tolist() == ['h1']

def test_hour_row_counts_only_statcoms_which_stayed_closed():
    exc = pd.DataFrame({'Table': ['STATCOM', 'STATCOM', 'STATCOM', 'Gen'], 'ObjectID': ['a', 'b', 'c', 'g'],
                        'Final Status': ['Closed', 'Open', '', 'Closed']}).reindex(columns=hour_log.EXCEPTION_COLUMNS)
    runs = pd.DataFrame({'Run': ['main'], 'Swing MW After': [0.0]}).reindex(columns=hour_log.RUN_COLUMNS)
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        pw.write_excel(Path(d) / 'x.xlsx', {'exceptions': exc, 'runs': runs})      # Blank cells come back as NaN.
        for sheets in ({'exceptions': exc, 'runs': runs}, pd.read_excel(Path(d) / 'x.xlsx', sheet_name=None)):
            row = hour_log.hour_row('h', sheets)
            assert row['Exceptions STATCOM'] == 1 and row['Exceptions Gen/Load'] == 1, row

def test_step_01_runs_to_the_end_and_carries_on_when_its_workbooks_are_locked():
    gen, load = two_cases()
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        s = seed_files(Path(d), compute_pvqv=False, adjust_seed_shunts=False, gen_terminal_voltage_control=False)   # Not supported by the fakes.
        sa = CaseSimAuto({'seed.pwb': (gen, load)}, slack=[99])
        closed = []
        sa.CloseCase = lambda: closed.append(1) or ('',)
        real_connect, real_write = pw.connect, pw.write_excel
        def locked(fp, sheets):
            raise PermissionError(fp)
        pw.connect = lambda: sa
        try:
            with contextlib.redirect_stdout(io.StringIO()) as out:
                seed.prepare(s)
                assert s.pw_fp.exists() and s.stamp_fp.exists() and seed.prepared_changes(s) == []
                s.pw_fp.unlink()
                pw.write_excel = locked
                seed.prepare(s)                                 # The log cannot be written: still prepared.
        finally:
            pw.connect, pw.write_excel = real_connect, real_write
        assert s.pw_fp.exists() and seed.prepared_changes(s) == [] and len(closed) == 2
        assert 'WARNING: could not write Prepared_Log.xlsx' in out.getvalue()

def test_step_01_topology_mode_carries_on_when_its_created_elements_workbook_is_locked():
    class Reached(Exception):
        pass
    def locked(fp, sheets):
        raise PermissionError(fp)
    def reached(*args):
        raise Reached
    fakes = {'create_dummy_bus_aux': lambda *a: None, 'open_gv_case': lambda *a: None, 'get_case_data': lambda *a: {},
             'create_missing_elements': lambda *a: {}, 'fix_transformer_taps': reached}      # The step after the workbook.
    with saved_settings(), tempfile.TemporaryDirectory() as d, contextlib.redirect_stdout(io.StringIO()) as out:
        s = seed_files(Path(d), 'topology')
        gen, load = two_cases()
        real = {name: getattr(topology, name) for name in fakes}
        real_connect, real_write = pw.connect, pw.write_excel
        pw.connect, pw.write_excel = lambda: CaseSimAuto({'seed.pwb': (gen, load)}, slack=[99]), locked
        try:
            for name, f in fakes.items():
                setattr(topology, name, f)
            seed.prepare(s)
            assert False
        except Reached:
            pass
        finally:
            pw.connect, pw.write_excel = real_connect, real_write
            for name, f in real.items():
                setattr(topology, name, f)
        assert 'WARNING: could not write Prepared_CreatedElements.xlsx' in out.getvalue()

def test_merge_reports_merges_hour_logs():
    spec = importlib.util.spec_from_file_location('merge_reports', Path(__file__).resolve().parents[1] / 'pcm_to_pf.py')
    assert spec is not None and spec.loader is not None
    merge_reports = importlib.util.module_from_spec(spec)
    saved = module_settings()
    spec.loader.exec_module(merge_reports)      # Loads settings.toml: keep the owner's choices out of the tests.
    restore_settings(saved)
    with tempfile.TemporaryDirectory() as d:
        out_dir = Path(d) / 'Output'
        out_dir.mkdir()
        setattr(merge_reports, 'gv_dir', Path(d) / 'HourEPCs')      # Not the repo's own EPCs.
        areas_a = pd.DataFrame({'AreaNumber': [1, 1], 'Group': ['Load', 'Coal'], 'Unmet MW': [1.0, 0.0], 'Not Reached MW': [0.5, 0.0],
                                'Balance MW': [2.0, 3.0], 'Error MW': [-4.0, 1.0]}).reindex(columns=hour_log.AREAS_COLUMNS)
        exc_a = pd.DataFrame({'Table': ['Gen', 'STATCOM'], 'ObjectID': ['g1', 'SC1'], 'Final Status': ['Closed', 'Closed']}).reindex(columns=hour_log.EXCEPTION_COLUMNS)
        runs_a = pd.DataFrame({'Run': ['main', 'balance1'], 'Swing MW After': [10.0, 25.0]}).reindex(columns=hour_log.RUN_COLUMNS)
        pw.write_excel(out_dir / 'HourA_Log.xlsx', {'areas': areas_a, 'exceptions': exc_a, 'runs': runs_a})
        runs_b = pd.DataFrame({'Run': ['main', 'balance1'], 'Swing MW After': [9.0, 7.0],      # Final balance ran out of rounds.
                               'Note': ['', 'stopped at max rounds']}).reindex(columns=hour_log.RUN_COLUMNS)
        pw.write_excel(out_dir / 'HourB_Log.xlsx', {'areas': pd.DataFrame(columns=hour_log.AREAS_COLUMNS),
                                                    'exceptions': pd.DataFrame(), 'runs': runs_b})
        # HourC: the plan's log, left by a failed hour (no runs): not a result, but its areas rows are still merged.
        areas_c = pd.DataFrame({'AreaNumber': [2], 'Group': ['Load'], 'Target MW': [50.0]}).reindex(columns=hour_log.AREAS_COLUMNS)
        pw.write_excel(out_dir / 'HourC_Log.xlsx', {'areas': areas_c, 'exceptions': pd.DataFrame(),
                                                    'runs': pd.DataFrame(columns=hour_log.RUN_COLUMNS)})
        target = merge_reports.merge(out_dir)
        sheets = pd.read_excel(target, sheet_name=None)
    assert set(sheets) == {'hours', 'areas', 'exceptions', 'runs', 'shortfall', 'hydro', 'epc_only'}, set(sheets)
    for name in ('areas', 'exceptions', 'runs'):
        assert sheets[name].columns[0] == 'Hour', name
    assert len(sheets['hours']) == 3
    hours = sheets['hours'].set_index('Hour')
    assert hours['Status'].to_dict() == {'HourA': 'ok', 'HourB': 'check', 'HourC': 'incomplete'}
    assert sheets['areas'].loc[sheets['areas']['Hour'] == 'HourC', 'Target MW'].tolist() == [50.0]
    assert hours.loc['HourA', 'Final Swing MW'] == 25.0 and hours.loc['HourB', 'Final Swing MW'] == 7.0
    assert hours.loc['HourA', 'Balance MW'] == 3.0
    assert hours.loc['HourA', 'Worst Error MW'] == -4.0
    assert hours.loc['HourA', 'Exceptions Gen/Load'] == 1 and hours.loc['HourA', 'Exceptions STATCOM'] == 1
    assert hours.loc['HourB', 'Exceptions Gen/Load'] == 0

def test_step_02_console_is_one_summary_line_per_hour():
    import contextlib, io
    gen, load = two_cases()
    epc_gen = gens([('e1', 1, '1', 'Closed', 'GT', 150.0, 1000.0, 0.0), ('e2', 1, '2', 'Closed', 'HY', 50.0, 1000.0, 0.0)]).assign(BusNum=[1, 2], MW=0.0, NomkV=230.0, BusName='b')
    epc_load = loads([('e1', 1, 'Closed', 300.0, 0.0, 0.0, 30.0)]).assign(BusNum=3, NomkV=230.0, BusName='b')
    buf = io.StringIO()
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        s, gv_fp, out_fp = hour_files(Path(d), 'area')
        sa = CaseSimAuto({'h1.epc': (epc_gen, epc_load), 'Prepared.pwb': (gen, load)}, slack=[99])
        with contextlib.redirect_stdout(buf):
            hour.scale_hour(sa, gv_fp, out_fp, s)
    lines = buf.getvalue().splitlines()
    summaries = [l for l in lines if 'swing' in l and 'exceptions' in l]
    assert len(summaries) == 1 and summaries[0].startswith('h1: swing') and 'worst error area' in summaries[0], lines
    assert not any('Opened:' in l for l in lines), lines
    assert any('Main scaling: 0 -> ' in l and 'of 100' in l for l in lines), lines

def test_step_02_log_without_balancing_has_the_end_swing():
    import contextlib, io
    gen, load = two_cases()
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        s, gv_fp, out_fp = hour_files(Path(d), 'area', balance_swing=False)
        sa = CaseSimAuto({'h1.epc': (gen, load), 'Prepared.pwb': (gen, load)}, slack=[99])
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            hour.scale_hour(sa, gv_fp, out_fp, s)
        runs = pd.read_excel(out_fp.parent / 'h1_Log.xlsx', sheet_name='runs')
    assert runs['Run'].tolist() == ['main'] and pd.notna(runs['Swing MW After'].iloc[-1])
    assert 'swing nan' not in out.getvalue()

def test_step_02_plan_left_by_a_failed_hour_has_nothing_reached_yet():
    gen, load = two_cases()
    epc_gen = gens([('e1', 1, '1', 'Closed', 'GT', 150.0, 1000.0, 0.0)]).assign(BusNum=[1], MW=0.0, NomkV=230.0, BusName='b')
    epc_load = loads([('e1', 1, 'Closed', 300.0, 0.0, 0.0, 30.0)]).assign(BusNum=3, NomkV=230.0, BusName='b')
    def fails(*args, **kwargs):
        raise pw.SimAutoError('Could not solve the original input case.')
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        s, gv_fp, out_fp = hour_files(Path(d), 'area')
        sa = CaseSimAuto({'h1.epc': (epc_gen, epc_load), 'Prepared.pwb': (gen, load)}, slack=[99])
        saved = scale.iterate_to_gen_load_targets
        scale.iterate_to_gen_load_targets = fails
        try:
            hour.scale_hour(sa, gv_fp, out_fp, s)
            assert False
        except pw.SimAutoError:
            pass
        finally:
            scale.iterate_to_gen_load_targets = saved
        plan = pd.read_excel(out_fp.parent / 'h1_Log.xlsx', sheet_name='areas')
    assert (plan['Not Reached MW'] == 0).all() and (plan['Balance MW'] == 0).all() and plan['Final MW'].isna().all()

@conforming_only
def test_step_02_estimates_losses_and_clears_untouched_dist_gen():
    # Seed losses 10 MW; area 1's load goes 200 -> 300 MW (non-conforming ln's 50 MW stays): (350/250)^2 * 10 = 19.6.
    gen, load = two_cases()
    load = pd.concat([load, loads([('ln', 1, 'Closed', 50.0, 0.0, 0.0, 0.0)]).assign(BusNum=4, NomkV=230.0, BusName='b', AGC='NO')], ignore_index=True)
    epc_gen = gens([('e1', 1, '1', 'Closed', 'GT', 150.0, 1000.0, 0.0), ('e2', 1, '2', 'Closed', 'HY', 50.0, 1000.0, 0.0)]).assign(BusNum=[1, 2], MW=0.0, NomkV=230.0, BusName='b')
    epc_load = loads([('e1', 1, 'Closed', 300.0, 0.0, 0.0, 30.0)]).assign(BusNum=3, NomkV=230.0, BusName='b')
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        s, gv_fp, out_fp = hour_files(Path(d), 'area')
        sa = CaseSimAuto({'h1.epc': (epc_gen, epc_load), 'Prepared.pwb': (gen, load)}, slack=[99])
        sa.losses, sa.count_dist = {1: 10.0}, True
        moves = []
        real = balance.prebalance_targets
        balance.prebalance_targets = lambda t, epc, loss_change: moves.append(loss_change) or real(t, epc, loss_change)
        try:
            hour.scale_hour(sa, gv_fp, out_fp, s)
        finally:
            balance.prebalance_targets = real
        sheets = pd.read_excel(out_fp.parent / 'h1_Log.xlsx', sheet_name=None)
    assert abs(moves[0] - 9.6) < 1e-9
    out = sa.saved['h1.pwb']
    assert out['Load'].loc['ln', 'DistStatus'] == 'Open' and out['Load'].loc['ln', 'DistMWInput'] == 0.0
    assert out['Load'].loc['ln', 'SMW'] == 50.0                                  # Non-conforming: its load is left as is.
    run = sheets['runs'].set_index('Run').loc['distgen']                         # ln's 5 MW leave: the swing takes them.
    assert abs(run['Swing MW After'] - run['Swing MW Before'] - 5.0) < 1e-6 and 'cleared on 1 loads (5 MW)' in run['Note']
    assert sheets['runs']['Run'].tolist().index('distgen') == sheets['runs']['Run'].tolist().index('main') + 1
    row = sheets['areas'].set_index('Group').loc['Load']
    assert (row['Seed Loss MW'], round(row['Est. Loss MW'], 9), row['Final Loss MW']) == (10.0, 19.6, 10.0)
    assert bool(sheets['areas'].set_index('Group').loc['Thermal', ['Seed Loss MW', 'Est. Loss MW', 'Final Loss MW']].isna().all())

def test_step_02_warns_once_when_prepared_pwb_is_unconverted():
    gen, load = two_cases()                                   # loads() fixtures carry dist gen on Closed loads.
    epc_gen = gens([('e1', 1, '1', 'Closed', 'GT', 150.0, 1000.0, 0.0)]).assign(BusNum=1, MW=0.0, NomkV=230.0, BusName='b')
    epc_load = loads([('e1', 1, 'Closed', 300.0, 0.0, 0.0, 30.0)]).assign(BusNum=3, NomkV=230.0, BusName='b')
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        s, gv_fp, out_fp = hour_files(Path(d), 'area')
        sa = CaseSimAuto({'h1.epc': (epc_gen, epc_load), 'Prepared.pwb': (gen, load)}, slack=[99])
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            hour.scale_hour(sa, gv_fp, out_fp, s)
    assert sum('Rerun step 01' in l for l in out.getvalue().splitlines()) == 1

def test_step_02_excludes_units_outside_the_main_island_before_the_prebalance():
    # h1 (bus 2) is in island 2: excluded with that reason, turned off before scaling, not counted by the pre-balance.
    # The EPC has bus 2 in island 2 as well (its slack, e9, is in the main island): its e2 (50 MW Hydro) is left out of the targets, so Hydro has Target 0, Unmet 0, and the Note says both.
    gen, load = two_cases()
    epc_gen = gens([('e1', 1, '1', 'Closed', 'GT', 150.0, 1000.0, 0.0), ('e2', 1, '2', 'Closed', 'HY', 50.0, 1000.0, 0.0),
                    ('e9', 1, '1', 'Closed', 'GT', 0.0, 1000.0, 0.0)]).assign(BusNum=[1, 2, 99], MW=0.0, NomkV=230.0, BusName='b')
    epc_load = loads([('e1', 1, 'Closed', 300.0, 0.0, 0.0, 30.0)]).assign(BusNum=3, NomkV=230.0, BusName='b')
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        s, gv_fp, out_fp = hour_files(Path(d), 'area')
        sa = CaseSimAuto({'h1.epc': (epc_gen, epc_load), 'Prepared.pwb': (gen, load)}, slack=[99])
        sa.islands = {2: '2'}
        seen = []
        real_pb, real_write = balance.prebalance_targets, pw.write_excel
        plans = []
        balance.prebalance_targets = lambda t, epc, loss_change: seen.append(t['Gen'].loc['h1', 'ExclusionReason']) or real_pb(t, epc, loss_change)
        pw.write_excel = lambda fp, sheets: plans.append({k: v.copy() for k, v in sheets.items()}) or real_write(fp, sheets)
        try:
            hour.scale_hour(sa, gv_fp, out_fp, s)
        finally:
            balance.prebalance_targets, pw.write_excel = real_pb, real_write
        sheets = pd.read_excel(out_fp.parent / 'h1_Log.xlsx', sheet_name=None)
    assert seen == ['Island 2, not the main island']
    assert sa.saved['h1.pwb']['Gen'].loc['h1', 'Status'] == 'Open' and sa.saved['h1.pwb']['Gen'].loc['h1', 'MWSetPoint'] == 0.0
    assert plans[0]['exceptions'].set_index('ObjectID').loc['h1', 'Reason'] == 'main: Island 2, not the main island'   # In the plan too.
    exc = sheets['exceptions'].set_index('ObjectID')
    assert exc.loc['h1', 'Reason'] == 'main: Island 2, not the main island'
    hydro = sheets['areas'].set_index('Group').loc['Hydro']
    assert (hydro['Seed MW'], hydro['Target MW'], hydro['Unmet MW'], hydro['Final MW']) == (0.0, 0.0, 0.0, 0.0)
    assert 'outside main island, turned off: 100.0 MW' in hydro['Note'] and 'unexplained' not in hydro['Note']
    assert 'EPC outside main island, left out: 50.0 MW' in hydro['Note']

def test_epc_dc_islands_picks_whose_islands_leave_epc_units_out():
    # Load buses 3, 4 and 5 (100 MW each in the EPC). The PWB has 4 in island 2 and lacks 5; the EPC has 5 in island 2.
    gen, _ = two_cases()
    rows = [(f'l{n}', 1, 'Closed', 100.0, 0.0, 0.0, 10.0) for n in (3, 4, 5)]
    epc_load = loads(rows).assign(BusNum=[3, 4, 5], NomkV=230.0, BusName='b')
    class OwnIslands(CaseSimAuto):
        solves: list
        def OpenCase(self, fp):
            self.islands = {5: '2'} if fp.endswith('.epc') else {4: '2'}
            return super().OpenCase(fp)
        def RunScriptCommand(self, command):
            self.solves += [command] if command.startswith('SolvePowerFlow') else []
            return super().RunScriptCommand(command)
    for dc, left_out in ((True, 'l5'), (False, 'l4')):
        with saved_settings(), tempfile.TemporaryDirectory() as d:
            area.EPC_DC_ISLANDS = dc
            _, gv_fp, _ = hour_files(Path(d), 'area')
            sa = OwnIslands({'h1.epc': (gen, epc_load), 'Prepared.pwb': (gen, epc_load[:2])}, slack=[99])
            sa.solves = []
            epc_load.loc[epc_load['ObjectID'] == left_out, 'SMW'] = 70.0      # Told apart by its MW.
            targets, reports = area.compute_targets(sa, gv_fp, Path(d) / 'Prepared.pwb')
            epc_load['SMW'] = 100.0
        assert reports['islanded_epc'].to_dict() == {(1, 'Load'): 70.0}, dc
        assert targets['Load']['SMW_Target'].round(6).to_dict() == {'l3': 200.0, 'l4': 0.0}
        assert ('SolvePowerFlow(DC);' in sa.solves) == dc

def test_step_02_runs_a_makeup_only_in_area_mode_when_something_is_short():
    gen, load = two_cases()
    epc_gen = gens([('e1', 1, '1', 'Closed', 'GT', 150.0, 1000.0, 0.0), ('e2', 1, '2', 'Closed', 'HY', 50.0, 1000.0, 0.0)]).assign(BusNum=[1, 2], MW=0.0, NomkV=230.0, BusName='b')
    epc_load = loads([('e1', 1, 'Closed', 300.0, 0.0, 0.0, 30.0)]).assign(BusNum=3, NomkV=230.0, BusName='b')
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        s, gv_fp, out_fp = hour_files(Path(d), 'area')
        sa = CaseSimAuto({'h1.epc': (epc_gen, epc_load), 'Prepared.pwb': (gen, load)}, slack=[99])
        hour.scale_hour(sa, gv_fp, out_fp, s)
        sheets = pd.read_excel(out_fp.parent / 'h1_Log.xlsx', sheet_name=None)
    assert 'makeup' not in sheets['runs']['Run'].tolist()                       # Nothing short: no make-up run.
    assert 'Make-up MW' in sheets['areas'].columns
    with saved_settings(), tempfile.TemporaryDirectory() as d:                  # g1 (bus 1) diverges: Thermal is short.
        s, gv_fp, out_fp = hour_files(Path(d), 'area')
        sa = CaseSimAuto({'h1.epc': (epc_gen, epc_load), 'Prepared.pwb': (gen, load)}, slack=[99])
        sa.bad = {'1'}
        hour.scale_hour(sa, gv_fp, out_fp, s)
        runs = pd.read_excel(out_fp.parent / 'h1_Log.xlsx', sheet_name='runs').set_index('Run')
    assert 'gen asked +129 MW, placed +129 MW' in cell(runs, 'makeup', 'Note')     # No other Thermal unit: h1 (Hydro, same area) takes it.
    with saved_settings(), tempfile.TemporaryDirectory() as d:                  # A make-up error keeps the hour.
        s, gv_fp, out_fp = hour_files(Path(d), 'area')
        sa = CaseSimAuto({'h1.epc': (epc_gen, epc_load), 'Prepared.pwb': (gen, load)}, slack=[99])
        sa.bad = {'1'}
        real = balance.makeup_targets
        balance.makeup_targets = lambda *a, **k: 1 / 0
        try:
            hour.scale_hour(sa, gv_fp, out_fp, s)
        finally:
            balance.makeup_targets = real
        runs = pd.read_excel(out_fp.parent / 'h1_Log.xlsx', sheet_name='runs').set_index('Run')
    assert 'h1.pwb' in sa.saved and cell(runs, 'makeup', 'Note').startswith('failed: ZeroDivisionError')
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        load_step_02(Path(d), 'topology')
        assert area_gen.MAKEUP                                                  # On, but area mode only.

def test_step_02_stops_clearly_when_topology_mode_has_no_dummy_bus_file():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        step = load_step_02(Path(d), 'area')
        step.check_inputs()                                  # Area mode needs neither file.
        step.run['mode'] = 'topology'
        try:
            step.check_inputs()
            assert False
        except SystemExit as e:
            assert 'DummyBus.aux' in str(e) and 'topology mode' in str(e)
        step.seed_settings().dummy_bus_fp.write_text('')
        step.check_inputs()

def step_02_hour_with_a_failure(fail_balance=False, fail_distgen=False):
    """Runs one area-mode hour in step 02. A non-conforming load (l2, not in the EPC) lets the test push the swing off by
    50 MW after the main run and again after balance round 1, outside what the ledger counts. fail_balance: the read at the
    start of balance round 2 raises. fail_distgen: the dist gen cleanup raises. Returns (runs sheet, areas sheet, case out)."""
    gen, load = two_cases()
    load = pd.concat([load, loads([('l2', 1, 'Closed', 30.0, 0.0, 0.0, 3.0)]).assign(BusNum=4, NomkV=230.0, BusName='b', AGC='NO')], ignore_index=True)
    epc_gen = gens([('e1', 1, '1', 'Closed', 'GT', 150.0, 1000.0, 0.0), ('e2', 1, '2', 'Closed', 'HY', 50.0, 1000.0, 0.0)]).assign(BusNum=[1, 2], MW=0.0, NomkV=230.0, BusName='b')
    epc_load = loads([('e1', 1, 'Closed', 300.0, 0.0, 0.0, 30.0)]).assign(BusNum=3, NomkV=230.0, BusName='b')
    calls, armed = [], []
    with saved_settings(), tempfile.TemporaryDirectory() as d, contextlib.redirect_stdout(io.StringIO()):
        s, gv_fp, out_fp = hour_files(Path(d), 'area')
        sa = CaseSimAuto({'h1.epc': (epc_gen, epc_load), 'Prepared.pwb': (gen, load)}, slack=[99])
        real_iterate, real_read, real_cleanup = scale.iterate_to_gen_load_targets, case_tables.read_case, hour.dist_gen_cleanup
        def iterate(*args, **kwargs):
            out = real_iterate(*args, **kwargs)
            calls.append(kwargs.get('label'))
            if fail_balance and len(calls) <= 2:
                sa.base['Load'].loc[4, 'SMW'] += 50.0
                if len(calls) == 2:
                    armed.append(1)
            return out
        def read_case(*args, **kwargs):
            if armed:
                armed.clear()
                raise RuntimeError('boom')
            return real_read(*args, **kwargs)
        def cleanup(*args, **kwargs):
            raise RuntimeError('no dist gen')
        scale.iterate_to_gen_load_targets, case_tables.read_case = iterate, read_case
        if fail_distgen:
            hour.dist_gen_cleanup = cleanup
        try:
            hour.scale_hour(sa, gv_fp, out_fp, s)
        finally:
            scale.iterate_to_gen_load_targets, case_tables.read_case, hour.dist_gen_cleanup = real_iterate, real_read, real_cleanup
        assert out_fp.exists()
        sheets = pd.read_excel(out_fp.parent / 'h1_Log.xlsx', sheet_name=None, keep_default_na=False)
    if fail_balance:
        assert calls[:2] == [None, 'Final balance 1'], calls         # Round 1 ran, then round 2's read raised.
    return sheets['runs'], sheets['areas'], sa.saved['h1.pwb']

@conforming_only       # The test's own 50 MW on l2 would show as unexplained.
def test_step_02_keeps_the_hour_when_the_final_balance_raises():
    runs, areas, _ = step_02_hour_with_a_failure(fail_balance=True)
    assert runs['Run'].tolist()[-2:] == ['balance1', 'balance2'], runs                 # Round 1 is kept...
    assert pd.to_numeric(runs['Swing MW After'], errors='coerce').notna().iloc[-2], runs  # ...with its After.
    assert runs['Note'].iloc[-1].startswith("failed: RuntimeError('boom')"), runs
    assert not areas['Note'].astype(str).str.contains('unexplained').any(), areas        # Round 1's table was kept.
    assert areas.loc[areas['Group'] != 'Load', 'Balance MW'].abs().sum() > 1, areas

def test_step_02_keeps_the_hour_when_the_dist_gen_cleanup_raises():
    runs, areas, _ = step_02_hour_with_a_failure(fail_distgen=True)
    row = runs[runs['Run'] == 'distgen'].iloc[0]
    assert row['Note'].startswith("failed: RuntimeError('no dist gen')"), runs
    assert not areas['Note'].astype(str).str.contains('unexplained').any(), areas

def test_main_runs_the_steps_asked_for_and_skips_a_prepared_seed():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        step = load_step_02(Path(d), 'area')
        calls = []
        def prepare(s):
            calls.append('prepare')
            s.pw_fp.write_text('')
            s.stamp_fp.write_text(json.dumps(seed.prep_stamp(s)))
        real, seed.prepare = seed.prepare, prepare
        step.scale_hours = lambda workers: calls.append(('scale', workers))
        step.merge = lambda out_dir: calls.append('merge')
        step.seed_settings().pw_fp.unlink()
        try:
            with contextlib.redirect_stdout(io.StringIO()):
                step.main([])                                   # [run] steps and workers.
                assert calls == ['prepare', ('scale', 1), 'merge']
                calls.clear()                                   # Prepared from these settings: step 01 skipped.
                step.run['workers'] = 3
                step.main(['merge', 'scale'])
                assert calls == [('scale', 3), 'merge']
                calls.clear()
                step.main(['prepare'])
                assert calls == []
                for bad in (['bogus'], ['--workers', '3']):        # Workers: settings.toml only.
                    try:
                        with contextlib.redirect_stderr(io.StringIO()):
                            step.main(bad)
                        assert False, bad
                    except SystemExit:
                        pass
        finally:
            seed.prepare = real

def test_scale_hours_skips_done_hours_and_hands_the_rest_to_the_workers():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        step = load_step_02(Path(d), 'area')
        for h in ('h2', 'h3'):
            (step.gv_dir / f'{h}.epc').write_text('')
        (step.out_dir / 'h2.pwb').write_text('')           # Done already.
        handed = []
        real, parallel.scale_hours = parallel.scale_hours, lambda todo, workers, s, out_dir: handed.append(([g.name for g, _ in todo], workers, out_dir))
        try:
            with contextlib.redirect_stdout(io.StringIO()) as out:
                step.scale_hours(8)
        finally:
            parallel.scale_hours = real
        assert handed == [(['h1.epc', 'h3.epc'], 2, step.out_dir)] and 'Skipping h2.epc' in out.getvalue()   # No more workers than hours.

def test_a_worker_writes_the_hour_console_and_reports_a_failure():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        step = load_step_02(Path(d), 'area')
        console = step.out_dir / 'h1_Console.txt'
        def fails(SimAuto, gv_fp, out_fp, s):
            print('scaling h1')
            raise ValueError('diverged')
        real_scale_hour, real_connect = hour.scale_hour, pw.connect
        hour.scale_hour = fails
        pw.connect = FakeSimAuto
        try:
            assert parallel._scale_one(step.gv_dir / 'h1.epc', step.out_dir / 'h1.pwb', console, step.hour_settings()) == (None, "ValueError('diverged')")
            text = console.read_text()
            assert 'scaling h1' in text and 'Traceback' in text
            hour.scale_hour = lambda SimAuto, gv_fp, out_fp, s: 'h1: swing 0.0 MW'
            assert parallel._scale_one(step.gv_dir / 'h1.epc', step.out_dir / 'h1.pwb', console, step.hour_settings()) == ('h1: swing 0.0 MW', None)
            def no_seat():
                raise pw.SimAutoError('no free SimAuto seat')
            pw.connect = no_seat                                # A failed connect costs this hour only.
            assert parallel._scale_one(step.gv_dir / 'h1.epc', step.out_dir / 'h1.pwb', console, step.hour_settings()) == (None, "SimAutoError('no free SimAuto seat')")
        finally:
            hour.scale_hour, pw.connect = real_scale_hour, real_connect

def test_serial_and_worker_hand_the_hour_the_same_settings():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        step = load_step_02(Path(d), 'area')
        # A value of its own for each: a setting dropped, fixed or taken from another one shows.
        settings: Any = dict(mode='topology', case_format='PWB99', pretest_gens='pretest', use_pvqv='pvqv', balance_swing='balance')
        step.run.update(settings, compute_pvqv=True)
        paths: Any = dict(pw_fp=Path(d) / 'Prepared.pwb', pvqv_fp=Path(d) / 'pvqv.csv', dummy_bus_fp=Path(d) / 'DummyBus.aux')
        for fp in paths.values():
            fp.write_text('')
        (step.gv_dir / 'h2.epc').write_text('')         # Two hours: enough for two workers.
        step.seed_settings().stamp_fp.write_text(json.dumps(seed.prep_stamp(step.seed_settings())))
        want = hour.HourSettings(**settings, **paths)
        got = []
        def one_worker(todo, workers, s, out_dir):
            gv_fp, out_fp = todo[0]
            parallel._scale_one(gv_fp, out_fp, out_dir / 'h1_Console.txt', s)
        real_scale_hour, real_connect, real_parallel = hour.scale_hour, pw.connect, parallel.scale_hours
        hour.scale_hour, parallel.scale_hours = lambda SimAuto, gv_fp, out_fp, s: got.append(s), one_worker
        pw.connect = FakeSimAuto
        try:
            with contextlib.redirect_stdout(io.StringIO()):
                step.scale_hours(1)
                step.scale_hours(2)
        finally:
            hour.scale_hour, pw.connect, parallel.scale_hours = real_scale_hour, real_connect, real_parallel
        assert got == [want] * 3, got       # Both hours in turn, then one by a worker.

def test_step_01_is_redone_when_prepared_pwb_was_made_from_other_settings():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        step = load_step_02(Path(d), 'area')
        step.seed_dir.mkdir()
        (step.seed_dir / 'seed.pwb').write_text('seed')
        runs = []
        def prepare(s):
            runs.append(s.mode)
            s.pw_fp.write_text('prepared')
            s.stamp_fp.write_text(json.dumps(seed.prep_stamp(s)))
        real, seed.prepare = seed.prepare, prepare
        changes_now = lambda: seed.prepared_changes(step.seed_settings())
        prepare_if_needed = lambda: seed.prepare_if_needed(step.seed_settings(), step.out_dir)
        try:
            with contextlib.redirect_stdout(io.StringIO()) as out:
                assert changes_now() == ['no Prepared_Settings.json records what it was made from']
                step.check_inputs()                             # An old Prepared.pwb without a record: a warning only.
                prepare_if_needed()                             # ...but step 01 redoes it.
                assert runs == ['area'] and changes_now() == []
                prepare_if_needed()                             # The same settings: skipped.
                assert runs == ['area']
                step.check_inputs()
                (step.out_dir / 'h1.pwb').write_text('')
                step.run['mode'] = 'topology'                  # Switching modes is one line in settings.toml.
                changes = changes_now()
                assert any(c.startswith("mode: 'area' -> 'topology'") for c in changes) and any(c.startswith('epcs') for c in changes)
                try:
                    step.check_inputs()                         # Scale alone on a stale Prepared.pwb: stops.
                    assert False
                except SystemExit as e:
                    assert 'other settings' in str(e)
                prepare_if_needed()
                assert runs == ['area', 'topology'] and changes_now() == []
                assert '1 hours in' in out.getvalue()           # The hours scaled from the old one are pointed out.
                prep.SHUNT_VLOW = 0.9                           # A [prep] setting...
                assert any(c.startswith('prep:') for c in changes_now())
                prep.SHUNT_VLOW = 0.92
                (step.seed_dir / 'seed.pwb').write_text('a new seed')    # ...or the seed changed.
                assert any(c.startswith('seed:') for c in changes_now())
        finally:
            seed.prepare = real

def test_step_01_is_redone_when_an_epc_is_replaced_under_the_same_name():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        s = seed_files(Path(d), 'topology')
        s.pw_fp.write_text('')
        s.stamp_fp.write_text(json.dumps(seed.prep_stamp(s)))
        assert seed.prepared_changes(s) == []
        (s.gv_dir / 'h1.epc').write_text('a new export of the same hour')
        changes = seed.prepared_changes(s)
        assert len(changes) == 1 and changes[0].startswith('epcs: 1 ') and 'h1.epc' in changes[0]
        old = seed.prep_stamp(s)
        old['epcs'] = ['h1.epc']                            # A record from before sizes and times: redone once.
        s.stamp_fp.write_text(json.dumps(old))
        assert len(seed.prepared_changes(s)) == 1

def test_step_01_deletes_the_old_files_only_once_it_can_start():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        s = seed_files(Path(d))
        (s.seed_dir / 'seed.pwb').unlink()
        old = (s.pw_fp, s.stamp_fp, s.pvqv_fp)
        for fp in old:
            fp.write_text('{}')
        def redo():
            try:
                seed.prepare_if_needed(s, Path(d))
                assert False
            except (SystemExit, pw.SimAutoError) as e:
                return str(e)
        def no_seat():
            raise pw.SimAutoError('no free SimAuto seat')
        def does_not_open(*args):
            raise SystemExit('the seed does not open')
        real_connect, real_open = pw.connect, pw.open_case
        try:
            with contextlib.redirect_stdout(io.StringIO()):
                assert 'No PowerWorld PWB' in redo() and all(fp.exists() for fp in old)
                (s.seed_dir / 'seed.pwb').write_text('seed')
                pw.connect = no_seat
                assert 'no free' in redo() and all(fp.exists() for fp in old)
                pw.connect, pw.open_case = FakeSimAuto, does_not_open
                assert 'does not open' in redo() and not any(fp.exists() for fp in old)     # Nothing stale left behind.
        finally:
            pw.connect, pw.open_case = real_connect, real_open

def test_step_02_refuses_pvqv_left_by_an_older_seed():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        step = load_step_02(Path(d), 'area')
        step.seed_settings().pvqv_fp.write_text('')
        step.run.update(use_pvqv=True, compute_pvqv=False)
        with contextlib.redirect_stdout(io.StringIO()):
            try:
                step.check_inputs()
                assert False
            except SystemExit as e:
                assert 'compute_pvqv = true' in str(e)
            step.run['compute_pvqv'] = True
            step.check_inputs()

def test_the_progress_bar_reads_each_hours_stage_from_its_console():
    with tempfile.TemporaryDirectory() as d:
        fp = Path(d) / 'h1_Console.txt'
        assert parallel.hour_progress(fp) == (0, 'starting')                     # No console yet.
        lines = ['=== h1.epc ===', 'Seed gen 200 / load 200 MW; target gen 200 / load 300 MW']
        fp.write_text('\n'.join(lines))
        assert parallel.hour_progress(fp) == (0, 'planning')
        lines += ['Main scaling: 0 -> 25 of 100: solved', 'Main scaling: 25 -> 75 of 100: diverged, halving']
        fp.write_text('\n'.join(lines))
        assert parallel.hour_progress(fp) == (parallel.MAIN_SHARE * 75 // 100, 'Main scaling')
        lines += ['Balance 1 (main scaling at 50 of 100): 0 -> 100 of 100: solved']        # A midrun balance.
        fp.write_text('\n'.join(lines))
        assert parallel.hour_progress(fp) == (parallel.MAIN_SHARE * 50 // 100, 'Balance 1')
        lines += ['Main scaling: 50 -> 100 of 100: solved', 'Main scaling: done', 'Final balance 2: 0 -> 100 of 100: solved']
        fp.write_text('\n'.join(lines))
        assert parallel.hour_progress(fp) == (parallel.MAIN_SHARE, 'Final balance 2')

def test_the_progress_bar_follows_a_real_console():
    gen, load = swing_case()
    epc_gen = gens([('e1', 1, '1', 'Closed', 'GT', 1500.0, 5000.0, 0.0), ('e2', 1, '2', 'Closed', 'HY', 1500.0, 5000.0, 0.0)]).assign(BusNum=[1, 2], MW=0.0, NomkV=230.0, BusName='b')
    epc_load = loads([('e1', 1, 'Closed', 3000.0, 0.0, 0.0, 30.0)]).assign(BusNum=3, NomkV=230.0, BusName='b')
    console = io.StringIO()
    with saved_settings(), tempfile.TemporaryDirectory() as d, contextlib.redirect_stdout(console):
        step = load_step_02(Path(d), 'area')
        step.run['balance_swing'] = True
        balance.BALANCE_TRIGGER_MW = 100.0
        sa = CaseSimAuto({'h1.epc': (epc_gen, epc_load), 'Prepared.pwb': (gen, load)}, slack=[99])
        sa.bad = {'1'}
        hour.scale_hour(sa, step.gv_dir / 'h1.epc', step.out_dir / 'h1.pwb', step.hour_settings())
        lines = console.getvalue().splitlines()
        fp = Path(d) / 'h1_Console.txt'
        seen = []
        for n in range(len(lines) + 1):
            fp.write_text('\n'.join(lines[:n]))
            seen.append(parallel.hour_progress(fp))
    stages = {stage for _, stage in seen}
    assert {'Main scaling', 'Balance 1', 'Make-up', 'Final balance 1'} <= stages, stages
    assert seen[-1] == (parallel.MAIN_SHARE, 'Final balance 1'), seen[-1]

def big_error_worker(gv_fp, out_fp, console_fp, s, workers, conn):
    """parallel._worker() for an hour which fails with an error text larger than a pipe's buffer (h1), or dies unheard (others)."""
    if gv_fp.stem == 'h1':
        conn.send((None, 'x' * 5_000_000))
        conn.close()
    else:
        raise SystemExit(3)

def test_parallel_hours_read_a_long_error_and_notice_a_dead_process():
    with tempfile.TemporaryDirectory() as d:
        s, gv_fp, out_fp = hour_files(Path(d))
        real, parallel._worker = parallel._worker, big_error_worker
        try:
            with contextlib.redirect_stdout(io.StringIO()) as out, contextlib.redirect_stderr(io.StringIO()):
                t = threading.Thread(target=parallel.scale_hours, args=([(gv_fp, out_fp), (gv_fp.with_name('h2.epc'), out_fp)], 2, s, out_fp.parent), daemon=True)
                t.start()
                t.join(60)
        finally:
            parallel._worker = real
        for p in multiprocessing.active_children():
            p.kill()
        assert not t.is_alive(), 'hung on the long error text'
    text = out.getvalue()
    assert text.count('FAILED: ') == 2 and 'h1.epc: xxx' in text and 'h2.epc: its process died (exit code 3)' in text, text[:300]

def test_scale_hours_starts_a_new_powerworld_after_a_failed_hour():
    with saved_settings(), tempfile.TemporaryDirectory() as d, contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
        step = load_step_02(Path(d), 'area')
        for h in ('h2', 'h3', 'h4'):
            (step.gv_dir / f'{h}.epc').write_text('')
        connected, ran = [], []
        step.RECONNECT_WAITS = (0, 0)
        def connect():
            connected.append(1)
            if len(connected) in (2, 3, 4, 6):
                raise pw.SimAutoError('no free SimAuto seat')       # Every try for h2, which costs that hour only.
            return len(connected)
        def scale_hour(sa, gv_fp, out_fp, s):
            ran.append((gv_fp.stem, sa))
            if gv_fp.stem == 'h1':
                raise RuntimeError('RPC server unavailable')
        real, pw.connect, hour.scale_hour = (pw.connect, hour.scale_hour), connect, scale_hour
        try:
            step.scale_hours(1)
        finally:
            pw.connect, hour.scale_hour = real
    assert ran == [('h1', 1), ('h3', 5), ('h4', 5)], ran

def test_merge_carries_on_past_a_damaged_log():
    with saved_settings(), tempfile.TemporaryDirectory() as d, contextlib.redirect_stdout(io.StringIO()) as out:
        step = load_step_02(Path(d), 'area')
        runs = pd.DataFrame({'Run': ['main'], 'Swing MW After': [1.0]}).reindex(columns=hour_log.RUN_COLUMNS)
        for h in ('h1', 'h2'):
            pw.write_excel(step.out_dir / f'{h}_Log.xlsx', {'runs': runs})
        pw.write_excel(step.out_dir / 'h3_Log.xlsx', {'runs': runs, 'exceptions': pd.DataFrame({'Odd': [1]})})     # Opens, but isn't a log.
        fp = step.out_dir / 'h2_Log.xlsx'
        fp.write_bytes(fp.read_bytes()[:fp.stat().st_size // 2])
        hours = pd.read_excel(step.merge(step.out_dir), sheet_name='hours')
    assert hours['Hour'].tolist() == ['h1', 'h2', 'h3'] and hours['Status'].tolist() == ['ok', 'unreadable log', 'unreadable log'], hours
    assert 'could not read h2_Log.xlsx' in out.getvalue()

def test_write_excel_leaves_the_old_workbook_when_it_fails():
    with tempfile.TemporaryDirectory() as d:
        fp = Path(d) / 'h1_Log.xlsx'
        pw.write_excel(fp, {'a': pd.DataFrame({'x': [1]})})
        bad: Any = {'a': pd.DataFrame({'x': [2]}), 'b': None}
        try:
            pw.write_excel(fp, bad)
            assert False
        except AttributeError:
            pass
        assert [f.name for f in Path(d).iterdir()] == ['h1_Log.xlsx'] and pd.read_excel(fp)['x'].tolist() == [1]

@contextlib.contextmanager
def step_01(mode='area', slack=(99,), **changes):
    """(settings, sa, printed) ready for seed.prepare() on two_cases()' seed, without the steps the fakes don't support."""
    with saved_settings(), tempfile.TemporaryDirectory() as d, contextlib.redirect_stdout(io.StringIO()) as out:
        s = seed_files(Path(d), mode, **{'compute_pvqv': False, 'adjust_seed_shunts': False, 'gen_terminal_voltage_control': False, **changes})
        gen, load = two_cases()
        sa = CaseSimAuto({'seed.pwb': (gen.assign(ID='1'), load)}, slack=slack)
        real, pw.connect = pw.connect, lambda: sa
        try:
            yield s, sa, out
        finally:
            pw.connect = real

def test_giant_swing_goes_on_a_main_island_bus():
    for swing_bus, slack, want in (('slack', (1, 99), 99), (99, (1, 99), 99), ('max_fault_duty', (1, 99), 99),
                                   ('slack', (1,), None), ('max_fault_duty', (98,), None), (1, (1, 99), None), (12345, (1, 99), None)):
        with step_01(slack=slack, create_giant_swing=True, swing_bus=swing_bus) as (s, sa, _):
            sa.islands = {1: '2'}                       # A live second island, its slack bus listed first.
            if slack == (98,):
                sa.islands = {1: '2', 3: '2', 99: '2'}      # No bus in the main island.
            used = []
            class Done(Exception):
                pass
            def create(SimAuto, bus):
                used.append(bus)
                raise Done
            real = prep.create_giant_swing, prep.get_fault_duty
            prep.create_giant_swing = create
            prep.get_fault_duty = lambda SimAuto: pd.DataFrame({'BusNumber': [1, 99, 3], 'MVA': [900.0, 500.0, 100.0]})
            try:
                seed.prepare(s)
                assert False
            except Done:
                assert used == [want], (swing_bus, used)
            except SystemExit as e:
                assert want is None and 'main island' in str(e), (swing_bus, e)
            finally:
                prep.create_giant_swing, prep.get_fault_duty = real

def test_step_01_runs_the_conversion_after_agc_off_and_before_pvqv_and_the_giant_swing():
    names = ('disable_area_agc', 'convert_loads_to_constant_power', 'get_pvqv', 'create_giant_swing')
    calls = []
    real = {name: getattr(prep, name) for name in names}
    def spy(name):
        result = {'convert_loads_to_constant_power': {}}.get(name, pd.DataFrame())
        return lambda *a: calls.append(name) or result
    try:
        for name in names:
            setattr(prep, name, spy(name))
        with step_01(compute_pvqv=True, create_giant_swing=True) as (s, _, _):
            seed.prepare(s)
            assert s.pw_fp.exists() and s.pvqv_fp.exists()
    finally:
        for name, f in real.items():
            setattr(prep, name, f)
    assert calls == list(names)

class TopoSimAuto(CaseSimAuto):
    """CaseSimAuto for topology mode's step 01: blank where a gen/load field isn't given, branches {ObjectID: status} per case.
    Loads it creates are only listed (Created in the saved case): they are gone when a case is opened."""
    def __init__(self, cases, branches, slack=()):
        super().__init__(cases, slack)
        self.branches = branches

    def OpenCase(self, fp):
        self.branch, self.created = dict(self.branches[Path(fp).name]), []
        return super().OpenCase(fp)

    def RunScriptCommand(self, command):
        if command.startswith('SaveData("'):
            Path(command.split('"')[1]).write_text('<SUBDATA Bus>')
        return super().RunScriptCommand(command)

    def ChangeParametersMultipleElementRect(self, table, fields, rows):
        if table == 'Load' and self.CreateIfNotFound:
            self.created += [dict(zip(fields, row)) for row in rows]
            return ('',)
        if table == 'Branch':       # Written by ObjectID, created by Circuit.
            self.branch.update({r.get('ObjectID', r.get('Circuit')): r['Status'] for r in (dict(zip(fields, row)) for row in rows)})
        return super().ChangeParametersMultipleElementRect(table, fields, rows)

    def SaveCase(self, fp, case_format, overwrite):
        result = super().SaveCase(fp, case_format, overwrite)
        self.saved[saved_name(fp)].update(Branch=dict(self.branch), Created=list(self.created))
        self.cases[saved_name(fp)] = self.base['Gen'], self.table('Load')
        self.branches[saved_name(fp)] = dict(self.branch)
        return result

    def GetParametersMultipleElementRect(self, table, fields, filter_group):
        if table == 'Branch':
            lines = {} if "= 'Transformer'" in filter_group else self.branch
            return ('', [[{'ObjectID': k, 'Circuit': k, 'Status': v, 'BranchDeviceType': 'Breaker' if k == 'new' else 'Line'}.get(f, '')
                          for f in fields] for k, v in lines.items()])
        if table in self.base:
            return ('', self.table(table).reindex(columns=fields).fillna('').astype(str).values.tolist())
        return super().GetParametersMultipleElementRect(table, fields, filter_group)

def test_step_01_topology_mode_runs_to_the_end():
    gen, load = two_cases()
    x1, x2 = (loads([(name, 1, 'Closed', 10.0, 0.0, 0.0, 1.0)]).assign(BusNum=bus, NomkV=230.0, BusName='b') for name, bus in (('x1', 1), ('x2', 2)))
    cases = {'seed.pwb': (gen, load), 'h1.epc': (gen, pd.concat([load, x1])), 'h2.epc': (gen, pd.concat([load, x1, x2]))}
    branches = {'seed.pwb': {'a': 'Closed', 'b': 'Open'}, 'h1.epc': {'a': 'Open', 'b': 'Closed', 'new': 'Closed'}, 'h2.epc': {}}
    with step_01('topology', create_giant_swing=False) as (s, _, _):
        (s.gv_dir / 'h2.epc').write_text('')
        sa = TopoSimAuto(cases, branches, slack=(99,))
        pw.connect = lambda: sa                     # step_01() puts the real one back.
        seed.prepare(s)
        assert list(sa.saved) == ['01_create_missing_elements.pwb', '02_fix_transformer_taps.pwb', '03_set_branch_statuses.pwb',
                                  '04_convert_loads.pwb', '05_disable_area_agc.pwb', 'Prepared.pwb']
        assert s.dummy_bus_fp.read_text() == '<SUBDATA BusRenumber>' and seed.prepared_changes(s) == []
        log = pd.read_excel(s.prepared_dir / 'Prepared_Log.xlsx', sheet_name=None)
    assert [row['SMW'] for row in sa.saved['01_create_missing_elements.pwb']['Created']] == ['10.0']    # The first EPC's x1.
    prepared = sa.saved['Prepared.pwb']
    assert prepared['Branch'] == {'a': 'Open', 'b': 'Closed', 'new': 'Closed'}      # The first EPC's statuses; a created branch's whatever its type.
    assert [(row['BusNum'], row['Status'], row['SMW']) for row in prepared['Created']] == [('1', 'Open', '0'), ('2', 'Open', '0')]    # Every EPC's XN loads.
    assert prepared['Load'].loc['l1', 'DistStatus'] == 'Open' and len(log['branch_st_targets']) == 3 and len(log['distgen_loads']) == 2

def test_step_01_topology_mode_stops_at_an_unsolved_seed_and_or_one_unsolved_by_the_new_elements():
    calls = []
    class Reached(Exception):
        pass
    def create(SimAuto, gv, case):
        pw.set_df(SimAuto, 'Branch', pd.DataFrame({'ObjectID': ['t1']}), ['ObjectID'])
        return {'LineShunt': 'created'}
    def shunts(SimAuto, created):
        calls.append(created)
        raise Reached
    fakes = {'create_dummy_bus_aux': lambda *a: calls.append('aux'), 'open_gv_case': lambda *a: None, 'get_case_data': lambda *a: {},
             'create_missing_elements': create, 'fix_transformer_taps': lambda *a: pd.DataFrame(), 'set_created_line_shunts': shunts}
    real = {name: getattr(topology, name) for name in fakes}
    try:
        for name, f in fakes.items():
            setattr(topology, name, f)
        with step_01("topology") as (s, sa, _):
            sa.diverged = lambda: True
            try:
                seed.prepare(s)
                assert False
            except SystemExit as e:
                assert 'The seed case does not solve' in str(e) and calls == []
        for bad, want in (({'t1'}, ['aux']), ((), ['aux', 'created'])):
            calls.clear()
            with step_01("topology") as (s, sa, _):
                sa.bad = set(bad)
                try:
                    seed.prepare(s)
                    assert False
                except SystemExit as e:
                    assert bad and 'missing elements' in str(e), e
                except Reached:
                    assert not bad
                assert calls == want, calls
    finally:
        for name, f in real.items():
            setattr(topology, name, f)

def test_workers_read_the_settings_the_run_started_with():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        step = load_step_02(Path(d), 'area')
        (step.gv_dir / 'h2.epc').write_text('')
        step.settings_text = '[area]\ncommit_max_cf = 0.5\n'       # What the run read; settings.toml says otherwise by now.
        seen = []
        def one_worker(*args):
            with saved_settings():
                load_step_02_module()       # As a spawned worker re-imports it.
                seen.append(area_gen.COMMIT_MAX_CF)
        real, parallel.scale_hours = parallel.scale_hours, one_worker
        try:
            with contextlib.redirect_stdout(io.StringIO()):
                step.scale_hours(2)
        finally:
            parallel.scale_hours = real
        assert seen == [0.5] and step.SETTINGS_ENV not in os.environ, seen

def test_merge_keeps_ids_as_text():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        step = load_step_02(Path(d), 'topology')
        only = pd.DataFrame([['Gen', 'g1', 5, 'b', '01', 3.0], ['Load', 'l1', 6, 'b', 'NA', 4.0]], columns=topology.EPC_ONLY_COLUMNS)
        pw.write_excel(step.out_dir / 'h1_Log.xlsx', {'epc_only': only, 'runs': pd.DataFrame({'Run': ['main'], 'Swing MW After': [1.0]})})
        with contextlib.redirect_stdout(io.StringIO()):
            merged = pd.read_excel(step.merge(step.out_dir), sheet_name='epc_only', dtype=object, keep_default_na=False)
    assert merged['ID'].tolist() == ['01', 'NA'] and merged['MW'].tolist() == [3, 4], merged

def test_save_case_never_leaves_half_a_case_under_its_name():
    class Saver(FakeSimAuto):
        dies = False
        def SaveCase(self, fp, case_format, overwrite):
            Path(fp).write_text('half' if self.dies else 'whole')
            return ('died',) if self.dies else ('',)
    with tempfile.TemporaryDirectory() as d, contextlib.redirect_stdout(io.StringIO()) as out:
        fp, sa, real = Path(d) / 'h1.pwb', Saver(), os.replace
        sa.dies = True
        try:
            pw.save_case(sa, fp)
            raise AssertionError('no error')
        except pw.SimAutoError:
            assert not fp.exists()
        sa.dies = False
        pw.save_case(sa, fp)
        assert [f.name for f in Path(d).iterdir()] == ['h1.pwb'] and fp.read_text() == 'whole'
        fp.unlink()
        def locked(*args):
            raise PermissionError('in use')
        os.replace = locked
        try:
            pw.save_case(sa, fp)            # The rename fails: saved under its own name instead.
        finally:
            os.replace = real
        assert fp.read_text() == 'whole' and 'could not rename' in out.getvalue()
