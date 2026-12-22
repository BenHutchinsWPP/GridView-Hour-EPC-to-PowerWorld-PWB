"""
Tests for one area-mode hour under the shipped settings.toml values (copied here as text), and for the hour rules in
create_case which nothing else pinned: its log, load check, final balance, case format, pvqv and gen pretest. Needs no PowerWorld.
    python tests/test_hour.py      (all tests: python tests/run.py [name part])
"""
import contextlib
import io
import tempfile
from typing import Any
from pathlib import Path
import pandas as pd
from helpers import gens, load_step_02, loads, saved_settings
from test_steps import CaseSimAuto, area_hour_case
from Scripts import pw, scale, settings, area

SHIPPED = '''
[run]
case_format = "PWB24"
create_giant_swing = false
compute_pvqv = false
[area]
commit_max_cf = 0.94
load_unit_types = ["MP"]
manual_unit_types = ["DC"]
netted_gen_ids = ["DG"]
balance_tol_mw = 25.0
'''

def hour_tables(pump):
    """(PWB, EPC) as (gen, load) tables: area 1 has a swing, thermal, hydro, pumps, a DC tie, a netted gen; area 2 has hydro to commit."""
    def g(rows):
        df = gens([r[:8] for r in rows]).assign(MW=0.0, NomkV=230.0, BusName='b')
        df['BusNum'] = [r[8] for r in rows]
        return df
    def ld(smw, smvar):
        rows = [('l1', 1, 'Closed', smw[0], 0.0, 0.0, smvar[0]), ('n1', 1, 'Closed', smw[1], 0.0, 0.0, smvar[1]),
                ('l2', 2, 'Closed', smw[2], 0.0, 0.0, smvar[2])]
        return loads(rows).assign(BusNum=[10, 11, 12], NomkV=230.0, BusName='b', AGC=['YES', 'NO', 'YES'], DistMWInput=0.0,
                                  DistMvarInput=0.0, DistStatus='Open')
    pwb = g([('s1', 1, '1', 'Closed', 'GT', 300.0, 900.0, 50.0, 1), ('t1', 1, '1', 'Closed', 'GT', 400.0, 1000.0, 0.0, 2),
             ('h1', 1, '1', 'Closed', 'HY', 200.0, 500.0, 0.0, 3), ('p1', 1, '1', 'Closed', pump, -50.0, 0.0, -200.0, 4),
             ('p2', 1, '1', 'Closed', 'MP', -20.0, 0.0, -200.0, 5), ('dc', 1, '1', 'Closed', 'DC', 100.0, 500.0, -500.0, 6),
             ('i1', 1, '1', 'Closed', 'GT', 30.0, 100.0, 0.0, 7), ('t2', 2, '1', 'Closed', 'ST', 800.0, 1000.0, 0.0, 8),
             ('b2', 2, '2', 'Open', 'HY', 0.0, 100.0, 0.0, 9), ('b3', 2, '2', 'Open', 'HY', 0.0, 50.0, 0.0, 13)])
    epc = g([('s1', 1, '1', 'Closed', 'GT', 350.0, 900.0, 50.0, 1), ('t1', 1, '1', 'Closed', 'GT', 500.0, 1000.0, 0.0, 2),
             ('h1', 1, '1', 'Closed', 'HY', 300.0, 500.0, 0.0, 3), ('p1', 1, '1', 'Closed', 'MP', -80.0, 0.0, -200.0, 4),
             ('dc', 1, '1', 'Closed', 'DC', 100.0, 500.0, -500.0, 5), ('d1', 1, 'DG', 'Closed', 'GT', 40.0, 50.0, 0.0, 70),
             ('t2', 2, '1', 'Closed', 'ST', 820.0, 1000.0, 0.0, 8), ('u2', 2, '1', 'Closed', 'HY', 92.0, 100.0, 0.0, 71)])
    return (pwb, ld((900.0, 60.0, 800.0), (90.0, 0.0, 30.0))), (epc, ld((1150.0, 75.0, 900.0), (115.0, 0.0, 33.0)))

def shipped_hour(folder, extra='', pump='MP', bad=()):
    """(sa, sheets) of one hour made with SHIPPED (+ `extra` settings text); `bad`: bus numbers, as text, which diverge."""
    pwb, epc = hour_tables(pump)
    step = load_step_02(folder, 'area')
    fp = folder / 'shipped.toml'
    fp.write_text(SHIPPED + extra)
    step.run = settings.load(fp)
    sa = CaseSimAuto({'h1.epc': epc, 'Prepared.pwb': pwb}, slack=[1])
    sa.bad, sa.islands, sa.losses = set(bad), {7: '2'}, {1: 30.0, 2: 10.0}
    with contextlib.redirect_stdout(io.StringIO()):
        step.create_case(sa, step.gv_dir / 'h1.epc', step.out_dir / 'h1.pwb')
    return sa, pd.read_excel(step.out_dir / 'h1_Log.xlsx', sheet_name=None)

def group(sheets, area_number, name) -> Any:
    """One row of the areas sheet."""
    df = sheets['areas']
    return df[(df['AreaNumber'] == area_number) & (df['Group'] == name)].iloc[0]

def note(sheets, area_number, name):
    text = group(sheets, area_number, name)['Note']
    return '' if pd.isna(text) else str(text)

def test_shipped_settings_hour_end_to_end():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        sa, sheets = shipped_hour(Path(d))
    targets = {(a, g): group(sheets, a, g)['Target MW'] for a, g in
               [(1, 'Load'), (1, 'Thermal'), (1, 'Hydro'), (2, 'Load'), (2, 'Thermal'), (2, 'Hydro')]}
    assert targets == {(1, 'Load'): 1190.0, (1, 'Thermal'): 500.0, (1, 'Hydro'): 300.0, (2, 'Load'): 900.0,
                       (2, 'Thermal'): 820.0, (2, 'Hydro'): 92.0}, sheets['areas']
    assert group(sheets, 1, 'Load')['Final MW'] == 1190.0, sheets['areas']
    assert sheets['runs']['Run'].tolist() == ['prebalance', 'main'], sheets['runs']        # Swing within 25 MW of its EPC MW: no final balance.
    assert abs(sheets['runs']['Swing MW After'].iloc[-1] - 362.1) < 0.05, sheets['runs']
    out = sa.saved['h1.pwb']
    assert ('Gen', '1') not in sa.applied                                                   # The swing was never written.
    assert abs(out['Gen'].loc['p1', 'MWSetPoint'] + 80.0) < 1e-6 and abs(out['Gen'].loc['p2', 'MWSetPoint'] + 18.97) < 0.01
    assert out['Gen'].loc['dc', 'MWSetPoint'] == 100.0 and out['Load'].loc['n1', 'SMW'] == 75.0
    assert out['Gen'].loc['i1', 'Status'] == 'Open'
    assert out['Gen'].loc['b2', 'Status'] == 'Closed' and out['Gen'].loc['b3', 'Status'] == 'Open'   # 92 <= 0.94 x 100 (at 0.90 b3 comes on too).
    n = note(sheets, 1, 'Load')
    for text in ('non-conforming set to EPC: 75.0 MW', 'load units (MP) set to EPC: 80.0 MW (1)', 'EPC gens (DG) netted from load: 40.0 MW (1)'):
        assert text in n, n
    assert not sheets['areas']['Note'].fillna('').str.contains('unexplained').any(), sheets['areas']

def test_shipped_settings_hour_makes_up_a_diverging_gen():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        sa, sheets = shipped_hour(Path(d), bad=('3',))
    out = sa.saved['h1.pwb']
    assert out['Gen'].loc['h1', 'MWSetPoint'] == 200.0, out['Gen']                          # Stays where it was.
    assert abs(group(sheets, 1, 'Hydro')['Not Reached MW'] - 98.41) < 0.01, sheets['areas']
    assert abs(group(sheets, 1, 'Thermal')['Make-up MW'] - 98.41) < 0.01, sheets['areas']
    assert sheets['runs']['Run'].iloc[-1] == 'makeup', sheets['runs']
    ex = sheets['exceptions']
    assert (ex[ex['ObjectID'] == 'h1']['Reason'] == 'main: Diverged during scaling').any(), ex

def test_a_load_unit_decided_by_key_counts_as_load_to_the_end_of_the_hour():
    # The pump is coded GT in the PWB and MP in the EPC only: with gen_types_from_pwb off, the EPC's code makes it a load unit.
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        _, base = shipped_hour(Path(d))
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        _, keyed = shipped_hour(Path(d), extra='gen_types_from_pwb = false\n', pump='GT')
    pd.testing.assert_frame_equal(keyed['areas'], base['areas'])
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        _, bad = shipped_hour(Path(d), extra='gen_types_from_pwb = false\n', pump='GT', bad=('4',))
    row = group(bad, 1, 'Load')
    assert row['Not Reached MW'] == 30 and row['Make-up MW'] == 30 and row['Final MW'] == 1190.0, bad['areas']
    ex = bad['exceptions']
    assert (ex[ex['ObjectID'] == 'p1']['Group'] == 'Load unit').any(), ex
    makeup = bad['runs'][bad['runs']['Run'] == 'makeup']['Note'].str.cat()
    assert 'load asked +30 MW, placed +30 MW' in makeup, bad['runs']

def test_an_island_unit_that_stays_on_is_left_out_of_the_ledger():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        _, sheets = shipped_hour(Path(d), bad=('7',))
    n = note(sheets, 1, 'Thermal')
    assert 'turned off: 30.0 MW, of which 30.0 MW stayed on' in n and 'unexplained' not in n, n
    assert group(sheets, 1, 'Thermal')['Not Reached MW'] == 0, sheets['areas']
    assert 'makeup' not in sheets['runs']['Run'].tolist(), sheets['runs']

def run_hour(prepare=None, patch=None):
    """(sa, step, sheets, printed) of test_steps.area_hour_case() with `prepare(step)` run first and `patch` = (object, name, value) set and restored."""
    with saved_settings(), tempfile.TemporaryDirectory() as d, contextlib.redirect_stdout(io.StringIO()) as out:
        step = load_step_02(Path(d), 'area')
        sa = area_hour_case()
        if prepare:
            prepare(step)
        saved = [(o, n, getattr(o, n)) for o, n, _ in patch or []]
        for o, n, v in patch or []:
            setattr(o, n, v)
        try:
            step.create_case(sa, step.gv_dir / 'h1.epc', step.out_dir / 'h1.pwb')
        finally:
            for o, n, v in saved:
                setattr(o, n, v)
        sheets = pd.read_excel(step.out_dir / 'h1_Log.xlsx', sheet_name=None)
    return sa, step, sheets, out.getvalue()

def test_step_02_scales_on_when_the_plan_log_cannot_be_written():
    real, calls = pw.write_excel, []
    def locked(fp, sheets):
        calls.append(fp)
        if len(calls) == 1:
            raise PermissionError(fp)
        return real(fp, sheets)
    sa, _, sheets, printed = run_hour(patch=[(pw, 'write_excel', locked)])
    assert 'h1.pwb' in sa.saved and 'main' in sheets['runs']['Run'].tolist(), sheets['runs']
    assert 'WARNING: could not write h1_Log.xlsx' in printed, printed

def test_step_02_scales_on_when_the_load_check_raises():
    def boom(*args):
        raise ValueError('no loads')
    sa, _, sheets, printed = run_hour(patch=[(area, 'warn_unconverted_loads', boom)])
    assert 'h1.pwb' in sa.saved and 'main' in sheets['runs']['Run'].tolist()
    assert 'could not check the loads' in printed, printed

def test_step_02_keeps_the_hour_when_balance_swing_itself_raises():
    def boom(*args, **kwargs):
        raise RuntimeError('boom')
    sa, _, sheets, printed = run_hour(patch=[(area, 'balance_swing', boom)])
    assert 'h1.pwb' in sa.saved and sheets['runs']['Run'].iloc[-1] == 'balance', sheets['runs']
    assert "failed: RuntimeError('boom')" in sheets['runs']['Note'].iloc[-1], sheets['runs']
    assert 'WARNING: final balance failed' in printed, printed

def test_step_02_saves_in_the_case_format_asked_for():
    formats = []
    class Recording(CaseSimAuto):
        def SaveCase(self, fp, case_format, overwrite):
            formats.append(case_format)
            return super().SaveCase(fp, case_format, overwrite)
    def prepare(step):
        step.run['case_format'] = 'PWB24'
    with saved_settings(), tempfile.TemporaryDirectory() as d, contextlib.redirect_stdout(io.StringIO()):
        step = load_step_02(Path(d), 'area')
        prepare(step)
        base = area_hour_case()
        sa = Recording(base.cases, slack=[99])
        step.create_case(sa, step.gv_dir / 'h1.epc', step.out_dir / 'h1.pwb')
    assert formats == ['PWB24'], formats

def test_step_02_hands_pvqv_to_the_main_scaling_only():
    given, real = [], scale.iterate_to_gen_load_targets
    def spy(SimAuto, targets, pvqv=None, *args, **kwargs):
        given.append(pvqv is not None)
        return real(SimAuto, targets, None, *args, **kwargs)
    def prepare(step):
        step.run['use_pvqv'] = True
        step.pvqv_fp.write_text('Number\n1\n')
    run_hour(prepare, [(scale, 'iterate_to_gen_load_targets', spy)])
    assert given[0] and len(given) >= 2 and not any(given[1:]), given      # The later ones are corrections.

def test_step_02_excludes_gens_that_fail_their_pretest():
    def prepare(step):
        step.run['pretest_gens'] = True
    fake = lambda fp, df: df.assign(Success=[i != 'g1' for i in df.index])
    _, _, sheets, _ = run_hour(prepare, [(scale, 'test_gen_targets_parallel', fake)])
    ex = sheets['exceptions']
    assert (ex[ex['ObjectID'] == 'g1']['Reason'] == 'main: Individual Gen Test Diverged').any(), ex

if __name__ == '__main__':
    tests = [f for name, f in dict(globals()).items() if name.startswith('test_')]
    for test in tests:
        test()
    print(f'{len(tests)} tests passed.')
