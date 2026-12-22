"""
Tests for Scripts/hydro.py: the priority file, the unit choice and the packing inside the area plan. Needs no PowerWorld.
    python tests/test_hydro.py      (all tests: python tests/run.py hydro)
"""
import contextlib
import io
import json
import tempfile
from pathlib import Path
import pandas as pd
from helpers import gens, load_step_02, loads, saved_settings
from Scripts import area, hydro, settings

def _share(target, cap, picked):
    return target / sum(cap[i] for i in picked)

def test_hydro_choose_packs_equal_units_near_the_target():
    cap = [100.0] * 20
    picked = hydro.choose(1000.0, cap)          # 20 units at 50%: 11 units at 91%, not 12 at 83%.
    assert picked == list(range(11)) and abs(_share(1000.0, cap, picked) - 1000 / 1100) < 1e-12

def test_hydro_choose_skips_a_big_unit_that_would_run_alone_at_low_output():
    cap = [800.0, 100.0, 100.0, 100.0, 100.0, 700.0, 100.0, 100.0]
    picked = hydro.choose(270.0, cap)           # The 800 MW unit alone would be at 34%: three 100s at 90% instead.
    assert picked == [1, 2, 3] and abs(_share(270.0, cap, picked) - 0.9) < 1e-12
    picked = hydro.choose(1300.0, cap)          # The 800 plus four 100s, the 700 skipped (68%), two more 100s: 93%.
    assert picked == [0, 1, 2, 3, 4, 6, 7] and abs(_share(1300.0, cap, picked) - 1300 / 1400) < 1e-12

def test_hydro_choose_falls_back_to_priority_order_when_nothing_fits_the_band():
    assert hydro.choose(50.0, [100.0, 100.0]) == [0]                # 50%: below unit_min, but the target is carried.
    assert hydro.choose(190.0, [100.0, 100.0]) == [0, 1]            # 95%: every unit is needed.

def test_hydro_choose_leaves_priority_order_when_it_lands_outside_the_band():
    assert hydro.choose(700.0, [100.0, 100.0, 800.0]) == [2]         # The 800 alone at 88%, not all three at 70%.
    assert hydro.choose(400.0, [800.0, 600.0, 300.0]) == [1]         # The 600 alone at 67%, not the 800 + 300 at 36%.
    assert hydro.choose(180.0, [100.0, 100.0, 100.0]) == [0, 1]      # In the band: priority order, untouched.

def test_hydro_choose_tries_the_first_unit_alone_too():
    assert hydro.choose(750.0, [1000.0, 100.0]) == [0]               # The 1000 alone at 75%, not both at 68%.
    assert hydro.choose(600.0, [800.0, 100.0, 100.0]) == [0]         # The 800 alone at 75%, not all three at 60%.

def test_hydro_choose_drops_units_a_later_big_one_makes_unneeded():
    assert hydro.choose(772.0, [100.0, 300.0, 600.0]) == [1, 2]      # 86%, not all three at 77%.
    assert hydro.choose(1445.0, [300.0, 800.0, 800.0]) == [1, 2]     # 90%, not all three at 76%.

def _write(d, text):
    fp = Path(d) / 'p.csv'
    fp.write_text(text)
    return fp

def test_hydro_read_priority_reads_the_four_columns_and_ignores_others():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        hydro.MODE = 'river'
        df = hydro.read_priority(_write(d, 'Name,Number of Bus,ID,Site,Priority Order,Note\n'
                                            'X,10, a ,S1,2,hi\n,,,,,\nY,11,1,S2,1,\n'))
        assert df.to_dict('records') == [{'BusNum': 10, 'ID': 'A', 'Site': 'S1', 'Priority': 2.0},
                                         {'BusNum': 11, 'ID': '1', 'Site': 'S2', 'Priority': 1.0}]

def test_hydro_read_priority_reads_an_excel_windows_csv():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        hydro.MODE = 'site'
        fp = Path(d) / 'p.csv'
        fp.write_bytes('Number of Bus,ID,Site,Priority Order\n1,1,Caf\xe9 Dam,1\n'.encode('cp1252'))
        assert hydro.read_priority(fp)['Site'].tolist() == ['Caf\xe9 Dam']

def test_hydro_read_priority_rejects_bad_files():
    head = 'Number of Bus,ID,Site,Priority Order\n'
    cases = [('Number of Bus,ID,Site\n1,1,S,\n', 'Priority Order'),
             (head + '1,1,S,1\n1,1,S,2\n', 'listed twice'),
             (head + '1,1,S,1\n2,1,S,x\n', 'must be a number'),
             (head + '1,1,S,1\n2,1,,2\n', 'blank'),
             (head + '1,1,S,1\n2,1,T,1\n', 'used twice')]          # River mode: one order for the whole file.
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        hydro.MODE = 'river'
        for text, words in cases:
            try:
                hydro.read_priority(_write(d, text))
                assert False, text
            except ValueError as e:
                assert words in str(e), (words, str(e))
        hydro.MODE = 'site'                                         # Site mode: the order restarts in each Site.
        assert len(hydro.read_priority(_write(d, head + '1,1,S,1\n2,1,T,1\n'))) == 2

def _cases(epc_mw=45.0):
    """PWB and EPC: hydro h1..h4 (buses 1-4, MWMax 100, all Closed at epc_mw in the EPC) and thermal g1 (bus 5), area 1."""
    rows = [(f'h{i}', 1, '1', 'Closed', 'HY', epc_mw, 100.0, 0.0) for i in range(1, 5)] + [('g1', 1, '1', 'Closed', 'GT', 100.0, 500.0, 0.0)]
    gen = gens(rows).assign(BusNum=[1, 2, 3, 4, 5])
    load = loads([('l1', 1, 'Closed', 300.0, 0.0, 0.0, 30.0)]).assign(BusNum=9)
    return {'Gen': gen, 'Load': load}, {'Gen': gen.copy(), 'Load': load.copy()}

def _priority(rows):
    return pd.DataFrame(rows, columns=['BusNum', 'ID', 'Site', 'Priority'])

def _hydro_totals(targets, reports):
    g = targets['Gen']
    hy = reports['area_gen'].set_index('GenType')
    return g.loc[g['GenType'] == 'Hydro', 'MWSetPoint_Target'].sum(), hy.loc['Hydro', 'Planned MW'], hy.loc['Thermal', 'Planned MW']

def test_hydro_river_mode_packs_the_area_by_priority_and_keeps_its_totals():
    epc, case = _cases()
    with saved_settings(), contextlib.redirect_stdout(io.StringIO()) as out:
        hydro.MODE = 'river'
        pr = _priority([(3, '1', 'A', 1), (1, '1', 'A', 2), (2, '1', 'B', 3), (4, '1', 'B', 4)])
        targets, reports = area.build_targets(epc, case, hydro_priority=pr)
    g = targets['Gen']
    assert g['Status_Target'].to_dict() == {'h1': 'Closed', 'h2': 'Open', 'h3': 'Closed', 'h4': 'Open', 'g1': 'Closed'}
    assert g.loc[['h1', 'h3'], 'MWSetPoint_Target'].tolist() == [90.0, 90.0] and g.loc[['h2', 'h4'], 'MWSetPoint_Target'].sum() == 0
    assert _hydro_totals(targets, reports) == (180.0, 180.0, 100.0)
    r = reports['hydro'].iloc[0]
    assert (r['Site'], r['Before Online'], r['After Online'], r['Target MW'], r['After %'], r['Flag']) == ('(river)', 4, 2, 180.0, 0.9, '')
    assert 'Hydro priority (river): 1 group(s), 4 -> 2 units online.' in out.getvalue()

def test_hydro_site_mode_keeps_each_sites_mw():
    epc, case = _cases()
    epc['Gen'].loc[epc['Gen']['ObjectID'] == 'h1', 'MWSetPoint'] = 0.0      # Site A (h1, h2) 45 MW, site B (h3, h4) 90.
    with saved_settings(), contextlib.redirect_stdout(io.StringIO()):
        hydro.MODE = 'site'
        pr = _priority([(1, '1', 'A', 2), (2, '1', 'A', 1), (3, '1', 'B', 1), (4, '1', 'B', 2)])
        targets, reports = area.build_targets(epc, case, hydro_priority=pr)
    g = targets['Gen']
    assert g.loc['h2', 'MWSetPoint_Target'] == 45.0 and g.loc['h2', 'Status_Target'] == 'Closed'     # A's first unit, at 45%.
    assert g.loc['h1', 'Status_Target'] == 'Open'
    assert g.loc['h3', 'MWSetPoint_Target'] == 90.0 and g.loc['h4', 'Status_Target'] == 'Open'
    rep = reports['hydro'].set_index('Site')
    assert rep['Target MW'].to_dict() == {'A': 45.0, 'B': 90.0} and rep.loc['A', 'Flag'] == 'outside band'
    assert _hydro_totals(targets, reports) == (135.0, 135.0, 100.0)

def test_hydro_river_mode_packs_each_area_on_its_own():
    epc, case = _cases()
    for t in (epc, case):                                   # h3, h4 in area 2: each area keeps its own Hydro MW.
        t['Gen'].loc[t['Gen']['ObjectID'].isin(['h3', 'h4']), 'AreaNumber'] = 2
    epc['Gen'].loc[epc['Gen']['ObjectID'].isin(['h3', 'h4']), 'MWSetPoint'] = [80.0, 100.0]
    epc['Load'] = pd.concat([epc['Load'], epc['Load'].assign(ObjectID='l2', AreaNumber=2, BusNum=8)])
    case['Load'] = pd.concat([case['Load'], case['Load'].assign(ObjectID='l2', AreaNumber=2, BusNum=8)])
    with saved_settings(), contextlib.redirect_stdout(io.StringIO()):
        hydro.MODE = 'river'
        pr = _priority([(3, '1', 'A', 1), (1, '1', 'A', 2), (2, '1', 'B', 3), (4, '1', 'B', 4)])
        targets, reports = area.build_targets(epc, case, hydro_priority=pr)
    g = targets['Gen']
    assert g.loc[['h1', 'h2'], 'MWSetPoint_Target'].sum() == 90.0 and g.loc[['h3', 'h4'], 'MWSetPoint_Target'].sum() == 180.0
    assert g.loc['h1', 'MWSetPoint_Target'] == 90.0 and g.loc['h2', 'Status_Target'] == 'Open'
    assert (g.loc[['h3', 'h4'], 'Status_Target'] == 'Closed').all()          # 180 MW needs both (90% each).
    assert reports['hydro'].set_index('AreaNumber')['Target MW'].to_dict() == {1: 90.0, 2: 180.0}

def test_hydro_brings_on_a_unit_offline_in_the_seed_and_the_plan():
    epc, case = _cases()
    for t in (epc, case):                                   # h4 is Open in both cases: the plan leaves it off.
        t['Gen'].loc[t['Gen']['ObjectID'] == 'h4', 'Status'] = 'Open'
    with saved_settings(), contextlib.redirect_stdout(io.StringIO()):
        hydro.MODE = 'river'
        pr = _priority([(4, '1', 'A', 1), (1, '1', 'A', 2), (2, '1', 'A', 3), (3, '1', 'A', 4)])
        targets, reports = area.build_targets(epc, case, hydro_priority=pr)
    g = targets['Gen']                                      # 135 MW: h4 first, then h1 (67.5% each, nearer 90% than one at 135%).
    assert g.loc['h4', 'Status_Target'] == 'Closed' and g.loc['h4', 'Status'] == 'Open' and g.loc['h4', 'MWSetPoint_Target'] == 67.5
    assert _hydro_totals(targets, reports)[:2] == (135.0, 135.0)

def test_hydro_off_or_no_file_changes_nothing():
    epc, case = _cases()
    with saved_settings(), contextlib.redirect_stdout(io.StringIO()):
        plain, _ = area.build_targets(*_cases())
        hydro.MODE = 'off'
        off, reports = area.build_targets(epc, case, hydro_priority=_priority([(1, '1', 'A', 1)]))
    pd.testing.assert_frame_equal(plain['Gen'], off['Gen'])
    assert reports['hydro'].empty and list(reports['hydro'].columns) == hydro.REPORT_COLUMNS

def test_hydro_leaves_unlisted_other_type_and_pumping_units_alone():
    epc, case = _cases()
    epc['Gen'].loc[epc['Gen']['ObjectID'] == 'h4', 'MWSetPoint'] = -20.0       # Pumping: its group is left as planned.
    with saved_settings(), contextlib.redirect_stdout(io.StringIO()) as out:
        hydro.MODE = 'site'
        pr = _priority([(1, '1', 'A', 1), (2, '1', 'A', 2), (3, '1', 'B', 1), (4, '1', 'B', 2), (5, '1', 'C', 1), (77, '1', 'C', 2)])
        targets, reports = area.build_targets(epc, case, hydro_priority=pr)
    g, text = targets['Gen'], out.getvalue()
    assert '1 listed unit(s) are not among the plan' in text and 'bus 77 ID 1' in text
    assert '1 listed unit(s) are not Hydro' in text and 'bus 5 ID 1' in text
    rep = reports['hydro'].set_index('Site')
    assert set(rep.index) == {'A', 'B'} and rep.loc['B', 'Flag'] == 'pumping: left as planned'
    assert g.loc['h4', 'MWSetPoint_Target'] < 0 and g.loc['h3', 'Status_Target'] == 'Closed'
    assert g.loc['h1', 'Status_Target'] == 'Closed' and g.loc['h2', 'Status_Target'] == 'Open'    # A: 90 MW on h1.

def test_hydro_settings_are_checked():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        fp = Path(d) / 's.toml'
        fp.write_text('[hydro]\nmode = "site"\nunit_target = 0.85\n')
        settings.load(fp)
        assert hydro.MODE == 'site' and hydro.UNIT_TARGET == 0.85
        for bad in ['[hydro]\nmode = "dam"\n', '[hydro]\nunit_min = 0.95\nunit_target = 0.9\n', '[hydro]\nunit_max = 1.2\n']:
            fp.write_text(bad)
            try:
                settings.load(fp)
                assert False, bad
            except ValueError as e:
                assert '[hydro]' in str(e), str(e)

def test_hydro_file_is_checked_before_any_hour():
    with saved_settings(), tempfile.TemporaryDirectory() as d:
        step = load_step_02(Path(d), 'area')
        step.pw_fp.parent.mkdir(exist_ok=True)
        step.pw_fp.write_text('prepared')
        step.prep_stamp_fp.write_text(json.dumps(step.prep_stamp()))
        hydro.MODE, hydro.FILE = 'site', str(Path(d) / 'missing.csv')
        for text, words in ((None, 'needs its priority file'), ('Number of Bus,ID,Site\n', 'Priority Order')):
            if text is not None:
                Path(hydro.FILE).write_text(text)
            try:
                step.check_inputs()
                assert False, words
            except SystemExit as e:
                assert words in str(e), str(e)
        hydro.MODE = 'off'                                  # Off: the file isn't read.
        step.check_inputs()

if __name__ == '__main__':
    for name, f in list(globals().items()):
        if name.startswith('test_'):
            f()
    print('ok')
