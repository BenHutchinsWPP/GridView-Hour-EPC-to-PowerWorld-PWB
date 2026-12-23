"""
Step 02 targets: scale the PWB to the GridView hour by area, not element by element.

Topology is not matched: nothing is created or deleted, and no branch or load is opened or closed to match the
GridView hour, except non-conforming loads whose key is in the EPC (they take its status). Loads outside the main
island are also turned off (islands.turn_off_islanded()). The rules (load and gen targets per area, unit commitment,
make-up, balancing the swing) are in ReadMe.md, "Area Mode".

Working tables are in the shape Scripts/scale.py expects (see its docstring), plus AreaNumber, GenType and Method.
"""
from collections.abc import Collection
from typing import Any
from pathlib import Path
import pandas as pd
from . import area_gen, area_load, case_tables, hydro, islands, pw, scale
from .swing import SWING_ID, slack_buses, swing_epc

# True: the EPC's gens & loads outside its own main island (found with a DC solve) are left out of the targets. False: those
# on buses which the PWB has outside its main island are.
EPC_DC_ISLANDS = True

# The `shortfall` sheet lists, side by side, the EPC's and the PWB's gens of each area & GenType whose own PWB units
# can't take at least this much of its EPC target (|Unmet MW|, before make-up).
SHORTFALL_REPORT_MW = 100.0
_SHORTFALL_UNIT = ['BusNum', 'BusName', 'ID', 'Status', 'MW', 'MWMax']

def shortfall(epc_gen: pd.DataFrame, case_gen: pd.DataFrame, gen_report: pd.DataFrame, planned: pd.Series) -> pd.DataFrame:
    """
    The `shortfall` sheet. A row block per area & GenType with |Unmet MW| >= SHORTFALL_REPORT_MW: the EPC's Closed gens
    (biggest MW first) on the left, all the PWB's gens of the group, any status (biggest MWMax first), on the right; a
    gen whose key is in both is on one row. Flag 'no PWB units' (none, or no MWMax) or 'short of capacity'; the groups
    with no PWB units come first, then by |Unmet MW|. epc_gen / case_gen: as gen_targets() takes them.
    planned: the plan's MW by ObjectID (gen targets' 'Planned MW').
    """
    epc_gen, case_gen = case_tables.scalable_gens(epc_gen), case_tables.scalable_gens(case_gen)
    epc = epc_gen[case_tables.closed(epc_gen)].assign(GenType=case_tables.classify_gen_type(epc_gen[case_tables.closed(epc_gen)]), MW=lambda d: d['MWSetPoint'].fillna(0.0))
    case = case_gen.assign(GenType=case_tables.classify_gen_type(case_gen), MW=case_gen['MWSetPoint'].where(case_tables.closed(case_gen), 0.0))
    case['Planned MW'] = case['ObjectID'].map(planned).fillna(0.0)
    short = gen_report[gen_report['Unmet MW'].abs() >= SHORTFALL_REPORT_MW]
    blocks = []
    for _, g in short.iterrows():
        a, t = g['AreaNumber'], g['GenType']
        e = epc[(epc['AreaNumber'] == a) & (epc['GenType'] == t)].sort_values('MW', ascending=False, key=abs)
        c = case[(case['AreaNumber'] == a) & (case['GenType'] == t)].sort_values('MWMax', ascending=False)
        # Keys in both on the same row, then the rest of each side in order.
        in_case = set(c['ObjectID'])
        both = [k for k in e['ObjectID'] if k in in_case]
        e_ids = both + [k for k in e['ObjectID'] if k not in both]
        c_ids = both + [k for k in c['ObjectID'] if k not in both]
        n = max(len(e_ids), len(c_ids), 1)
        left = e.set_index('ObjectID').reindex(e_ids).reindex(columns=_SHORTFALL_UNIT).add_prefix('EPC ').reset_index(drop=True).reindex(range(n))
        right = (c.set_index('ObjectID').reindex(c_ids).reindex(columns=_SHORTFALL_UNIT + ['Planned MW']).add_prefix('PWB ')
                 .rename(columns={'PWB MW': 'PWB Seed MW', 'PWB Status': 'PWB Seed Status', 'PWB Planned MW': 'Planned MW'})
                 .reset_index(drop=True).reindex(range(n)))
        no_units = not len(c) or not (c['MWMax'].abs().sum() > 0 or c['MWMin'].abs().sum() > 0)
        head = pd.DataFrame({'AreaNumber': a, 'GenType': t, 'Flag': 'no PWB units' if no_units else 'short of capacity',
                             'Target MW': g['Target MW'], 'Unmet MW': g['Unmet MW'], 'EPC Units': len(e),
                             'PWB Units': len(c), 'PWB Group MWMax': c['MWMax'].sum()}, index=range(n))
        blocks.append((not no_units, -abs(g['Unmet MW']), pd.concat([head, left, right], axis=1)))
    if not blocks:
        return pd.DataFrame(columns=['AreaNumber', 'GenType', 'Flag', 'Target MW', 'Unmet MW', 'EPC Units', 'PWB Units', 'PWB Group MWMax',
                                     *('EPC ' + c for c in _SHORTFALL_UNIT),
                                     'PWB BusNum', 'PWB BusName', 'PWB ID', 'PWB Seed Status', 'PWB Seed MW', 'PWB MWMax', 'Planned MW'])
    blocks.sort(key=lambda b: b[:2])
    out = pd.concat([b[2] for b in blocks], ignore_index=True)
    return out.astype({c: 'Int64' for c in ('EPC BusNum', 'PWB BusNum', 'EPC Units', 'PWB Units')})   # Blank, not 101.0.

def build_targets(epc: dict[str, pd.DataFrame], case: dict[str, pd.DataFrame], swing_buses: Collection[int] = (),
                  island_by_bus: pd.Series | None = None, hydro_priority: pd.DataFrame | None = None,
                  epc_island_by_bus: pd.Series | None = None) -> tuple[dict, dict]:
    """
    Returns (targets {'Gen', 'Load'} for scale.iterate_to_gen_load_targets(), reports {'area_load', 'area_gen', ...}).
    reports['shortfall']: the `shortfall` sheet (shortfall()).
    hydro_priority (hydro.read_priority()): the listed Hydro units are re-dispatched by priority within the plan
    (hydro.pack(), with hydro.MODE); reports['hydro'] is the `hydro` sheet (empty without it, or with MODE 'off').
    EPC gens with an ID in NETTED_GEN_IDS and no key in the PWB are taken off their area's load target (netted_gens()).
    reports['nonconforming']: ObjectIDs of the main island's non-conforming loads (flagged in either case; empty with
    SCALE_NONCONFORMING). They take no share of the area targets, the balances or the make-up, and are in the area totals only with
    MATCH_TOTAL_LOAD; those with a key in the EPC are
    target rows (Method 'EPC 1:1': the EPC's status and MW/Mvar), the rest are left as is.
    Gens on swing_buses (the slack bus) are left out of both cases: the solution sets their MW, and swing balancing
    deals with what they carry.
    island_by_bus (islands.seed_islands()): the PWB's gens/loads outside the main island take no share of the targets
    (the main island's units carry the whole area target), and are left out of the area seed totals, like
    non-conforming loads. Those Closed in the seed are added back as excluded rows targeted Open at 0 MW (turned off
    before scaling), so the log names them (islands.island_reason(); their Islanded column is True); reports['islanded']
    has their seed MW per (AreaNumber, Group).
    epc_island_by_bus (islands.epc_islands(), or islands.pwb_islands_for_epc() without EPC_DC_ISLANDS): the EPC's gens/loads outside its main island are left out of the
    targets. Those in it all count, also on a bus which the PWB has in another island: the PWB's main island carries them.
    reports['islanded_epc'] has the MW left out which the targets would have counted (Closed; not DC ties, swing-bus gens,
    or, without MATCH_TOTAL_LOAD, non-conforming loads) per (AreaNumber, Group).
    """
    epc = dict(epc)
    if case_tables.GEN_TYPES_FROM_PWB:
        epc['Gen'] = case_tables.pwb_gen_types(epc['Gen'], case['Gen'])
    off = {t: islands.island_reason(epc[t], epc_island_by_bus) != '' for t in ('Gen', 'Load')}
    og, ol = epc['Gen'][off['Gen']], epc['Load'][off['Load']]
    is_net = area_load.netted_gens(epc['Gen'], case['Gen'])
    # Load units and netted gens: load, -MW (netted ones on a swing bus too, as loads there count).
    lu = og[case_tables.closed(og) & (is_net[og.index] | (case_tables.is_load_unit(og) & ~og['BusNum'].isin(swing_buses)))]
    og = case_tables.scalable_gens(og[~is_net[og.index]])
    og = og[case_tables.closed(og) & ~og['BusNum'].isin(swing_buses)]
    ol = ol[case_tables.closed(ol)]
    if not (area_load.SCALE_NONCONFORMING or area_load.MATCH_TOTAL_LOAD):
        ol = ol[area_load.conforming(ol)]
    islanded_epc = pd.concat([case_tables.by_group(og, og['MWSetPoint'].fillna(0.0), case_tables.classify_gen_type(og)),
                              case_tables.by_group(ol, ol['SMW'].fillna(0.0)), case_tables.by_group(lu, -lu['MWSetPoint'].fillna(0.0))])
    islanded_epc = islanded_epc.groupby(level=['AreaNumber', 'Group']).sum()    # Load units and loads share an area's Load row.
    if off['Gen'].any() or off['Load'].any():
        print(f"EPC: {off['Gen'].sum()} gens ({og['MWSetPoint'].sum():.1f} MW) and {off['Load'].sum()} loads ({ol['SMW'].sum():.1f} MW) "
              f"outside the main island left out of the targets.")
    netted = epc['Gen'][is_net & ~off['Gen'] & case_tables.closed(epc['Gen'])]
    epc = {'Gen': epc['Gen'][~off['Gen'] & ~is_net], 'Load': epc['Load'][~off['Load']]}
    case_reason = {t: islands.island_reason(case[t], island_by_bus) for t in ('Gen', 'Load')}
    islanded = {t: case[t][case_reason[t] != ''].assign(ExclusionReason=case_reason[t]) for t in ('Gen', 'Load')}
    case = {t: case[t][case_reason[t] == ''] for t in ('Gen', 'Load')}
    off_swing = lambda df: df[~df['BusNum'].isin(swing_buses)]
    swing_gens = (epc['Gen'], case['Gen'])      # With the load units: a slack-bus motor still counts for swing_epc().
    units, epc['Gen'], case['Gen'] = area_load.split_load_units(epc['Gen'], case['Gen'], swing_buses)
    load, unit_rows, load_report, nonc_ids = area_load.plan_loads(epc['Load'], case['Load'], units, netted)
    hydro_report = [pd.DataFrame(columns=hydro.REPORT_COLUMNS)]
    repack = (lambda df: hydro_report.append(hydro.pack(df, hydro_priority))) if hydro_priority is not None else None
    gen, gen_report = area_gen.gen_targets(off_swing(epc['Gen']), off_swing(case['Gen']), repack)
    short = shortfall(off_swing(epc['Gen']), off_swing(case['Gen']), gen_report, gen['Planned MW'])
    gen = pd.concat([gen, *unit_rows])
    area_load.warn_load_unit_limits(pd.concat(unit_rows))
    gen, load, islanded_mw = _add_islanded(gen, load, islanded['Gen'], islanded['Load'])
    return {'Gen': gen, 'Load': load}, {'area_load': load_report, 'area_gen': gen_report, 'islanded': islanded_mw, 'islanded_epc': islanded_epc,
                                        'nonconforming': nonc_ids, 'shortfall': short, 'swing': swing_epc(*swing_gens, swing_buses),
                                        'hydro': hydro_report[-1]}

def _add_islanded(gen: pd.DataFrame, load: pd.DataFrame, i_gen: pd.DataFrame, i_load: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.Series]:
    """
    build_targets(): the islanded gens/loads Closed in the seed (a second island's slack gens too; not the giant
    swing), as excluded target rows targeted Open at 0 MW, which step 02 writes before scaling
    (islands.turn_off_islanded()). Returns (gen, load, their seed MW per (AreaNumber, Group)).
    """
    i_gen = i_gen[i_gen['ID'] != SWING_ID]
    i_gen, i_load = i_gen[case_tables.closed(i_gen)].copy(), i_load[case_tables.closed(i_load)].copy()
    for df, table in ((i_gen, 'Gen'), (i_load, 'Load')):
        for c in [*case_tables.STATUS[table], *case_tables.SCALED[table]]:
            df[f'{c}_Seed'] = df[c]
            df[f'{c}_Target'] = df[c]
        islands.turn_off_targets(df, table, df.index == df.index)
    i_gen['GenType'] = case_tables.classify_gen_type(i_gen)
    i_gen['Planned MW'], i_load['Planned MW'] = 0.0, 0.0
    gen, load = gen.assign(Islanded=False), load.assign(Islanded=False)
    i_gen['Islanded'], i_load['Islanded'] = True, True
    mw = pd.concat([case_tables.by_gen(i_gen, i_gen['MWSetPoint']), case_tables.by_group(i_load, i_load[case_tables.LOAD_P].sum(axis=1))])
    mw = mw.groupby(level=['AreaNumber', 'Group']).sum()        # Load units and loads share an area's Load row.
    islands.print_islanded({'Gen': len(i_gen), 'Load': len(i_load)}, set(i_gen['ExclusionReason']) | set(i_load['ExclusionReason']))
    join = lambda a, b: pd.concat([a, b.set_index('ObjectID')]) if len(b) else a
    return join(gen, i_gen), join(load, i_load), mw

def compute_targets(SimAuto: pw.SimAutoApi, gv_fp: Path, pw_fp: Path) -> tuple[dict[str, pd.DataFrame], dict[str, Any]]:
    """Opens the EPC and the PWB, and returns build_targets() of their loads & gens. Closes the case."""
    pw.open_case(SimAuto, gv_fp)
    epc = case_tables.read_case(SimAuto)
    epc_island_by_bus = islands.epc_islands(SimAuto) if EPC_DC_ISLANDS else None
    pw.open_case(SimAuto, pw_fp)
    case = case_tables.read_case(SimAuto)
    slack = slack_buses(SimAuto)
    seed_loss = area_losses(SimAuto)
    island_by_bus = islands.seed_islands(SimAuto, slack)
    SimAuto.CloseCase()
    if not EPC_DC_ISLANDS:
        epc_island_by_bus = islands.pwb_islands_for_epc(epc, island_by_bus)
    priority = hydro.read_priority() if hydro.MODE != 'off' else None
    targets, reports = build_targets(epc, case, swing_buses=slack, island_by_bus=island_by_bus, hydro_priority=priority,
                                     epc_island_by_bus=epc_island_by_bus)
    reports['area_loss'] = loss_estimate(targets, reports['area_load'], seed_loss)
    return targets, reports

# ------------------ Losses ------------------
# Each area's losses are expected to go as (its target load / its seed load) ** LOSS_EXPONENT: I^2 R gives 2.
# 0: losses are taken to stay at their seed values. The areas sheet has Seed, Est. and Final Loss MW to check it by.
LOSS_EXPONENT = 2.0
LOSS_RATIO_MAX = 2.0    # An area's load ratio is capped at this (a small-load area could otherwise get huge losses).

def area_losses(SimAuto: pw.SimAutoApi) -> pd.Series:
    """LossMW of each area of the open case, by AreaNumber."""
    df = pw.get_df(SimAuto, 'Area', ['Number', 'LossMW'])
    return pd.Series(df['LossMW'].to_numpy(), index=pd.Index(df['Number'].to_numpy(), name='AreaNumber'), dtype=float)

def loss_estimate(targets: dict[str, pd.DataFrame], area_load: pd.DataFrame, seed_loss: pd.Series) -> pd.DataFrame:
    """
    Seed and estimated target LossMW per area (columns 'Seed Loss MW', 'Est. Loss MW', index AreaNumber). An area's load
    is its positive Closed load MW in the targets (negative loads, e.g. DC converters, left out; non-conforming loads
    with an EPC key are target rows, at their EPC values; load units count as loads, of -MWSetPoint), plus the seed MW of the non-conforming loads left as is
    (area_load's 'Left As Is MW').
    The ratio is capped at LOSS_RATIO_MAX (printed). An area with no seed load keeps its seed losses.
    """
    l = targets['Load']
    l = l[scale.included(l)]
    def total(suffix: str) -> pd.Series:
        p = l[[c + suffix for c in case_tables.LOAD_P]].sum(axis=1).where(l['Status' + suffix] == 'Closed', 0.0).clip(lower=0.0)
        return p.groupby(l['AreaNumber']).sum()
    g = targets.get('Gen', pd.DataFrame(columns=['ExclusionReason', 'UnitTypeCode', 'AreaNumber', 'Status', 'MWSetPoint', 'Status_Target', 'MWSetPoint_Target']))
    g = g[scale.included(g) & case_tables.is_load_unit(g)]
    def units(suffix: str) -> pd.Series:      # Load units (load = -MW; a positive one only, like the loads).
        if not len(g):
            return pd.Series(dtype=float)
        return (-g['MWSetPoint' + suffix]).where(g['Status' + suffix] == 'Closed', 0.0).clip(lower=0.0).astype(float).groupby(g['AreaNumber']).sum()
    fixed = area_load.set_index('AreaNumber')['Left As Is MW'].clip(lower=0.0)
    seed = total('').add(units(''), fill_value=0.0).add(fixed, fill_value=0.0)
    target = total('_Target').add(units('_Target'), fill_value=0.0).add(fixed, fill_value=0.0)
    ratio = (target / seed).where(seed > 0, 1.0).reindex(seed_loss.index, fill_value=1.0)
    capped = ratio[ratio > LOSS_RATIO_MAX]
    if len(capped):
        print(f'Losses: load ratio capped at {LOSS_RATIO_MAX:g} in area(s) '
              + ', '.join(f'{a} ({r:.1f})' for a, r in capped.items()) + '.')
    ratio = ratio.clip(lower=0.0, upper=LOSS_RATIO_MAX)
    return pd.DataFrame({'Seed Loss MW': seed_loss, 'Est. Loss MW': seed_loss * ratio ** LOSS_EXPONENT})
