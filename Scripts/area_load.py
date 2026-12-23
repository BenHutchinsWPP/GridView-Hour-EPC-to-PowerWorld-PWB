"""
Area mode's load targets: each area's load scaled to its EPC total, and what counts as load besides: non-conforming loads, load
units (motors / pumps modelled as gens) and netted gens. area.build_targets() plans with split_load_units() and plan_loads().
"""
from collections.abc import Collection
from dataclasses import dataclass
import numpy as np
import pandas as pd
from . import case_tables

# ------------------ Load targets ------------------
def sign_totals(value: pd.Series, area: pd.Series, name: str) -> pd.DataFrame:
    """Per area: total of the positive values ('<name> +') and of the negative values ('<name> -')."""
    return pd.DataFrame({f'{name} +': value.clip(lower=0).groupby(area).sum(),
                         f'{name} -': value.clip(upper=0).groupby(area).sum()})

def epc_only_negative(epc: pd.DataFrame, case_load: pd.DataFrame, col: str) -> pd.Series:
    """EPC loads with a negative `col` whose key isn't in the PWB (e.g. GridView's X1/X2 distributed generation loads)."""
    return ~epc['ObjectID'].isin(case_load['ObjectID']) & (epc[col] < 0)

def netted_sign_totals(epc: pd.DataFrame, case_load: pd.DataFrame, col: str, name: str) -> pd.DataFrame:
    """
    The EPC's per-area positive and negative totals of `col` (sign_totals()), with EPC-only negative loads netted into
    the positive total: the PWB has nothing to place them on, so they lower the area's positive load instead.
    """
    netted = epc_only_negative(epc, case_load, col)
    totals = sign_totals(epc[col].where(~netted, 0.0), epc['AreaNumber'], name)
    totals[f'{name} +'] += epc[col].where(netted, 0.0).groupby(epc['AreaNumber']).sum().reindex(totals.index, fill_value=0.0)
    return totals

def sign_share(value: pd.Series, area: pd.Series, target_pos: pd.Series, target_neg: pd.Series,
               fallback: pd.Series | None = None) -> pd.Series:
    """
    New value of each load. Per area, the positive loads are scaled by one factor so their total meets target_pos,
    and the negative loads by another so theirs meets target_neg (0 for an area missing from a target).
    A sign with no seed loads in an area can't be scaled, unless `fallback` (weights > 0) is given: then its target is
    spread over that area's zero-valued loads in proportion to fallback. Anything else is left unmet.
    """
    new = pd.Series(0.0, index=value.index)
    for sign, target in ((1, target_pos), (-1, target_neg)):
        part = (value * sign).clip(lower=0)
        t = (target.reindex(area.unique()).fillna(0.0) * sign).clip(lower=0)
        seed = part.groupby(area).sum()
        k = (t / seed).where(seed > 0, 0.0)
        new += sign * part * area.map(k)
        if fallback is not None:
            w = fallback.clip(lower=0).where(value == 0, 0.0)
            w_sum = w.groupby(area).sum()
            k_fb = (t / w_sum).where((seed <= 0) & (w_sum > 0), 0.0)
            new += sign * w * area.map(k_fb)
    return new

# Non-conforming loads: PowerWorld's load AGC field is NO (the RAW SCALE flag 0; an EPC's nonc flag 1, presumably).
# False: they are never scaled. Those whose key is in the EPC take its status and MW/Mvar 1:1
# (nonconforming_targets()); the others keep their seed values.
SCALE_NONCONFORMING = False
# True: each area's conforming loads are scaled so that its total load, with the non-conforming ones as they are planned, meets
# the EPC's total. False: conforming load is matched to conforming load, and the non-conforming loads are in no total.
MATCH_TOTAL_LOAD = True

def conforming(load: pd.DataFrame) -> pd.Series:
    return load['AGC'].fillna('').astype(str).str.strip().str.upper() != 'NO'

def nonconforming_targets(epc_load: pd.DataFrame, case_load: pd.DataFrame) -> pd.DataFrame:
    """
    Target rows (load_targets()' shape, Method 'EPC 1:1') for non-conforming PWB loads whose key is in the EPC: its
    status, its SMW and SMvar as constant power (0 if Open there; its I, Z and dist gen are ignored, as GridView
    does), no current, impedance or dist gen. Any seed
    status: one Closed in the EPC is closed in by the engine (at 0 MW, then ramped), one Open there is ramped down and opened.
    """
    epc = epc_load.set_index('ObjectID')
    e = epc.loc[case_load['ObjectID']]
    on = (e['Status'] == 'Closed').to_numpy()
    df = case_load.copy()
    df['Method'] = 'EPC 1:1'
    df['Basis MW'] = np.where(on, e['SMW'].fillna(0.0), 0.0)
    df['Basis Mvar'] = np.where(on, e['SMvar'].fillna(0.0), 0.0)
    for c in case_tables.NOT_CONSTANT_POWER:
        df[f'{c}_Target'] = 0.0
    df['SMW_Target'], df['SMvar_Target'] = df['Basis MW'], df['Basis Mvar']
    df['Planned MW'] = df['SMW_Target']
    df['Status_Target'] = e['Status'].to_numpy()
    df['DistStatus_Target'] = 'Open'
    case_tables.mark_seed(df, 'Load')
    return df.set_index('ObjectID')

def _area_load(load: pd.DataFrame, mw: list[str], mvar: list[str]) -> pd.DataFrame:
    """Per area: 'MW' and 'Mvar' of the Closed loads, as the sums of those columns."""
    on = load[case_tables.closed(load)]
    return pd.DataFrame({'MW': on[mw].sum(axis=1).groupby(on['AreaNumber']).sum(), 'Mvar': on[mvar].sum(axis=1).groupby(on['AreaNumber']).sum()})

def _planned_nonconforming(case_nonc: pd.DataFrame, keyed: pd.Series, nonc_rows: pd.DataFrame) -> pd.DataFrame:
    """Per area: MW and Mvar of the PWB's non-conforming loads as planned (those without an EPC key at their seed values)."""
    left = _area_load(case_nonc[~keyed], case_tables.LOAD_P, case_tables.LOAD_Q)
    at_epc = nonc_rows.groupby('AreaNumber')[['SMW_Target', 'SMvar_Target']].sum().set_axis(['MW', 'Mvar'], axis=1)
    return left.add(at_epc, fill_value=0.0)

def nonconforming_shift(epc_nonc: pd.DataFrame, planned: pd.DataFrame) -> pd.DataFrame:
    """
    Per area (only those which differ): the EPC's non-conforming load less the PWB's as planned (_planned_nonconforming()).
    The conforming loads take that much more than the EPC's, so that the area's total load matches (MATCH_TOTAL_LOAD).
    """
    shift = _area_load(epc_nonc, ['SMW'], ['SMvar']).sub(planned, fill_value=0.0)
    return shift[(shift.abs() > 1e-6).any(axis=1)]

def _total_load_report(report: pd.DataFrame, case_nonc: pd.DataFrame, planned: pd.DataFrame, shift: pd.DataFrame) -> pd.DataFrame:
    """
    MATCH_TOTAL_LOAD: the area report with the non-conforming loads counted in its Seed, Target and Planned (so what is
    Unmet stays what the conforming loads couldn't take), and 'Conforming Shift MW'. Warns where they couldn't.
    """
    seed = _area_load(case_nonc, case_tables.LOAD_P, case_tables.LOAD_Q)
    on = case_nonc[case_tables.closed(case_nonc)]
    r = report.set_index('AreaNumber')
    per_area = lambda s: s.reindex(r.index).fillna(0.0)
    for c in ('MW', 'Mvar'):
        r[f'Seed {c}'] += per_area(seed[c])
        r[f'Target {c}'] += per_area(planned[c])
        r[f'Planned {c}'] += per_area(planned[c])
    r['Seed Loads'] += per_area(on.groupby('AreaNumber').size())
    r['Conforming Shift MW'] = per_area(shift['MW'])
    short = r[(r['Conforming Shift MW'] != 0) & (r['Unmet MW'].abs() > 1.0)]
    if len(short):
        print('WARNING: the conforming loads cannot make up the difference in non-conforming load of area(s) '
              + ', '.join(f'{a} ({mw:+,.0f} MW Unmet)' for a, mw in short['Unmet MW'].items()) + '.')
    return r.reset_index()

def _nonconforming_report(load_report: pd.DataFrame, case_nonc: pd.DataFrame, keyed: pd.Series,
                          nonc_rows: pd.DataFrame, epc_only: pd.DataFrame) -> pd.DataFrame:
    """
    load_report with the non-conforming columns (MW, per area): 'Left As Is MW' (seed MW of those which are not target
    rows), 'Set To EPC MW' and 'Set To EPC Loads' (their 1:1 target rows). An area with only non-conforming loads gets a row too.
    epc_only: the EPC's Closed non-conforming loads whose key the PWB lacks. Nothing can take their MW 1:1. They
    are out of the totals like the rest, so only 'EPC-only Nonconforming MW / Loads' (the areas Note) and a warning say so.
    """
    mw = lambda df: df[case_tables.closed(df)].assign(P=lambda d: d[case_tables.LOAD_P].sum(axis=1)).groupby('AreaNumber')['P'].sum()
    cols = pd.DataFrame({'Left As Is MW': mw(case_nonc[~keyed]),
                         'Set To EPC MW': nonc_rows.groupby('AreaNumber')['SMW_Target'].sum(),
                         'Set To EPC Loads': nonc_rows.groupby('AreaNumber').size(),
                         'EPC-only Nonconforming MW': epc_only.groupby('AreaNumber')['SMW'].sum(),
                         'EPC-only Nonconforming Loads': epc_only.groupby('AreaNumber').size()})
    report = load_report.set_index('AreaNumber')
    index = report.index.union(pd.Index(case_nonc['AreaNumber'].unique(), name='AreaNumber')).union(cols.index)
    report = report.reindex(index).fillna(0.0).join(cols.reindex(index)).fillna(0.0)
    if len(epc_only):
        print(f'WARNING: {len(epc_only)} non-conforming EPC loads ({epc_only["SMW"].sum():,.1f} MW) are not in the PWB, so not '
              f'served {"directly (the conforming loads carry their MW)" if MATCH_TOTAL_LOAD else "(nor in the Target MW)"}, in area(s) {", ".join(map(str, sorted(epc_only["AreaNumber"].unique())))}.')
    return report.reset_index()

LOAD_FACTOR_WARNING = 5.0       # Warn where an area's loads of one sign are scaled up by more than this (and by over 10 MW).

def load_targets(epc_load: pd.DataFrame, case_load: pd.DataFrame, no_mvar: Collection[str] = (),
                 shift: pd.DataFrame | None = None) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Returns (targets, area report). targets holds the case's Closed loads. Open loads aren't scaled.
    An EPC load counts by its SMW and SMvar only: GridView ignores its I, Z and dist gen. The seed side sums S + I + Z.
    no_mvar: ObjectIDs which take no share of an area's fallback Mvar (sign_share(): the load units, whose Mvar is set by the solution).
    shift: 'MW' and 'Mvar' per AreaNumber, added to the EPC's positive totals (nonconforming_shift()).
    """
    epc = epc_load.assign(P=epc_load['SMW'].fillna(0.0).where(case_tables.closed(epc_load), 0.0),
                          Q=epc_load['SMvar'].fillna(0.0).where(case_tables.closed(epc_load), 0.0))
    df = case_load[case_tables.closed(case_load)].copy()
    df['P'] = df[case_tables.LOAD_P].sum(axis=1)
    df['Q'] = df[case_tables.LOAD_Q].sum(axis=1)

    # Basis: a load whose key is in the EPC starts from its EPC value (0 if Open there), any other from its seed value.
    epc_by_id = epc.set_index('ObjectID')
    in_epc = df['ObjectID'].isin(epc_by_id.index)
    df['Method'] = np.where(in_epc, 'Key', 'Seed')
    df['Basis MW'] = df['ObjectID'].map(epc_by_id['P']).where(in_epc, df['P'])
    df['Basis Mvar'] = df['ObjectID'].map(epc_by_id['Q']).where(in_epc, df['Q'])

    # Then each area's positive and negative basis is scaled to the EPC's totals, for MW and for Mvar. See sign_share().
    # Where every key matches, the factors are 1 and each load gets its own EPC value.
    tgt = pd.concat([netted_sign_totals(epc, case_load, 'P', 'MW'), netted_sign_totals(epc, case_load, 'Q', 'Mvar')], axis=1)
    if shift is not None:
        tgt = tgt.reindex(tgt.index.union(shift.index)).fillna(0.0)
        for c in ('MW', 'Mvar'):
            tgt[f'{c} +'] = tgt[f'{c} +'].add(shift[c], fill_value=0.0)
    seed = pd.concat([sign_totals(df['P'], df['AreaNumber'], 'MW'), sign_totals(df['Q'], df['AreaNumber'], 'Mvar')], axis=1)
    df['SMW_Target'] = sign_share(df['Basis MW'], df['AreaNumber'], tgt['MW +'], tgt['MW -'])
    # Mvar of a sign which no load in the area has is spread over its zero-Mvar loads in proportion to |MW|.
    df['SMvar_Target'] = sign_share(df['Basis Mvar'], df['AreaNumber'], tgt['Mvar +'], tgt['Mvar -'],
                                    fallback=df['Basis MW'].abs().where(~df['ObjectID'].isin(no_mvar), 0.0))

    for c in case_tables.NOT_CONSTANT_POWER:
        df[f'{c}_Target'] = 0.0
    df['Planned MW'] = df['SMW_Target']             # What the plan placed. Never rescaled: hour_log.areas() measures the balances against it.
    df['Status_Target'] = df['Status']
    df['DistStatus_Target'] = 'Open'
    case_tables.mark_seed(df, 'Load')

    planned = pd.concat([sign_totals(df['SMW_Target'], df['AreaNumber'], 'MW'),
                         sign_totals(df['SMvar_Target'], df['AreaNumber'], 'Mvar')], axis=1)
    report = pd.DataFrame({
        'Target MW': tgt['MW +'] + tgt['MW -'], 'Target Mvar': tgt['Mvar +'] + tgt['Mvar -'],
        'Seed MW': seed['MW +'] + seed['MW -'], 'Seed Mvar': seed['Mvar +'] + seed['Mvar -'],
        'Planned MW': planned['MW +'] + planned['MW -'], 'Planned Mvar': planned['Mvar +'] + planned['Mvar -'],
        **{f'Target {c}': tgt[c] for c in tgt}, **{f'Seed {c}': seed[c] for c in seed},
        **{f'Planned {c}': planned[c] for c in planned},
        'Basis MW': df.groupby('AreaNumber')['Basis MW'].sum(),
        'Seed Loads': df.groupby('AreaNumber').size(),
        'Key Loads': in_epc.groupby(df['AreaNumber']).sum(),
        'EPC Loads': epc[case_tables.closed(epc)].groupby('AreaNumber').size(),
        # e.g. GridView's X1/X2 distributed generation loads, which aren't in the PWB.
        'EPC-only MW': epc[~epc['ObjectID'].isin(case_load['ObjectID'])].groupby('AreaNumber')['P'].sum(),
        'EPC-only Netted MW': epc['P'].where(epc_only_negative(epc, case_load, 'P'), 0.0).groupby(epc['AreaNumber']).sum(),
    }).fillna(0.0)
    # Each sign of an area is scaled by one factor, with no limit: a tiny basis given a big target ends up carrying it all.
    steep = []
    for sign, name in ((1, 'positive'), (-1, 'negative')):
        basis = (df['Basis MW'] * sign).clip(lower=0).groupby(df['AreaNumber']).sum()
        want = (tgt[f'MW {"+" if sign > 0 else "-"}'] * sign).clip(lower=0).reindex(basis.index).fillna(0.0)
        steep += [f'area {a} {name} {basis[a]:,.1f} -> {want[a]:,.1f} MW ({want[a] / basis[a]:.0f}x)'
                  for a in basis.index[(basis > 0) & (want > LOAD_FACTOR_WARNING * basis) & (want - basis > 10)]]
    if steep:
        print(f'WARNING: loads scaled up by over {LOAD_FACTOR_WARNING:g}x to reach the EPC total, so a few loads may carry it all: ' + '; '.join(steep) + '.')
    report['Unmet MW'] = report['Target MW'] - report['Planned MW']
    report['Unmet Mvar'] = report['Target Mvar'] - report['Planned Mvar']
    for c in tgt:
        report[f'Unmet {c}'] = report[f'Target {c}'] - report[f'Planned {c}']
    report.index.name = 'AreaNumber'
    return df.drop(columns=['P', 'Q']).set_index('ObjectID'), report.reset_index()

# ------------------ Load units ------------------
# Gens whose unit type is in LOAD_UNIT_TYPES are area load, with load MW = -MWSetPoint, and never generation (scalable_gens()).
# Their keys decide how: in both cases' load units, the EPC's status and MW 1:1 (load_unit_targets()), and out of both
# cases' load totals; PWB-only, scaled with the area's load (load_unit_loads(), then load_unit_scaled()); EPC-only, added to
# the area's EPC load target (load_unit_loads()). They are target rows of the Gen table (the engine moves gens there),
# GenType LOAD_UNIT, which no GenType grouping or balance takes.
def load_unit_loads(units: pd.DataFrame) -> pd.DataFrame:
    """Load units as load_targets() rows (Closed ones' SMW = -MWSetPoint, no Mvar, conforming, no dist gen)."""
    df = units[[c for c in [*case_tables.KEY_FIELDS, 'Status'] if c in units]].copy()
    for c in case_tables.SCALED['Load']:
        df[c] = 0.0
    df['SMW'] = -units['MWSetPoint'].fillna(0.0)
    df['AGC'], df['DistStatus'] = '', 'Open'
    return df

def _with_units(load: pd.DataFrame, units: pd.DataFrame) -> pd.DataFrame:
    """`load` with load_unit_loads(units) added (unchanged if there are no units)."""
    return pd.concat([load, load_unit_loads(units)], ignore_index=True) if len(units) else load

def _load_unit_rows(units: pd.DataFrame, method: str, status: pd.Series, mw: pd.Series) -> pd.DataFrame:
    """Gen-table target rows (gen_targets()' columns) for load units, with the given target status and MWSetPoint."""
    df = units.copy()
    df['GenType'], df['Method'] = case_tables.LOAD_UNIT, method
    df['Basis Status'] = df['Status_Target'] = status.to_numpy()
    df['Basis MW'] = df['MWSetPoint_Target'] = df['Planned MW'] = np.where(status.to_numpy() == 'Closed', mw.to_numpy(), 0.0)
    df['MWSetPoint'] = df['MWSetPoint'].where(case_tables.closed(df), 0.0)      # Open units are at 0 MW, as the engine expects.
    case_tables.mark_seed(df, 'Gen')
    return df.set_index('ObjectID')

def load_unit_targets(epc_units: pd.DataFrame, case_units: pd.DataFrame) -> pd.DataFrame:
    """
    Gen-table target rows (Method 'EPC 1:1') for the PWB load units whose key is in epc_units (the EPC's load units):
    the EPC's status and MWSetPoint (0 MW if Open there), as nonconforming_targets() does for loads. Any seed status:
    one Closed in the EPC is closed in by the engine (at 0 MW, then ramped), one Open there is ramped down and opened.
    """
    epc = epc_units.drop_duplicates('ObjectID').set_index('ObjectID')
    status = case_units['ObjectID'].map(epc['Status'])
    return _load_unit_rows(case_units, 'EPC 1:1', status, case_units['ObjectID'].map(epc['MWSetPoint']).fillna(0.0))

def load_unit_scaled(units: pd.DataFrame, load: pd.DataFrame) -> pd.DataFrame:
    """
    Gen-table target rows (Method 'Scaled as load') for the PWB-only load units (Closed, `units`), from their rows in
    load_targets()' result `load` (by ObjectID): MWSetPoint_Target = -SMW_Target.
    """
    mw = -units['ObjectID'].map(load['SMW_Target'])
    return _load_unit_rows(units, 'Scaled as load', pd.Series('Closed', index=units.index), mw)

def _load_unit_report(load_report: pd.DataFrame, case_units: pd.DataFrame, keyed: pd.DataFrame, scaled: pd.DataFrame) -> pd.DataFrame:
    """
    load_report with the load units counted in the Load row's Seed, Target and Planned MW (the PWB-only ones are in
    them already, as loads; the keyed ones are added here: their seed load, and their EPC load as both Target and
    Planned, so they are never Unmet), and the columns 'LU Set To EPC MW / Loads', 'LU Scaled MW / Loads' (per area).
    """
    load = lambda df, col: -df[col].groupby(df['AreaNumber']).sum()
    seed = case_units[case_tables.closed(case_units) & case_units['ObjectID'].isin(keyed.index)]
    on = keyed[keyed['Status_Target'] == 'Closed']
    cols = pd.DataFrame({'Seed MW': load(seed, 'MWSetPoint'), 'Target MW': load(keyed, 'MWSetPoint_Target'),
                         'Planned MW': load(keyed, 'MWSetPoint_Target'), 'Seed Loads': seed.groupby('AreaNumber').size(),
                         'LU Set To EPC MW': load(keyed, 'MWSetPoint_Target'), 'LU Set To EPC Loads': on.groupby('AreaNumber').size(),
                         'LU Scaled MW': load(scaled, 'MWSetPoint_Target'), 'LU Scaled Loads': scaled.groupby('AreaNumber').size()})
    report = load_report.set_index('AreaNumber')
    report = report.reindex(report.index.union(cols.index)).fillna(0.0)
    cols = cols.reindex(report.index).fillna(0.0)
    for c in ('Seed MW', 'Target MW', 'Planned MW', 'Seed Loads'):
        report[c] += cols[c]
    report[['LU Set To EPC MW', 'LU Set To EPC Loads', 'LU Scaled MW', 'LU Scaled Loads']] = cols[['LU Set To EPC MW', 'LU Set To EPC Loads', 'LU Scaled MW', 'LU Scaled Loads']]
    report.index.name = 'AreaNumber'
    return report.reset_index()

def warn_load_unit_limits(rows: pd.DataFrame) -> None:
    """One line naming each load unit planned past its MWMin or MWMax (not clamped: the plan keeps the EPC's / scaled MW)."""
    mw = rows['MWSetPoint_Target'].astype(float)
    past = []
    for name, bad in (('MWMin', mw < rows['MWMin'].astype(float) - 1e-6), ('MWMax', mw > rows['MWMax'].astype(float) + 1e-6)):
        limit = rows[name].astype(float)
        past += [f'{i} {mw[i]:.0f} MW ({name} {limit[i]:.0f})' for i in rows.index[bad.to_numpy()]]
    if past:
        print('WARNING: Load units planned past their MW limits: ' + ', '.join(past))

# ------------------ Netted gens ------------------
# EPC gens with one of these IDs stand for behind-the-meter distributed generation, which the PWB has no gens for: its
# loads are already net of it. Their MW comes off their area's load target (netted_gens()) instead of being generation.
# Compared upper-cased and stripped. Empty = off: they are ordinary gens, matched by area & GenType.
NETTED_GEN_IDS: set[str] = {'DG'}

def netted_gens(epc_gen: pd.DataFrame, case_gen: pd.DataFrame) -> pd.Series:
    """
    Which EPC gens are netted from load: ID in NETTED_GEN_IDS, and no gen with that key in the PWB (one the PWB does
    model stays generation in both cases).
    """
    tagged = epc_gen['ID'].astype(str).str.strip().str.upper().isin(NETTED_GEN_IDS)
    keyed = epc_gen['ObjectID'].isin(case_gen['ObjectID'])
    if (tagged & keyed).any():
        print(f'Netted gens: {(tagged & keyed).sum()} EPC gens with ID {"/".join(sorted(NETTED_GEN_IDS))} are in the PWB too: kept as generation.')
    return tagged & ~keyed

def _netted_report(load_report: pd.DataFrame, netted: pd.DataFrame) -> pd.DataFrame:
    """load_report with 'Netted Gen MW' and 'Netted Gens' per area (already in its Target MW). Prints the total, and the areas it takes below 0."""
    mw = netted['MWSetPoint'].fillna(0.0).groupby(netted['AreaNumber'])
    areas_of = load_report['AreaNumber']
    report = load_report.assign(**{'Netted Gen MW': areas_of.map(mw.sum()).fillna(0.0), 'Netted Gens': areas_of.map(mw.size()).fillna(0)})
    if len(netted):
        print(f'Netted gens: {len(netted)} EPC gens with ID {"/".join(sorted(NETTED_GEN_IDS))} '
              f'({netted["MWSetPoint"].sum():,.0f} MW) taken off the load of {mw.ngroups} areas.')
    over = report[(report['Netted Gens'] > 0) & (report['Target MW +'] < -1e-6)]
    if len(over):
        print('WARNING: netted gens exceed the load of area(s) ' + ', '.join(f'{a} (by {-t:,.0f} MW)' for a, t in zip(over['AreaNumber'], over['Target MW +']))
              + ': its positive load goes to 0 and the rest is Unmet MW.')
    return report

# ------------------ The load side of the plan ------------------
@dataclass(frozen=True)
class LoadUnits:
    """Both cases' load units off the swing buses, by where their key is (split_load_units())."""
    pwb: pd.DataFrame           # All the PWB's.
    keyed_rows: pd.DataFrame    # Target rows of those whose key is in both cases (load_unit_targets()).
    pwb_only: pd.DataFrame      # Closed ones.
    epc_only: pd.DataFrame      # Closed ones.

def split_load_units(epc_gen: pd.DataFrame, case_gen: pd.DataFrame, swing_buses: Collection[int]) -> tuple[LoadUnits, pd.DataFrame, pd.DataFrame]:
    """
    Returns (load units, the EPC's other gens, the PWB's other gens).
    Load units (LOAD_UNIT_TYPES, after the PWB's codes were given to the EPC's keyed gens) are loads, not gens. A key in
    both cases' load units: the EPC's status and MW 1:1, and out of both cases' load totals (unless Open in both:
    nothing to change). The PWB-only ones (Closed) join the PWB's loads, the EPC-only ones (Closed) the EPC's.
    Decided by key: a gen coded as a load unit in either case is one in both (they differ only without GEN_TYPES_FROM_PWB).
    """
    ids = {i for df in (epc_gen, case_gen) for i in df.loc[case_tables.is_load_unit(df), 'ObjectID']}
    is_unit = lambda df: case_tables.is_load_unit(df) | df['ObjectID'].isin(ids)
    off_swing = lambda df: df[~df['BusNum'].isin(swing_buses)]
    epc, pwb = off_swing(epc_gen[is_unit(epc_gen)]), off_swing(case_gen[is_unit(case_gen)])
    keyed = pwb['ObjectID'].isin(epc['ObjectID'])
    epc_status = pwb['ObjectID'].map(epc.drop_duplicates('ObjectID').set_index('ObjectID')['Status'])
    units = LoadUnits(pwb=pwb,
                      keyed_rows=load_unit_targets(epc, pwb[keyed & ~((epc_status == 'Open') & (pwb['Status'] == 'Open'))]),
                      pwb_only=pwb[~keyed & case_tables.closed(pwb)],
                      epc_only=epc[~epc['ObjectID'].isin(pwb['ObjectID']) & case_tables.closed(epc)])
    return units, epc_gen[~is_unit(epc_gen)], case_gen[~is_unit(case_gen)]

def plan_loads(epc_load: pd.DataFrame, case_load: pd.DataFrame, units: LoadUnits,
               netted: pd.DataFrame) -> tuple[pd.DataFrame, list[pd.DataFrame], pd.DataFrame, set]:
    """
    Returns (load targets, the load units' Gen-table target rows [keyed, PWB-only], area report, ObjectIDs of the
    PWB's non-conforming loads). netted: the EPC's Closed netted gens (netted_gens()).
    """
    # Non-conforming is decided by key: a PWB load flagged in either case is out of both cases' totals (and so is an
    # EPC load flagged, or with a flagged PWB key), unless MATCH_TOTAL_LOAD counts them all.
    if SCALE_NONCONFORMING:
        nonc_ids, epc_nonc = set(), pd.Series(False, index=epc_load.index)
    else:
        epc_flagged = ~conforming(epc_load)
        flagged_in_either = ~conforming(case_load) | case_load['ObjectID'].isin(epc_load.loc[epc_flagged, 'ObjectID'])
        nonc_ids = set(case_load.loc[flagged_in_either, 'ObjectID'])
        epc_nonc = epc_flagged | epc_load['ObjectID'].isin(nonc_ids)
    is_nonc = case_load['ObjectID'].isin(nonc_ids)
    case_nonc = case_load[is_nonc]
    pwb_only = units.pwb_only
    # Those with a key in the EPC take its status and MW 1:1 (target rows), unless Open in both cases (nothing to
    # change); the rest keep their seed values.
    epc_status = case_nonc['ObjectID'].map(epc_load.set_index('ObjectID')['Status'])
    keyed = epc_status.notna() & ~((epc_status == 'Open') & (case_nonc['Status'] == 'Open'))
    nonc_rows = nonconforming_targets(epc_load, case_nonc[keyed])
    planned_nonc = _planned_nonconforming(case_nonc, keyed, nonc_rows)
    shift = nonconforming_shift(epc_load[epc_nonc], planned_nonc) if MATCH_TOTAL_LOAD else None
    load, report = load_targets(_with_units(epc_load[~epc_nonc], pd.concat([units.epc_only, netted])),
                                _with_units(case_load[~is_nonc], pwb_only), no_mvar=pwb_only['ObjectID'], shift=shift)
    scaled = load_unit_scaled(pwb_only, load)
    load = load.drop(index=pwb_only['ObjectID'].tolist())
    report = _load_unit_report(_netted_report(report, netted), units.pwb, units.keyed_rows, scaled)
    epc_only = epc_load[epc_nonc & case_tables.closed(epc_load) & ~epc_load['ObjectID'].isin(case_load['ObjectID'])]
    epc_only = epc_only[(epc_only[['SMW', 'SMvar']].fillna(0.0) != 0).any(axis=1)]      # Not those carrying nothing.
    report = _nonconforming_report(report, case_nonc, keyed, nonc_rows, epc_only)
    if shift is not None:
        report = _total_load_report(report, case_nonc, planned_nonc, shift)
    return pd.concat([load, nonc_rows]), [units.keyed_rows, scaled], report, nonc_ids
