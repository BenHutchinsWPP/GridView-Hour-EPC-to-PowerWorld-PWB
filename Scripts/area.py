"""
Step 02 targets: scale the PWB to the GridView hour by area, not element by element.

Topology is not matched: nothing is created or deleted, and no branch or load is opened or closed to match the
GridView hour, except non-conforming loads whose key is in the EPC (they take its status). Loads outside the main
island are also turned off (scale.turn_off_islanded()). The rules (load and gen targets per area, unit commitment,
make-up, balancing the swing) are in ReadMe.md, "Area Mode".

Working tables are in the shape Scripts/scale.py expects (see its docstring), plus AreaNumber, GenType and Method.
"""
from collections.abc import Callable, Collection, Iterable, Sequence
from collections.abc import Set as AbstractSet
from typing import Any
from pathlib import Path
import numpy as np
import pandas as pd
from . import hydro, prep, pw, scale

# ------------------ GenType ------------------
GEN_TYPES = ['Solar', 'Hydro', 'Wind', 'Thermal', 'Battery Storage', 'Unknown']

# Unit type letter code -> GenType. None: decided by the fuel type instead.
# From CaseBridge core/schemas/codes/generator_codes.json (technology list, its `group`), which also has each code's
# EPC and PowerWorld integer. Deviations from those groups are marked DECIDE: they are judgment calls for the owner.
UNIT_GENTYPE: dict[str, str | None] = {
    # Thermal
    'ST': 'Thermal', 'CA': 'Thermal', 'XC': 'Thermal', 'CC': 'Thermal', 'IC': 'Thermal', 'IT': 'Thermal',
    'GT': 'Thermal', 'JE': 'Thermal', 'CS': 'Thermal', 'BT': 'Thermal', 'CT': 'Thermal',
    # Hydro
    'HY': 'Hydro', 'HA': 'Hydro', 'HB': 'Hydro', 'HK': 'Hydro',
    'PS': 'Hydro',              # DECIDE: pumped storage. CaseBridge groups it as Storage.
    # Wind
    'WT': 'Wind', 'W1': 'Wind', 'W2': 'Wind', 'W3': 'Wind', 'W4': 'Wind', 'WS': 'Wind',
    # Solar
    'PV': 'Solar', 'P2': 'Solar', 'P3': 'Solar', 'P4': 'Solar',
    'CP': 'Solar',              # DECIDE: concentrated solar. CaseBridge groups it as Storage.
    # Battery Storage
    'BA': 'Battery Storage', 'FW': 'Battery Storage', 'ES': 'Battery Storage', 'CE': 'Battery Storage',
    # Not generation by type: never decided by fuel.
    'SC': 'Unknown', 'SV': 'Unknown',   # DECIDE: condensers, SVCs.
    'MP': 'Unknown',            # Motors / pumps: load while in LOAD_UNIT_TYPES; Unknown generation if taken out of it.
    'DC': 'Unknown',            # DC ties: never scaled (MANUAL_UNIT_TYPES).
    # Unit type unstated or generic: use the fuel.
    'UN': None, 'OT': None, 'FC': None, '': None,
}

# Fuel type letter code -> GenType, used when the unit type gives None (or is not in UNIT_GENTYPE).
# From the same file (fuel list, its `group`): Coal, oil, gas, nuclear, geothermal, waste heat and biomass are Thermal.
FUEL_GENTYPE: dict[str, str] = {
    **{c: 'Thermal' for c in ['ANT', 'BIT', 'LIG', 'SGC', 'SUB', 'WC', 'RC',            # Coal
                              'DFO', 'JF', 'KER', 'PC', 'PG', 'RFO', 'WO',              # Oil
                              'SGP', 'BFG', 'NG', 'OG',                                 # Gas
                              'AB', 'MSW', 'OBS', 'WDS', 'OBL', 'SLW', 'BLQ', 'WDL', 'LFG', 'OBG',  # Biomass
                              'GEO', 'NUC', 'PUR', 'WH', 'TDF']},
    'WAT': 'Hydro', 'WPS': 'Hydro',
    'SUN': 'Solar',
    'WND': 'Wind',
    'MWH': 'Battery Storage',
    'UN': 'Unknown', 'OTH': 'Unknown', '': 'Unknown',
}

# Unit types left out of the scaling, in both cases: adjusted by hand.
MANUAL_UNIT_TYPES = {'DC'}

# Unit types which are load modelled as gens (motors / pumps: MWSetPoint < 0 is a load of -MWSetPoint). They never take
# part in generation: they are area load (build_targets()). [] = they are ordinary generation (Unknown, for MP).
LOAD_UNIT_TYPES = {'MP'}
LOAD_UNIT = 'Load unit'     # classify_gen_type() of a gen whose unit type is in LOAD_UNIT_TYPES.

# Stop before scaling if more than this share of the EPC's generation (|MW|) has no GenType: its unit & fuel codes are
# probably blank, and every typed bucket in the PWB would be scaled to 0. 1.0 turns the check off.
MAX_UNKNOWN_SHARE = 0.5

# A gen whose key (ObjectID) is in both cases takes the PWB's UnitTypeCode and FuelTypeCode in the EPC too, so both
# cases classify it the same way (the EPC's codes are often missing or wrong). False: each case keeps its own codes.
GEN_TYPES_FROM_PWB = True

def pwb_gen_types(epc_gen: pd.DataFrame, case_gen: pd.DataFrame) -> pd.DataFrame:
    """epc_gen with the UnitTypeCode and FuelTypeCode of case_gen's gen of the same ObjectID, where there is one."""
    pwb = case_gen.drop_duplicates('ObjectID').set_index('ObjectID')
    keyed = epc_gen['ObjectID'].isin(pwb.index)
    out = epc_gen.copy()
    for c in ('UnitTypeCode', 'FuelTypeCode'):
        out.loc[keyed, c] = out.loc[keyed, 'ObjectID'].map(pwb[c])
    differ = keyed & ((_code(out['UnitTypeCode']) != _code(epc_gen['UnitTypeCode'])) | (_code(out['FuelTypeCode']) != _code(epc_gen['FuelTypeCode'])))
    was, now = classify_gen_type(epc_gen), classify_gen_type(out)
    moved = (now != was) & keyed & closed(epc_gen)          # Only Closed gens carry target MW.
    mw = epc_gen['MWSetPoint'].fillna(0.0).abs()
    if not keyed.any():
        print('Gen types: no EPC gen has a key in the PWB; each case keeps its own unit/fuel codes.')
    elif differ.any():
        top = mw[moved].sort_values(ascending=False).index[:5]
        biggest = ', '.join(f'{epc_gen.at[i, "ObjectID"]} {was[i]} -> {now[i]} ({mw[i]:,.0f} MW)' for i in top)
        print(f'Gen types: {differ.sum()} of the {keyed.sum()} EPC gens with a key in the PWB had other unit/fuel codes; '
              f'using the PWB\'s ({moved.sum()} Closed change GenType, {mw[moved].sum():,.0f} MW' + (f'; biggest: {biggest}' if biggest else '') + ').')
    return out

def _code(s: pd.Series) -> pd.Series:
    """'HY', 'hy ', 'HY (Hydraulic Turbine)' -> 'HY'. Missing -> ''."""
    return s.fillna('').astype(str).str.strip().str.split(' ', n=1).str[0].str.upper()

def classify_gen_type(df: pd.DataFrame) -> pd.Series:
    """GenType of each gen, from its UnitTypeCode, else its FuelTypeCode. Codes in neither map are Unknown. LOAD_UNIT_TYPES: LOAD_UNIT."""
    by_unit = _code(df['UnitTypeCode']).map(UNIT_GENTYPE)
    by_fuel = _code(df['FuelTypeCode']).map(FUEL_GENTYPE)
    return by_unit.fillna(by_fuel).fillna('Unknown').where(~is_load_unit(df), LOAD_UNIT)

def is_load_unit(df: pd.DataFrame) -> pd.Series:
    """Gens whose UnitTypeCode is in LOAD_UNIT_TYPES (all False for a table without UnitTypeCode)."""
    if 'UnitTypeCode' not in df:
        return pd.Series(False, index=df.index)
    return _code(df['UnitTypeCode']).isin(LOAD_UNIT_TYPES)

# ------------------ Fields read from each case ------------------
_KEY = ['ObjectID', 'BusNum', 'BusName', 'NomkV', 'ID', 'AreaNumber']
LOAD_FIELDS = [*_KEY, 'Status', 'AGC', 'DistStatus', *scale.SCALED['Load']]
GEN_FIELDS = [*_KEY, 'Status', 'MW', 'MWSetPoint', 'MWMax', 'MWMin', 'UnitTypeCode', 'FuelTypeCode']

LOAD_P = ['SMW', 'IMW', 'ZMW']
LOAD_Q = ['SMvar', 'IMvar', 'ZMvar']

def read_case(SimAuto: pw.SimAutoApi) -> dict[str, pd.DataFrame]:
    """Loads & gens of the open case (PWB, or an EPC opened in PowerWorld)."""
    return {'Load': pw.get_df(SimAuto, 'Load', LOAD_FIELDS), 'Gen': pw.get_df(SimAuto, 'Gen', GEN_FIELDS)}

def closed(df: pd.DataFrame) -> pd.Series:
    return df['Status'] == 'Closed'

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
# False: they are left out of both cases' area totals. Those whose key is in the EPC take its status and MW/Mvar 1:1
# (nonconforming_targets()); the others keep their seed values.
SCALE_NONCONFORMING = False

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
    for c in ['IMW', 'IMvar', 'ZMW', 'ZMvar', 'DistMWInput', 'DistMvarInput']:
        df[f'{c}_Target'] = 0.0
    df['SMW_Target'], df['SMvar_Target'] = df['Basis MW'], df['Basis Mvar']
    df['Planned MW'] = df['SMW_Target']
    df['Status_Target'] = e['Status'].to_numpy()
    df['DistStatus_Target'] = 'Open'
    for c in [*scale.STATUS['Load'], *scale.SCALED['Load']]:
        df[f'{c}_Seed'] = df[c]
    df['ExclusionReason'] = ''
    df['Nonconforming'] = True
    return df.set_index('ObjectID')

LOAD_FACTOR_WARNING = 5.0       # Warn where an area's loads of one sign are scaled up by more than this (and by over 10 MW).

def load_targets(epc_load: pd.DataFrame, case_load: pd.DataFrame, no_mvar: Collection[str] = ()) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Returns (targets, area report). targets holds the case's Closed loads. Open loads aren't scaled.
    An EPC load counts by its SMW and SMvar only: GridView ignores its I, Z and dist gen. The seed side sums S + I + Z.
    no_mvar: ObjectIDs which take no share of an area's fallback Mvar (sign_share(): the load units, whose Mvar is set by the solution).
    """
    epc = epc_load.assign(P=epc_load['SMW'].fillna(0.0).where(closed(epc_load), 0.0),
                          Q=epc_load['SMvar'].fillna(0.0).where(closed(epc_load), 0.0))
    df = case_load[closed(case_load)].copy()
    df['P'] = df[LOAD_P].sum(axis=1)
    df['Q'] = df[LOAD_Q].sum(axis=1)

    # Basis: a load whose key is in the EPC starts from its EPC value (0 if Open there), any other from its seed value.
    epc_by_id = epc.set_index('ObjectID')
    in_epc = df['ObjectID'].isin(epc_by_id.index)
    df['Method'] = np.where(in_epc, 'Key', 'Seed')
    df['Basis MW'] = df['ObjectID'].map(epc_by_id['P']).where(in_epc, df['P'])
    df['Basis Mvar'] = df['ObjectID'].map(epc_by_id['Q']).where(in_epc, df['Q'])

    # Then each area's positive and negative basis is scaled to the EPC's totals, for MW and for Mvar. See sign_share().
    # Where every key matches, the factors are 1 and each load gets its own EPC value.
    tgt = pd.concat([netted_sign_totals(epc, case_load, 'P', 'MW'), netted_sign_totals(epc, case_load, 'Q', 'Mvar')], axis=1)
    seed = pd.concat([sign_totals(df['P'], df['AreaNumber'], 'MW'), sign_totals(df['Q'], df['AreaNumber'], 'Mvar')], axis=1)
    df['SMW_Target'] = sign_share(df['Basis MW'], df['AreaNumber'], tgt['MW +'], tgt['MW -'])
    # Mvar of a sign which no load in the area has is spread over its zero-Mvar loads in proportion to |MW|.
    df['SMvar_Target'] = sign_share(df['Basis Mvar'], df['AreaNumber'], tgt['Mvar +'], tgt['Mvar -'],
                                    fallback=df['Basis MW'].abs().where(~df['ObjectID'].isin(no_mvar), 0.0))

    for c in ['IMW', 'IMvar', 'ZMW', 'ZMvar', 'DistMWInput', 'DistMvarInput']:
        df[f'{c}_Target'] = 0.0
    df['Planned MW'] = df['SMW_Target']             # What the plan placed. Never rescaled: areas() measures the balances against it.
    df['Status_Target'] = df['Status']
    df['DistStatus_Target'] = 'Open'
    for c in [*scale.STATUS['Load'], *scale.SCALED['Load']]:
        df[f'{c}_Seed'] = df[c]
    df['ExclusionReason'] = ''
    df['Nonconforming'] = False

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
        'EPC Loads': epc[closed(epc)].groupby('AreaNumber').size(),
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
    df = units[[c for c in [*_KEY, 'Status'] if c in units]].copy()
    for c in scale.SCALED['Load']:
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
    df['GenType'], df['Method'] = LOAD_UNIT, method
    if LOAD_UNIT_TYPES:     # Decided by key: a unit coded otherwise in this case is still a load unit (areas() reads the code).
        df['UnitTypeCode'] = df['UnitTypeCode'].where(is_load_unit(df), sorted(LOAD_UNIT_TYPES)[0])
    df['Basis Status'] = df['Status_Target'] = status.to_numpy()
    df['Basis MW'] = df['MWSetPoint_Target'] = df['Planned MW'] = np.where(status.to_numpy() == 'Closed', mw.to_numpy(), 0.0)
    df['MWSetPoint'] = df['MWSetPoint'].where(closed(df), 0.0)      # Open units are at 0 MW, as the engine expects.
    df['Status_Seed'], df['MWSetPoint_Seed'] = df['Status'], df['MWSetPoint']
    df['ExclusionReason'] = ''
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
    seed = case_units[closed(case_units) & case_units['ObjectID'].isin(keyed.index)]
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

# ------------------ Netted gens ------------------
# EPC gens with one of these IDs stand for behind-the-meter distributed generation, which the PWB has no gens for: its
# loads are already net of it. Their MW comes off their area's load target (netted_gens()) instead of being generation.
# Compared upper-cased and stripped. Empty = off: they are ordinary gens, matched by area & GenType.
NETTED_GEN_IDS: set[str] = set()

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

# ------------------ Gen targets ------------------
def capacity_share(target: float, cap: pd.Series) -> pd.Series:
    """Spreads target (>= 0) over units in proportion to cap (>= 0): the same fraction of cap on each, at most all of it."""
    total = cap.sum()
    return cap * (min(target / total, 1.0) if total > 0 else 0.0)

def gen_keys(df: pd.DataFrame) -> tuple[pd.Series, pd.Series]:
    """(AreaNumber, GenType) of each gen; one area / one group for a table without the columns (some test tables)."""
    area = df['AreaNumber'] if 'AreaNumber' in df else pd.Series(0, index=df.index)
    group = classify_gen_type(df) if 'UnitTypeCode' in df and len(df) else pd.Series('All', index=df.index, dtype=object)
    return area, group

def proportional_fill(target: float, weight: np.ndarray, cap: np.ndarray) -> np.ndarray:
    """
    Spreads target (>= 0) over units in proportion to weight (>= 0), at most cap each (>= 0): units which reach their cap
    stay there and the rest is spread again over the others. Units with weight 0 get 0. Less than target if all are capped.
    """
    x = np.zeros(len(weight))
    free = weight > 0
    remaining = target
    while free.any() and remaining > 1e-9:
        share = np.where(free, remaining * weight / weight[free].sum(), 0.0)
        over = free & (share > cap)
        if not over.any():
            x[free] = share[free]
            break
        x[over] = cap[over]
        remaining -= cap[over].sum()
        free &= ~over
    return x

def spread_by_group(ask: pd.Series, mw: pd.Series, cap: pd.Series, area: pd.Series, group: pd.Series,
                    spill_all: bool = True) -> tuple[pd.Series, float]:
    """
    Places ask (MW, + or -, a Series by (AreaNumber, Group)) on gens with output mw (> 0), area and group, in proportion
    to mw, never above cap or below 0. What a group's own units can't take is spread over the rest of its area's
    gens, and (spill_all) what the area can't take over every gen. At the area stage, what is left going up and what
    is left going down are placed separately, each away from the groups asked to go the other way, so one group's
    move never undoes another's. Returns (MW change per gen, MW not placed: net of up and down).
    """
    m, c = mw.to_numpy(dtype=float), np.nan_to_num(cap.to_numpy(dtype=float), nan=0.0)
    x = np.zeros(len(m))
    by_group = pd.Series(m).groupby([area.to_numpy(), group.to_numpy()]).indices if len(m) else {}
    by_area = pd.Series(m).groupby(area.to_numpy()).indices if len(m) else {}
    def place(a: float, rows: pd.Index | np.ndarray | Sequence[int]) -> float:
        if abs(a) < 1e-9 or not len(rows):
            return a
        if a > 0:
            add = proportional_fill(a, m[rows], np.clip(c[rows] - m[rows] - x[rows], 0.0, None))
        else:
            add = -proportional_fill(-a, m[rows], np.clip(m[rows] + x[rows], 0.0, None))
        x[rows] += add
        return a - add.sum()
    left: dict = {}         # area -> {sign: (MW left, groups asked that way)}
    for (a, g), v in zip(ask.index, ask.to_numpy()):
        rest = place(v, by_group.get((a, g), []))
        sign = 1 if v > 0 else -1
        mw_left, groups = left.setdefault(a, {}).get(sign, (0.0, set()))
        left[a][sign] = (mw_left + rest, groups | {g})
    total = 0.0
    for a, signs in left.items():
        rows = np.asarray(by_area.get(a, []), dtype=int)
        for sign, (v, _) in signs.items():
            other = signs.get(-sign, (0.0, set()))[1]
            total += place(v, rows[~np.isin(group.to_numpy()[rows], list(other))] if len(rows) else rows)
    if spill_all:
        total = place(total, np.arange(len(m)))
    return pd.Series(x, index=mw.index), float(total)

def spread_evenly(total: float, mw: pd.Series, cap: pd.Series, area: pd.Series, group: pd.Series) -> tuple[pd.Series, float]:
    """total MW onto gens by one factor on mw (each area & group asked its share of total by its mw), spread_by_group()."""
    if not mw.sum() > 0:
        return pd.Series(0.0, index=mw.index), float(total)
    ask = (mw * (total / mw.sum())).groupby([area, group]).sum()
    return spread_by_group(ask, mw, cap, area, group)

def scalable_gens(df: pd.DataFrame) -> pd.DataFrame:
    """All gens but the giant swing, MANUAL_UNIT_TYPES and the load units (LOAD_UNIT_TYPES)."""
    return df[(df['ID'] != prep.SWING_ID) & ~_code(df['UnitTypeCode']).isin(MANUAL_UNIT_TYPES) & ~is_load_unit(df)]

# ------------------ Unit commitment ------------------
# Per (area, GenType) bucket, which PWB units are online is chosen to fit the target, rather than kept from the seed.
COMMIT = True       # False: keep every unit's seed status.
# Two dispatch modes per GenType (dispatch_bucket()).
# Capacity: one injection group. Every unit with capacity online, all at the same % of MWMax (|MWMin| for a negative
# target), whatever each unit's EPC MW or status.
CAPACITY_TYPES = {'Wind', 'Solar', 'Battery Storage'}
# At a target of 0, these go offline. The other CAPACITY_TYPES keep their seed statuses, at 0 MW.
OFF_AT_ZERO_TYPES = {'Wind', 'Solar', 'Battery Storage'}
# Match (every other type: Thermal, Hydro, Unknown): units take their EPC MW key by key, the rest their seed MW, and the
# group is scaled to its total. Units are committed as follows when a group has nothing to scale, or is capped.
# They start from the seed's online units, so that the target is at most COMMIT_MAX_CF of the
# online MWMax and no more units are online than that needs. Units online in the EPC (same key) are preferred:
# scaling up brings on offline units which are online in the EPC first, then the biggest;
# scaling down takes off online units which are offline in the EPC first, then the smallest.
COMMIT_MAX_CF = 0.9
# Warn when a group is scaled below this fraction of its basis: its units stay online at low output (maybe under MWMin).
LOW_FACTOR_WARNING = 0.3

def commit(rows: pd.DataFrame, target: float, gen_type: str, epc_online: set) -> pd.Series:
    """
    Which units of one bucket are online (True) for `target` MW. Only units with capacity in the direction of the
    target count (MWMax > 0, or MWMin < 0 for a negative target); units without keep their seed status.
    """
    cap = (rows['MWMax'] if target >= 0 else -rows['MWMin']).fillna(0.0).clip(lower=0)
    able = cap > 0
    online = closed(rows).copy()
    if gen_type in CAPACITY_TYPES:
        if target != 0:
            online[able] = True
        elif gen_type in OFF_AT_ZERO_TYPES:
            online[able] = False
        return online
    if target == 0:     # Not by the loop below: the sum of what is left can be off by float residue.
        online[able] = False
        return online

    need = abs(target) / COMMIT_MAX_CF
    on = online[able]
    have = cap[on[on].index].sum()
    in_epc = rows['ObjectID'].isin(epc_online)
    if have < need:     # Scaling up: online in the EPC first, then the biggest.
        off = on[~on].index
        for i in pd.DataFrame({'epc': in_epc[off], 'cap': cap[off]}).sort_values(['epc', 'cap'], ascending=False).index:
            if have >= need:
                break
            online[i] = True
            have += cap[i]
    else:               # Scaling down: offline in the EPC first, then the smallest, while the rest still cover the target.
        up = on[on].index
        for i in pd.DataFrame({'epc': in_epc[up], 'cap': cap[up]}).sort_values(['epc', 'cap']).index:
            if have - cap[i] < need:
                continue    # Too big to take off: a smaller one later may still go.
            online[i] = False
            have -= cap[i]
    return online

def dispatch_bucket(rows: pd.DataFrame, target: float, gen_type: str, epc_online: set) -> tuple[pd.Series, pd.Series, str]:
    """
    (Status_Target, MWSetPoint_Target, method) of one (area, GenType) bucket's units, from their basis (gen_targets()).
    'Scaled': the online units' basis MW is scaled by one factor to the target, capped at MWMax (the rest spread over
    the others). Any MW still left brings offline units online by commit() and shares it over them by capacity.
    'Capacity': CAPACITY_TYPES always (their basis is ignored); other types only when there is nothing to scale (target
    0, or no online basis MW in the target's direction). Units are committed by commit() and share the target in
    proportion to MWMax (|MWMin| for a negative target), following each GenType's dispatch rules.
    (Every group scales from its basis, keys or not: decided by Fable 2026-11-15. The seed dispatch is a solved operating
    point, scaling it stays close to that, and one rule for all groups is predictable.)
    Units with a basis of the opposite sign (e.g. storage charging in a generating bucket) keep it.
    """
    status = rows['Basis Status'].copy()
    basis = rows['Basis MW']
    sign = 1.0 if target >= 0 else -1.0
    cap = (rows['MWMax'] if target >= 0 else -rows['MWMin']).fillna(0.0).clip(lower=0)
    along = (basis * sign).clip(lower=0)                # Basis in the target's direction.
    against = basis.where(basis * sign < 0, 0.0)        # Kept as it is.
    want = abs(target - against.sum())

    if target != 0 and along.sum() > 0 and gen_type not in CAPACITY_TYPES:
        factor = want / along.sum()
        if factor < LOW_FACTOR_WARNING:
            print(f'WARNING: area {rows["AreaNumber"].iloc[0]} {gen_type} scaled to {factor:.0%} of its basis; '
                  f'its units stay online at low output.')
        fill = proportional_fill(want, along.to_numpy(float), cap.where(cap > along, along).to_numpy(float))
        mw = against + sign * pd.Series(fill, index=rows.index)
        left = want - (mw - against).abs().sum()
        if left > 1e-6 and COMMIT:
            off = rows[status != 'Closed']
            extra = commit(off.assign(Status='Open'), sign * left, gen_type, epc_online)
            extra = extra[extra].index
            mw[extra] = sign * capacity_share(left, cap[extra])
            status[extra] = 'Closed'
        return status, mw, 'Scaled'

    if COMMIT:
        status = pd.Series(np.where(commit(rows.assign(Status=status), target, gen_type, epc_online), 'Closed', 'Open'),
                           index=rows.index)
    on = status == 'Closed'
    mw = pd.Series(0.0, index=rows.index)
    mw[on] = sign * capacity_share(abs(target), cap[on])
    return status, mw, 'Capacity'

def gen_targets(epc_gen: pd.DataFrame, case_gen: pd.DataFrame,
                repack: Callable[[pd.DataFrame], None] | None = None) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Returns (targets, bucket report). targets holds the case's gens which are online now or after commitment,
    except the giant swing and DC ties.
    repack: called on the working table (every scalable gen) after the make-up, to change Status_Target and
    MWSetPoint_Target within the plan (hydro.pack()); what it sets is part of the plan (Planned MW).
    """
    epc_gen, case_gen = scalable_gens(epc_gen), scalable_gens(case_gen)
    epc = epc_gen.assign(GenType=classify_gen_type(epc_gen), P=epc_gen['MWSetPoint'].fillna(0.0).where(closed(epc_gen), 0.0))
    # With GEN_TYPES_FROM_PWB a keyed gen has the PWB's codes, Unknown in both cases alike (its PWB unit takes its MW), so
    # only the EPC-only gens can leave typed PWB buckets without their EPC MW.
    own_codes = ~epc['ObjectID'].isin(case_gen['ObjectID']) if GEN_TYPES_FROM_PWB else pd.Series(True, index=epc.index)
    unknown, total = epc.loc[(epc['GenType'] == 'Unknown') & own_codes, 'P'].abs().sum(), epc['P'].abs().sum()
    if unknown > MAX_UNKNOWN_SHARE * total:
        raise ValueError(f'{unknown:.0f} MW of the EPC\'s {total:.0f} MW of generation has no GenType (its unit and fuel codes '
                         f'are blank or unknown). Scaling would take the rest of the fleet offline. Map the codes in '
                         f'[area.unit_gentype] / [area.fuel_gentype] in settings.toml, or raise [area] max_unknown_share.')
    epc_online = set(epc.loc[closed(epc), 'ObjectID'])

    df = case_gen.copy()
    df['GenType'] = classify_gen_type(df)
    # Basis: a unit whose key is in the EPC starts from its EPC status (with COMMIT) and MW, any other from its seed's.
    by_id = epc.set_index('ObjectID')
    in_epc = df['ObjectID'].isin(by_id.index)
    df['Method'] = np.where(in_epc, 'Key', 'Seed')
    df['Basis Status'] = df['ObjectID'].map(by_id['Status']).where(in_epc & COMMIT, df['Status'])
    df['Basis MW'] = df['ObjectID'].map(by_id['P']).where(in_epc, df['MWSetPoint']).where(df['Basis Status'] == 'Closed', 0.0)
    df['Status_Target'] = df['Basis Status']
    df['MWSetPoint_Target'] = df['Basis MW']

    keys = ['AreaNumber', 'GenType']
    tgt = epc.groupby(keys)['P'].sum()
    bucket_method = {}
    for bucket, rows in df.groupby(keys):
        t = float(tgt.get(bucket, 0.0))
        status, mw, bucket_method[bucket] = dispatch_bucket(rows, t, str(bucket[1]), epc_online)
        df.loc[rows.index, 'Status_Target'] = status
        df.loc[rows.index, 'MWSetPoint_Target'] = mw.where(status == 'Closed', 0.0)
    own = df.groupby(keys)['MWSetPoint_Target'].sum()       # What each bucket's own units took.
    own_mw = df['MWSetPoint_Target'].copy()
    if MAKEUP:
        # What a bucket's own units can't take (no PWB units, or capped at MWMax) goes onto the area's other GenTypes:
        # first their online units, in proportion to MW; then, for what is still left going up, the other buckets with
        # offline units are re-dispatched with a bigger target, so commit() brings units online by the usual rules.
        unmet = tgt.sub(own, fill_value=0.0)
        unmet = unmet[unmet.abs() >= 1e-6]
        on = df[(df['Status_Target'] == 'Closed') & (df['MWSetPoint_Target'] > 0)]
        if len(unmet) and len(on):
            mw = on['MWSetPoint_Target']
            df.loc[on.index, 'MWSetPoint_Target'] += spread_by_group(
                unmet, mw, on['MWMax'].where(on['MWMax'] > mw, mw), on['AreaNumber'], on['GenType'], spill_all=False)[0]
        left = unmet.groupby(level='AreaNumber').sum().sub(
            (df['MWSetPoint_Target'] - own_mw).groupby(df['AreaNumber']).sum(), fill_value=0.0)
        for a, mw_left in left[left > 1e-6].items():
            short = set(unmet[unmet > 0].xs(a, level='AreaNumber').index) if a in unmet.index.get_level_values(0) else set()
            rows_a = df[(df['AreaNumber'] == a) & ~df['GenType'].isin(short)]
            off_cap = rows_a['MWMax'].where(rows_a['Status_Target'] != 'Closed', 0.0).clip(lower=0).groupby(rows_a['GenType']).sum()
            off_cap = off_cap[(off_cap > 0) & ~off_cap.index.isin(CAPACITY_TYPES)]    # Not CAPACITY_TYPES: commit() would bring every unit online.
            for g, c in off_cap.items():
                rows = rows_a[rows_a['GenType'] == g]
                more = float(df.loc[rows.index, 'MWSetPoint_Target'].sum()) + mw_left * c / off_cap.sum()
                status, mw, _ = dispatch_bucket(rows, more, str(g), epc_online)
                df.loc[rows.index, 'Status_Target'] = status
                df.loc[rows.index, 'MWSetPoint_Target'] = mw.where(status == 'Closed', 0.0)
    if repack is not None:
        repack(df)
    df['Plan Make-up MW'] = df['MWSetPoint_Target'] - own_mw
    df['Planned MW'] = df['MWSetPoint_Target']      # What the plan placed. Never rescaled: areas() measures the balances against it.

    df['MWSetPoint'] = df['MWSetPoint'].where(closed(df), 0.0)   # Open units are at 0 MW, as the engine expects.
    df['Status_Seed'] = df['Status']
    df['MWSetPoint_Seed'] = df['MWSetPoint']
    df['ExclusionReason'] = ''

    on_seed, on_plan = closed(df), df['Status_Target'] == 'Closed'
    g = df.groupby(keys)
    report = pd.DataFrame({
        'Target MW': tgt,
        'Seed MW': g['MWSetPoint'].sum(),
        'Planned MW': g['MWSetPoint_Target'].sum(),
        'Make-up MW': g['Plan Make-up MW'].sum(),
        'Seed Online': on_seed.groupby([df[k] for k in keys]).sum(),
        'Planned Online': on_plan.groupby([df[k] for k in keys]).sum(),
        'Committed': (on_plan & ~on_seed).groupby([df[k] for k in keys]).sum(),
        'Decommitted': (on_seed & ~on_plan).groupby([df[k] for k in keys]).sum(),
        'Seed Online MWMax': df['MWMax'].where(on_seed, 0.0).groupby([df[k] for k in keys]).sum(),
        'Planned Online MWMax': df['MWMax'].where(on_plan, 0.0).groupby([df[k] for k in keys]).sum(),
        'All Units MWMax': g['MWMax'].sum(),
        'Basis MW': g['Basis MW'].sum(),
        'Key Gens': in_epc.groupby([df[k] for k in keys]).sum(),
        'EPC Online': epc[closed(epc)].groupby(keys).size(),
        'EPC Online MWMax': epc[closed(epc)].groupby(keys)['MWMax'].sum(),
    }).fillna(0.0)
    report = report[(report.drop(columns='All Units MWMax') != 0).any(axis=1)]   # Drop buckets with nothing online anywhere.
    report['Method'] = report.index.map(lambda k: bucket_method.get(k, ''))
    # Unmet: what the bucket's own units couldn't take. Planned includes what it took for the area's other buckets.
    report['Unmet MW'] = report['Target MW'] - (report['Planned MW'] - report['Make-up MW'])
    df = df.drop(columns='Plan Make-up MW')
    # Units offline before and after aren't touched.
    df = df[on_seed | on_plan]
    return df.set_index('ObjectID'), report.reset_index()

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
    epc_gen, case_gen = scalable_gens(epc_gen), scalable_gens(case_gen)
    epc = epc_gen[closed(epc_gen)].assign(GenType=classify_gen_type(epc_gen[closed(epc_gen)]), MW=lambda d: d['MWSetPoint'].fillna(0.0))
    case = case_gen.assign(GenType=classify_gen_type(case_gen), MW=case_gen['MWSetPoint'].where(closed(case_gen), 0.0))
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
                  island_by_bus: pd.Series | None = None, hydro_priority: pd.DataFrame | None = None) -> tuple[dict, dict]:
    """
    Returns (targets {'Gen', 'Load'} for scale.iterate_to_gen_load_targets(), reports {'area_load', 'area_gen', ...}).
    reports['shortfall']: the `shortfall` sheet (shortfall()).
    hydro_priority (hydro.read_priority()): the listed Hydro units are re-dispatched by priority within the plan
    (hydro.pack(), with hydro.MODE); reports['hydro'] is the `hydro` sheet (empty without it, or with MODE 'off').
    EPC gens with an ID in NETTED_GEN_IDS and no key in the PWB are taken off their area's load target (netted_gens()).
    reports['nonconforming']: ObjectIDs of the main island's non-conforming loads (flagged in either case; empty with
    SCALE_NONCONFORMING). They are out of the area totals, the balances and the make-up; those with a key in the EPC are
    target rows (Nonconforming True, Method 'EPC 1:1': the EPC's status and MW/Mvar), the rest are left as is.
    Gens on swing_buses (the slack bus) are left out of both cases: the solution sets their MW, and swing balancing
    deals with what they carry.
    island_by_bus (scale.seed_islands()): the PWB's gens/loads outside the main island take no share of the targets
    (the main island's units carry the whole area target), and are left out of the area seed totals, like
    non-conforming loads. Those Closed in the seed are added back as excluded rows targeted Open at 0 MW (turned off
    before scaling), so the log names them (scale.island_reason()); reports['islanded'] has their seed MW per
    (AreaNumber, Group). The EPC's gens/loads on such buses are left out of the targets too (scale.epc_off_island(); an
    EPC bus not in the seed keeps counting): reports['islanded_epc'] has the MW the targets would have counted
    (Closed; not DC ties, swing-bus gens, or non-conforming loads) per (AreaNumber, Group).
    """
    epc = dict(epc)
    if GEN_TYPES_FROM_PWB:
        epc['Gen'] = pwb_gen_types(epc['Gen'], case['Gen'])
    off = {t: scale.epc_off_island(epc[t], island_by_bus) for t in ('Gen', 'Load')}
    og, ol = epc['Gen'][off['Gen']], epc['Load'][off['Load']]
    is_net = netted_gens(epc['Gen'], case['Gen'])
    # Load units and netted gens: load, -MW (netted ones on a swing bus too, as loads there count).
    lu = og[closed(og) & (is_net[og.index] | (is_load_unit(og) & ~og['BusNum'].isin(swing_buses)))]
    og = scalable_gens(og[~is_net[og.index]])
    og = og[closed(og) & ~og['BusNum'].isin(swing_buses)]
    ol = ol[closed(ol)]
    if not SCALE_NONCONFORMING:
        ol = ol[conforming(ol)]
    islanded_epc = pd.concat([_by_group(og, og['MWSetPoint'].fillna(0.0), classify_gen_type(og)),
                              _by_group(ol, ol['SMW'].fillna(0.0)), _by_group(lu, -lu['MWSetPoint'].fillna(0.0))])
    islanded_epc = islanded_epc.groupby(level=['AreaNumber', 'Group']).sum()    # Load units and loads share an area's Load row.
    if off['Gen'].any() or off['Load'].any():
        print(f"EPC: {off['Gen'].sum()} gens ({og['MWSetPoint'].sum():.1f} MW) and {off['Load'].sum()} loads ({ol['SMW'].sum():.1f} MW) "
              f"on buses outside the seed's main island left out of the targets.")
    netted = epc['Gen'][is_net & ~off['Gen'] & closed(epc['Gen'])]
    epc = {'Gen': epc['Gen'][~off['Gen'] & ~is_net], 'Load': epc['Load'][~off['Load']]}
    case_reason = {t: scale.island_reason(case[t], island_by_bus) for t in ('Gen', 'Load')}
    islanded = {t: case[t][case_reason[t] != ''].assign(ExclusionReason=case_reason[t]) for t in ('Gen', 'Load')}
    case = {t: case[t][case_reason[t] == ''] for t in ('Gen', 'Load')}
    epc_load, case_load = epc['Load'], case['Load']
    off_swing = lambda df: df[~df['BusNum'].isin(swing_buses)]
    # Load units (LOAD_UNIT_TYPES, after the PWB's codes were given to the EPC's keyed gens) are loads, not gens. A key in
    # both cases' load units: the EPC's status and MW 1:1, and out of both cases' load totals (unless Open in both:
    # nothing to change). The PWB-only ones (Closed) join the PWB's loads, the EPC-only ones (Closed) the EPC's.
    # Decided by key: a gen coded as a load unit in either case is one in both (they differ only without GEN_TYPES_FROM_PWB).
    lu_ids = set(epc['Gen'].loc[is_load_unit(epc['Gen']), 'ObjectID']) | set(case['Gen'].loc[is_load_unit(case['Gen']), 'ObjectID'])
    is_lu = lambda df: is_load_unit(df) | df['ObjectID'].isin(lu_ids)
    e_lu, c_lu = (off_swing(df[is_lu(df)]) for df in (epc['Gen'], case['Gen']))
    swing_gens = (epc['Gen'], case['Gen'])      # With the load units: a slack-bus motor still counts for swing_epc().
    epc['Gen'], case['Gen'] = epc['Gen'][~is_lu(epc['Gen'])], case['Gen'][~is_lu(case['Gen'])]
    lu_keyed = c_lu['ObjectID'].isin(e_lu['ObjectID'])
    lu_status = c_lu['ObjectID'].map(e_lu.drop_duplicates('ObjectID').set_index('ObjectID')['Status'])
    lu_rows = load_unit_targets(e_lu, c_lu[lu_keyed & ~((lu_status == 'Open') & (c_lu['Status'] == 'Open'))])
    lu_pwb = c_lu[~lu_keyed & closed(c_lu)]
    lu_epc = e_lu[~e_lu['ObjectID'].isin(c_lu['ObjectID']) & closed(e_lu)]
    # Non-conforming is decided by key: a PWB load flagged in either case is out of both cases' totals (and so is an
    # EPC load flagged, or with a flagged PWB key).
    if SCALE_NONCONFORMING:
        nonc_ids, epc_nonc = set(), pd.Series(False, index=epc_load.index)
    else:
        epc_flagged = ~conforming(epc_load)
        flagged_in_either = ~conforming(case_load) | case_load['ObjectID'].isin(epc_load.loc[epc_flagged, 'ObjectID'])
        nonc_ids = set(case_load.loc[flagged_in_either, 'ObjectID'])
        epc_nonc = epc_flagged | epc_load['ObjectID'].isin(nonc_ids)
    is_nonc = case_load['ObjectID'].isin(nonc_ids)
    case_nonc = case_load[is_nonc]
    load, load_report = load_targets(_with_units(epc_load[~epc_nonc], pd.concat([lu_epc, netted])),
                                     _with_units(case_load[~is_nonc], lu_pwb), no_mvar=lu_pwb['ObjectID'])
    lu_scaled = load_unit_scaled(lu_pwb, load)
    load = load.drop(index=lu_pwb['ObjectID'])
    load_report = _load_unit_report(_netted_report(load_report, netted), c_lu, lu_rows, lu_scaled)
    # Those with a key in the EPC take its status and MW 1:1 (target rows), unless Open in both cases (nothing to
    # change); the rest keep their seed values.
    epc_status = case_nonc['ObjectID'].map(epc_load.set_index('ObjectID')['Status'])
    keyed = epc_status.notna() & ~((epc_status == 'Open') & (case_nonc['Status'] == 'Open'))
    nonc_rows = nonconforming_targets(epc_load, case_nonc[keyed])
    load = pd.concat([load, nonc_rows])
    load_report = _nonconforming_report(load_report, case_nonc, keyed, nonc_rows)
    hydro_report = [pd.DataFrame(columns=hydro.REPORT_COLUMNS)]
    repack = (lambda df: hydro_report.append(hydro.pack(df, hydro_priority))) if hydro_priority is not None else None
    gen, gen_report = gen_targets(off_swing(epc['Gen']), off_swing(case['Gen']), repack)
    short = shortfall(off_swing(epc['Gen']), off_swing(case['Gen']), gen_report, gen['Planned MW'])
    gen = pd.concat([gen, lu_rows, lu_scaled])
    _warn_load_unit_limits(pd.concat([lu_rows, lu_scaled]))
    gen, load, islanded_mw = _add_islanded(gen, load, islanded['Gen'], islanded['Load'])
    return {'Gen': gen, 'Load': load}, {'area_load': load_report, 'area_gen': gen_report, 'islanded': islanded_mw, 'islanded_epc': islanded_epc,
                                        'nonconforming': nonc_ids, 'shortfall': short, 'swing': swing_epc(*swing_gens, swing_buses),
                                        'hydro': hydro_report[-1]}

def _warn_load_unit_limits(rows: pd.DataFrame) -> None:
    """One line naming each load unit planned past its MWMin or MWMax (not clamped: the plan keeps the EPC's / scaled MW)."""
    mw = rows['MWSetPoint_Target'].astype(float)
    past = []
    for name, bad in (('MWMin', mw < rows['MWMin'].astype(float) - 1e-6), ('MWMax', mw > rows['MWMax'].astype(float) + 1e-6)):
        limit = rows[name].astype(float)
        past += [f'{i} {mw[i]:.0f} MW ({name} {limit[i]:.0f})' for i in rows.index[bad.to_numpy()]]
    if past:
        print('WARNING: Load units planned past their MW limits: ' + ', '.join(past))

def _nonconforming_report(load_report: pd.DataFrame, case_nonc: pd.DataFrame, keyed: pd.Series,
                          nonc_rows: pd.DataFrame) -> pd.DataFrame:
    """
    load_report with the non-conforming columns (MW, per area): 'Left As Is MW' (seed MW of those which are not target
    rows), 'Set To EPC MW' and 'Set To EPC Loads' (their 1:1 target rows). An area with only non-conforming loads gets a row too.
    """
    mw = lambda df: df[closed(df)].assign(P=lambda d: d[LOAD_P].sum(axis=1)).groupby('AreaNumber')['P'].sum()
    cols = pd.DataFrame({'Left As Is MW': mw(case_nonc[~keyed]),
                         'Set To EPC MW': nonc_rows.groupby('AreaNumber')['SMW_Target'].sum(),
                         'Set To EPC Loads': nonc_rows.groupby('AreaNumber').size()})
    report = load_report.set_index('AreaNumber')
    index = report.index.union(pd.Index(case_nonc['AreaNumber'].unique(), name='AreaNumber'))
    report = report.reindex(index).fillna(0.0).join(cols.reindex(index)).fillna(0.0)
    return report.reset_index()

def swing_epc(epc_gen: pd.DataFrame, case_gen: pd.DataFrame, swing_buses: Collection[int]) -> pd.DataFrame:
    """
    The case's own slack gens (Closed, on swing_buses) whose key is also in the EPC: 'Seed MW' (their solved MW, or
    MWSetPoint if MW isn't read) and 'EPC MW' (0 if Open in the EPC; kept within _limits(): 0 to MWMax), by ObjectID. The balances aim each at its EPC MW
    (swing_goal()). Empty if the case has a giant swing: that one always aims at 0.
    """
    empty = pd.DataFrame(columns=['Seed MW', 'EPC MW'], dtype=float)
    if (case_gen['ID'] == prep.SWING_ID).any():
        return empty
    slack = case_gen[closed(case_gen) & case_gen['BusNum'].isin(swing_buses) & case_gen['ObjectID'].isin(epc_gen['ObjectID'])]
    if not len(slack):
        return empty
    epc = epc_gen.set_index('ObjectID')
    epc_mw = epc['MWSetPoint'].fillna(0.0).where(closed(epc), 0.0)
    seed = slack['MW'] if 'MW' in slack else slack['MWSetPoint']
    lo, hi = _limits(slack)
    goal = slack['ObjectID'].map(epc_mw).clip(lower=lo, upper=hi)     # Within its own limits (swing_goal()).
    return pd.DataFrame({'Seed MW': seed.to_numpy(dtype=float), 'EPC MW': goal.to_numpy(dtype=float)},
                        index=pd.Index(slack['ObjectID'], name='ObjectID'))

def _add_islanded(gen: pd.DataFrame, load: pd.DataFrame, i_gen: pd.DataFrame, i_load: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.Series]:
    """
    build_targets(): the islanded gens/loads Closed in the seed (a second island's slack gens too; not the giant
    swing), as excluded target rows targeted Open at 0 MW, which step 02 writes before scaling
    (scale.turn_off_islanded()). Returns (gen, load, their seed MW per (AreaNumber, Group)).
    """
    i_gen = i_gen[i_gen['ID'] != prep.SWING_ID]
    i_gen, i_load = i_gen[closed(i_gen)].copy(), i_load[closed(i_load)].copy()
    for df, table in ((i_gen, 'Gen'), (i_load, 'Load')):
        for c in [*scale.STATUS[table], *scale.SCALED[table]]:
            df[f'{c}_Seed'] = df[c]
            df[f'{c}_Target'] = df[c]
        scale.turn_off_targets(df, table, df.index == df.index)
    i_gen['GenType'] = classify_gen_type(i_gen)
    i_gen['Planned MW'], i_load['Planned MW'] = 0.0, 0.0
    i_load['Nonconforming'] = False
    mw = pd.concat([_by_gen(i_gen, i_gen['MWSetPoint']), _by_group(i_load, i_load[LOAD_P].sum(axis=1))])
    mw = mw.groupby(level=['AreaNumber', 'Group']).sum()        # Load units and loads share an area's Load row.
    scale.print_islanded({'Gen': len(i_gen), 'Load': len(i_load)}, set(i_gen['ExclusionReason']) | set(i_load['ExclusionReason']))
    join = lambda a, b: pd.concat([a, b.set_index('ObjectID')]) if len(b) else a
    return join(gen, i_gen), join(load, i_load), mw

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
        closed(df) & (df['DistStatus'] == 'Closed'), 0.0))

def unconverted_loads(case_load: pd.DataFrame) -> pd.DataFrame:
    """
    Closed loads still carrying constant current/impedance or distributed generation: what step 01 leaves none of, except
    loads it couldn't converge. An old Prepared.pwb (from before the constant-power conversion) has them all.
    """
    cols = ['IMW', 'IMvar', 'ZMW', 'ZMvar', 'DistMWInput', 'DistMvarInput']
    on = (case_load[cols] != 0).any(axis=1) | (case_load['DistStatus'] == 'Closed')
    return case_load[closed(case_load) & on]

def warn_unconverted_loads(case_load: pd.DataFrame) -> int:
    """Prints one warning if unconverted_loads() finds any (step 02 carries on: it ramps them to 0). Returns their count."""
    df = unconverted_loads(case_load)
    if len(df):
        dist = df['DistMWInput'].where(df['DistStatus'] == 'Closed', 0.0).sum()
        print(f'WARNING: Prepared.pwb has {len(df)} Closed loads with constant current/impedance or dist gen '
              f'({(df["IMW"] + df["ZMW"]).sum():,.0f} MW of I+Z, {dist:,.0f} MW of dist gen). '
              'Rerun step 01 (delete Prepared.pwb first if your settings haven\'t changed): it converts every load to constant power.')
    return len(df)

def dist_gen_removed(cleanup: pd.DataFrame) -> float:
    """MW of distributed generation a dist_gen_cleanup() table takes off the case (it injected only where Closed)."""
    return float(cleanup['DistMW_Seed'].sum()) if len(cleanup) else 0.0

AREAS_COLUMNS = ['AreaNumber', 'Group', 'Seed MW', 'Target MW', 'Unmet MW', 'Not Reached MW', 'Make-up MW', 'Balance MW', 'Final MW', 'Error MW',
                 'Target Mvar', 'Final Mvar', 'Online Seed', 'Online Final', 'Seed Loss MW', 'Est. Loss MW', 'Final Loss MW', 'Note']
LEDGER_TOL_MW = 1.0     # A row's Final further than this from its ledger is noted as unexplained.

def _gen_group(gen: pd.DataFrame) -> pd.Series:
    """Area ledger group of each gen: its GenType, 'Load' for a load unit."""
    group = classify_gen_type(gen)
    return group.where(group != LOAD_UNIT, 'Load')

def _by_gen(gen: pd.DataFrame, value: pd.Series | np.ndarray | Sequence[float] | float) -> pd.Series:
    """_by_group() of a gen table's MW-like `value`: a load unit counts as load (-value), under 'Load'."""
    sign = np.where(is_load_unit(gen), -1.0, 1.0)
    return _by_group(gen, np.asarray(value, dtype=float) * sign, _gen_group(gen))

def _by_group(df: pd.DataFrame, value: pd.Series | np.ndarray | Sequence[float] | float, group: pd.Series | np.ndarray | None = None) -> pd.Series:
    """Sum of `value` (aligned to df's rows) by (AreaNumber, Group). Group: GenType of a gen table, else 'Load'."""
    if group is None:
        group = pd.Series('Load', index=df.index)
    frame = pd.DataFrame({'AreaNumber': df['AreaNumber'].to_numpy(), 'Group': np.asarray(group, dtype=object),
                          'v': np.asarray(value, dtype=float)})
    if frame.empty:
        return pd.Series(dtype=float, index=pd.MultiIndex.from_arrays([[], []], names=['AreaNumber', 'Group']))
    return frame.groupby(['AreaNumber', 'Group'])['v'].sum()

def areas(final: dict[str, pd.DataFrame] | None, reports: dict[str, pd.DataFrame], targets: dict[str, pd.DataFrame] | None = None,
          runs: Iterable[scale.Run] = (), swing_buses: Collection[int] = (), final_loss: pd.Series | None = None) -> pd.DataFrame:
    """
    The `areas` sheet: a row per (AreaNumber, Group), Group a GenType or 'Load' (AREAS_COLUMNS). The ledger per row:
        Final = Target - Unmet - Not Reached + Make-up + Balance
    Make-up: what the plan moved onto the group to cover another GenType of its area which its own units couldn't
    (reports['area_gen'] 'Make-up MW'), plus what the make-up run moved onto it (the `makeup` run's moved tables in `runs`,
    after scaling), to cover what excluded units didn't reach.
    Not Reached: over the main scaling's rows, end-of-run target less end-of-run value (excluded, diverged, held units).
    Balance: what swing balancing moved onto the group = the midrun part (end-of-run `_Target` less Planned MW, main rows:
    midrun balances rescale the main targets) + the final part (value less seed in each final balance's table).
    final: read_case() of the scaled case, or None before scaling (Final columns blank). targets: the main tables after
    scaling (None: nothing reached or balanced). runs: the hour's scale.Runs; the moved tables (after scaling) of the
    final balance rounds (`balance<N>`) and the make-up are read from them (midrun and prebalance runs are not: they
    reach Balance through _Target - Planned MW). Gens on swing_buses are left out, as in build_targets(). The
    non-conforming loads (reports['nonconforming']) are left out of every column but the Load row's Note.
    Losses go on each area's Load row: Seed and Est. from reports['area_loss'] (loss_estimate()), Final from final_loss
    (area_losses() of the scaled case). An area with losses but no load gets a Load row for them.
    """
    key = ['AreaNumber', 'Group']
    nonc = reports['nonconforming']
    plan = pd.concat([reports['area_gen'].rename(columns={'GenType': 'Group'}),
                      reports['area_load'].rename(columns={'Seed Loads': 'Seed Online'}).assign(Group='Load')]).set_index(key)
    parts: dict[str, pd.Series] = {}

    p_of = lambda df, cols: df[cols].sum(axis=1)
    if targets is not None:
        g, l = targets['Gen'], targets['Load']
        # Islanded rows are out of the ledger, as they are out of Seed, Target and Final (even one that stayed on).
        g, l = g[~scale.is_island_reason(g['ExclusionReason'])], l[~scale.is_island_reason(l['ExclusionReason']) & ~l.index.isin(nonc)]
        not_reached = (_by_gen(g, g['MWSetPoint_Target'] - g['MWSetPoint'])
                       .add(_by_group(l, p_of(l, [f'{c}_Target' for c in LOAD_P]) - p_of(l, LOAD_P)), fill_value=0.0))
        end_target = (_by_gen(g, g['MWSetPoint_Target']).add(_by_group(l, p_of(l, [f'{c}_Target' for c in LOAD_P])), fill_value=0.0))
        planned = _by_gen(g, g['Planned MW']).add(_by_group(l, l['Planned MW']), fill_value=0.0)
        parts['Not Reached MW'] = not_reached
        parts['Balance MW'] = end_target.sub(planned, fill_value=0.0)        # The midrun part.
    moved = lambda ok: [r.moved for r in runs if r.moved is not None and ok(r.name)]
    for col, tables in (('Balance MW', moved(lambda n: n.startswith('balance'))), ('Make-up MW', moved(lambda n: n == 'makeup'))):
        for t in tables:
            g, l = t['Gen'], t['Load']
            g = g[~g['BusNum'].isin(swing_buses)]       # Left out of Final MW too (a second slack bus beside the giant swing).
            start = parts[col] if col in parts else _by_group(g.iloc[:0], [])
            parts[col] = (start.add(_by_gen(g, g['MWSetPoint'] - g['MWSetPoint_Seed']), fill_value=0.0)
                          .add(_by_group(l, p_of(l, LOAD_P) - l['P_Seed']), fill_value=0.0))
    out_ids: set = set()
    if final is not None:
        # Islanded units (excluded rows of the targets) are left out of Final MW, as they are out of Seed and Target.
        out_ids = set().union(*[df.index[scale.is_island_reason(df['ExclusionReason'])] for df in (targets or {}).values()])
        load = final['Load'][closed(final['Load']) & ~final['Load']['ObjectID'].isin(out_ids | nonc)]
        fg = final['Gen']
        lu_ids = set(targets['Gen'].index[is_load_unit(targets['Gen'])]) if targets is not None else set()
        fl = is_load_unit(fg) | fg['ObjectID'].isin(lu_ids)
        # Load units count as load (one coded otherwise in the PWB is a load unit by key: its target row says so).
        gen = pd.concat([scalable_gens(fg[~fl]), fg[fl].assign(UnitTypeCode=sorted(LOAD_UNIT_TYPES)[0] if LOAD_UNIT_TYPES else '')])
        # STATCOMs the scaling added (ID 'SC', not in the targets) are not generation; a seed gen with that ID is.
        added = (gen['ID'] == scale.STATCOM_ID) & ~gen['ObjectID'].isin(targets['Gen'].index if targets is not None else [])
        gen = gen[closed(gen) & ~gen['BusNum'].isin(swing_buses) & ~gen['ObjectID'].isin(out_ids) & ~added]
        parts['Final MW'] = _by_gen(gen, gen['MWSetPoint']).add(_by_group(load, p_of(load, LOAD_P)), fill_value=0.0)
        parts['Final Mvar'] = _by_group(load, p_of(load, LOAD_Q))
        parts['Online Final'] = _by_group(gen, 1.0, _gen_group(gen)).add(_by_group(load, 1.0), fill_value=0.0)

    index = plan.index
    for s in [*parts.values(), reports.get('islanded', pd.Series(dtype=float)), reports.get('islanded_epc', pd.Series(dtype=float))]:
        index = index.union(s.index)
    loss = reports.get('area_loss', pd.DataFrame(columns=['Seed Loss MW', 'Est. Loss MW'], dtype=float))
    if final_loss is not None:
        loss = loss.join(final_loss.rename('Final Loss MW'), how='outer')
    loss = loss[(loss.fillna(0.0) != 0).any(axis=1)]
    if len(loss):
        index = index.union(pd.MultiIndex.from_arrays([loss.index, ['Load'] * len(loss)], names=key))
    index = index.sort_values()
    out = pd.DataFrame(index=index)
    for c in ('Seed MW', 'Target MW', 'Unmet MW', 'Target Mvar', 'Seed Online'):
        out[c] = plan[c].reindex(index) if c in plan else np.nan
    out[['Seed MW', 'Target MW', 'Unmet MW']] = out[['Seed MW', 'Target MW', 'Unmet MW']].fillna(0.0)
    out.loc[out.index.get_level_values('Group') != 'Load', 'Target Mvar'] = np.nan
    for c in ('Not Reached MW', 'Make-up MW', 'Balance MW'):
        out[c] = parts[c].reindex(index, fill_value=0.0) if c in parts else 0.0
    if 'Make-up MW' in plan:        # The plan's own area make-up (gen_targets()).
        out['Make-up MW'] += plan['Make-up MW'].reindex(index).fillna(0.0)
    out = out.rename(columns={'Seed Online': 'Online Seed'})
    out['Online Seed'] = out['Online Seed'].fillna(0.0)
    for c in ('Final MW', 'Final Mvar', 'Online Final'):
        out[c] = parts[c].reindex(index, fill_value=0.0) if final is not None else np.nan
    out.loc[out.index.get_level_values('Group') != 'Load', 'Final Mvar'] = np.nan
    out['Error MW'] = out['Final MW'] - out['Target MW']
    is_load = out.index.get_level_values('Group') == 'Load'
    areas_of = out.index.get_level_values('AreaNumber')
    for c in ('Seed Loss MW', 'Est. Loss MW', 'Final Loss MW'):
        col = loss[c] if c in loss else pd.Series(dtype=float)
        out[c] = np.where(is_load, col.reindex(areas_of).to_numpy() if c in loss else np.nan, np.nan)
    ledger = out['Target MW'] - out['Unmet MW'] - out['Not Reached MW'] + out['Make-up MW'] + out['Balance MW']
    out['Note'] = _area_notes(out, plan.reindex(index), ledger)
    islanded = reports.get('islanded', pd.Series(dtype=float)).reindex(index).fillna(0.0)
    still_on = pd.Series(0.0, index=index)
    if final is not None and targets is not None:     # Island units whose turn-off diverged: still Closed at the end.
        on_g = final['Gen'][closed(final['Gen']) & final['Gen']['ObjectID'].isin(out_ids)]
        on_l = final['Load'][closed(final['Load']) & final['Load']['ObjectID'].isin(out_ids)]
        still_on = (_by_gen(on_g, on_g['MWSetPoint']).add(_by_group(on_l, p_of(on_l, LOAD_P)), fill_value=0.0)
                    .reindex(index).fillna(0.0))
    note = pd.Series([('outside main island, turned off: ' + (f'{mw - on:.1f} MW' if not on else f'{mw:.1f} MW, of which {on:.1f} MW stayed on'))
                      if mw else '' for mw, on in zip(islanded.to_numpy(), still_on.to_numpy())], index=index)
    epc_off = reports.get('islanded_epc', pd.Series(dtype=float)).reindex(index).fillna(0.0)
    epc_note = ['EPC outside main island, left out: ' + f'{mw:.1f} MW' if mw else '' for mw in epc_off]
    out['Note'] = ['; '.join(filter(None, [n, i, e])) for n, i, e in zip(out['Note'], note, epc_note)]
    return out.reset_index()[AREAS_COLUMNS]

def _area_notes(out: pd.DataFrame, plan: pd.DataFrame, ledger: pd.Series) -> list[str]:
    notes = []
    for i, k in enumerate(out.index):
        o, p, n = out.iloc[i], plan.iloc[i], []
        target, unmet = o['Target MW'], o['Unmet MW']
        if k[1] == 'Load':
            if target != 0 and p.get('Seed Online', 0) == 0:
                n.append('no PWB units')
            n_set, left = p.get('Set To EPC Loads', 0), p.get('Left As Is MW', 0)
            if pd.notna(n_set) and n_set:
                n.append(f"non-conforming set to EPC: {p['Set To EPC MW']:.1f} MW ({int(n_set)} load{'s' if n_set != 1 else ''})")
            if pd.notna(left) and left != 0:
                n.append(f'non-conforming left as is: {left:.1f} MW')
            label = f"load units ({'/'.join(sorted(LOAD_UNIT_TYPES))})"
            for what, mw, count in (('set to EPC', 'LU Set To EPC MW', 'LU Set To EPC Loads'), ('scaled with load', 'LU Scaled MW', 'LU Scaled Loads')):
                if p.get(count, 0) and pd.notna(p.get(count)):
                    n.append(f'{label} {what}: {p[mw]:.1f} MW ({int(p[count])})')
            if p.get('Netted Gens', 0) and pd.notna(p.get('Netted Gens')):
                n.append(f"EPC gens ({'/'.join(sorted(NETTED_GEN_IDS))}) netted from load: {p['Netted Gen MW']:.1f} MW ({int(p['Netted Gens'])})")
        else:
            units = p.get('All Units MWMax', 0) or p.get('Seed Online', 0)
            if target != 0 and not units:
                n.append('no PWB units')
            elif target == 0 and o['Seed MW'] != 0:
                n.append('no EPC target')
            elif abs(unmet) > 1e-6:
                n.append('capped at MWMax')
            if p.get('Method') == 'Capacity' and target != 0 and units:
                n.append('committed by capacity rules')
            basis = p.get('Basis MW', 0)
            if p.get('Method') == 'Scaled' and basis and 0 < (target - unmet) / basis < LOW_FACTOR_WARNING:
                n.append(f'scaled to {(target - unmet) / basis:.0%} of basis')
        if pd.notna(o['Final MW']) and abs(o['Final MW'] - ledger.iloc[i]) > LEDGER_TOL_MW:
            n.append(f"unexplained {o['Final MW'] - ledger.iloc[i]:.1f} MW")
        notes.append('; '.join(n))
    return notes

def compute_targets(SimAuto: pw.SimAutoApi, gv_fp: Path, pw_fp: Path) -> tuple[dict[str, pd.DataFrame], dict[str, Any]]:
    """Opens the EPC and the PWB, and returns build_targets() of their loads & gens. Closes the case."""
    pw.open_case(SimAuto, gv_fp)
    epc = read_case(SimAuto)
    pw.open_case(SimAuto, pw_fp)
    case = read_case(SimAuto)
    slack = prep.slack_buses(SimAuto)
    seed_loss = area_losses(SimAuto)
    islands = scale.seed_islands(SimAuto, slack)
    SimAuto.CloseCase()
    priority = hydro.read_priority() if hydro.MODE != 'off' else None
    targets, reports = build_targets(epc, case, swing_buses=slack, island_by_bus=islands, hydro_priority=priority)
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
        p = l[[c + suffix for c in LOAD_P]].sum(axis=1).where(l['Status' + suffix] == 'Closed', 0.0).clip(lower=0.0)
        return p.groupby(l['AreaNumber']).sum()
    g = targets.get('Gen', pd.DataFrame(columns=['ExclusionReason', 'UnitTypeCode', 'AreaNumber', 'Status', 'MWSetPoint', 'Status_Target', 'MWSetPoint_Target']))
    g = g[scale.included(g) & is_load_unit(g)]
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

# ------------------ Swing balancing ------------------
BALANCE_TOL_MW = 1.0        # Stop balancing once the swing is within this of 0 MW...
BALANCE_MAX_ROUNDS = 10     # ...or after this many rounds (losses move with each round, so it takes a few).
# While scaling (midrun_balancer()), balance once the swing goes outside its band:
BALANCE_TRIGGER_MW = 1000.0         # further than this from 0 MW (0: not used)...
BALANCE_AT_SWING_LIMITS = False     # ...or past the swing unit's own MWMax / MWMin (summed, if several).
MIN_OWN_RANGE_MW = 100.0            # With no trigger, the case's own slack needs a range at least this wide to be balanced midrun.


def swing_units(gen: pd.DataFrame, slack_buses: Collection[int]) -> pd.DataFrame:
    """The giant swing (ID prep.SWING_ID) if the case has one Closed, else every Closed gen on a slack bus."""
    on = gen[closed(gen)]
    swing = on[on['ID'] == prep.SWING_ID]
    return swing if len(swing) else on[on['BusNum'].isin(slack_buses)]

def swing_mw(gen: pd.DataFrame, slack_buses: Collection[int]) -> tuple[float, list[int]]:
    """MW on the swing, and the swing's bus numbers."""
    swing = swing_units(gen, slack_buses)
    return float(swing['MW'].sum()), sorted(set(swing['BusNum']))

def _limits(units: pd.DataFrame) -> tuple[pd.Series, pd.Series]:
    """
    (low, high) MW limits of each of the case's own slack gens: 0 (or MWMin, if below 0) to MWMax, a blank one
    unlimited. 0 rather than a positive MWMin (owner 2026-11-17): a wider range for the slack to take up imbalance.
    """
    a, b = units['MWMin'].astype(float).fillna(-np.inf), units['MWMax'].astype(float).fillna(np.inf)
    return a.where(a < b, b).clip(upper=0.0), a.where(a > b, b)

def swing_band(gen: pd.DataFrame, slack_buses: Collection[int]) -> tuple[float, float]:
    """
    (low, high) MW the swing may sit within while scaling, before midrun_balancer() rebalances. The case's own slack
    gens (no giant swing): their _limits(), 0 to MWMax (summed). The giant swing: the narrowest of +/- BALANCE_TRIGGER_MW
    (if not 0) and its MWMin / MWMax (if BALANCE_AT_SWING_LIMITS).
    """
    swing = swing_units(gen, slack_buses)
    if len(swing) and not (swing['ID'] == prep.SWING_ID).any():
        lo, hi = _limits(swing)
        return float(lo.sum()), float(hi.sum())
    lo, hi = -np.inf, np.inf
    if BALANCE_TRIGGER_MW:
        lo, hi = -BALANCE_TRIGGER_MW, BALANCE_TRIGGER_MW
    if BALANCE_AT_SWING_LIMITS:
        swing = swing_units(gen, slack_buses)
        lo, hi = max(lo, float(swing['MWMin'].sum())), min(hi, float(swing['MWMax'].sum()))
    return lo, hi

def swing_goal(gen: pd.DataFrame, slack_buses: Collection[int], epc: pd.DataFrame | None = None) -> tuple[float, float]:
    """
    (low, high) MW the swing should end within. The giant swing: 0. The case's own slack gens: each one in `epc`
    (swing_epc()) at its EPC MW kept within _limits(), 0 to MWMax (an EPC MW past a limit, or 0 for a slack Open in the
    EPC, aims at that limit), any other anywhere within its limits (a blank limit: unlimited); summed.
    """
    swing = swing_units(gen, slack_buses)
    if not len(swing) or (swing['ID'] == prep.SWING_ID).any():
        return 0.0, 0.0
    lo, hi = _limits(swing)
    epc_mw = swing['ObjectID'].map(epc['EPC MW']) if epc is not None and len(epc) else pd.Series(np.nan, index=swing.index)
    matched = epc_mw.notna()
    goal = epc_mw[matched].clip(lower=lo[matched], upper=hi[matched])
    return float(goal.sum() + lo[~matched].sum()), float(goal.sum() + hi[~matched].sum())

def balance_skips(SimAuto: pw.SimAutoApi, final: dict[str, pd.DataFrame], targets: dict[str, pd.DataFrame] | None = None) -> set[str]:
    """
    ObjectIDs a balance leaves alone: gens/loads on buses outside the main island (the swing can't take what they
    move) or outside the scaling voltage band (the balance's own scaling would hold them at once, so their share would
    never move), and, during scaling, those the main scaling holds back or has excluded (`targets`).
    """
    vpu, island = scale.bus_vpu(SimAuto), scale.bus_islands(SimAuto)
    if not (island == scale.MAIN_ISLAND).any():     # Numbering not as expected (or blank): don't skip everything.
        island = pd.Series(scale.MAIN_ISLAND, index=island.index)
    skip = {oid for df in final.values()
            for oid in df.loc[~scale.voltage_ok(df, vpu) | (df['BusNum'].map(island) != scale.MAIN_ISLAND).fillna(True), 'ObjectID']}
    for df in (targets or {}).values():
        skip |= set(df.index[~scale.included(df) | scale.held(df)])
    if targets is not None and 'Gen' in targets:      # Load units (by key) are never moved by a balance.
        skip |= set(targets['Gen'].index[is_load_unit(targets['Gen'])])
    return skip

def movable_gens(gen: pd.DataFrame, swing_buses: Collection[int], skip: AbstractSet[str] = frozenset()) -> pd.DataFrame:
    """Gens a balance or make-up may move (a copy): scalable_gens(), Closed, MWSetPoint > 0, not on a swing bus, not in skip (ObjectIDs)."""
    gen = scalable_gens(gen)
    return gen[closed(gen) & (gen['MWSetPoint'] > 0) & ~gen['BusNum'].isin(swing_buses) & ~gen['ObjectID'].isin(skip)].copy()

def balance_targets(final: dict[str, pd.DataFrame], swing: float, swing_buses: Collection[int], skip: AbstractSet[str] = frozenset()) -> dict[str, pd.DataFrame]:
    """
    Targets which move `swing` MW off the swing onto generation only; load is never moved (it stays on its EPC target).
    (Swing at +X MW: gens up X.) One factor on every Closed gen with MW > 0 (not on a swing bus, not a DC tie), so each
    area & GenType moves by the same share; what a group can't take (MWMax, or 0 going down) goes onto the rest of its
    area, then onto every gen (spread_evenly()). Statuses are unchanged. The Load table is empty.
    skip: ObjectIDs left out (balance_skips()); the rest take their share.
    """
    gen = movable_gens(final['Gen'], swing_buses, skip)
    cap = gen['MWMax'].where(gen['MWMax'] > gen['MWSetPoint'], gen['MWSetPoint'])  # A unit already above MWMax isn't raised.
    change, _ = spread_evenly(swing, gen['MWSetPoint'], cap, *gen_keys(gen))
    gen['MWSetPoint_Target'] = gen['MWSetPoint'] + change
    gen['MWSetPoint_Seed'] = gen['MWSetPoint']
    gen['Status_Target'] = gen['Status']

    load = final['Load'].iloc[0:0].copy()
    for c in scale.SCALED['Load'] + list(scale.STATUS['Load']):
        load[f'{c}_Target'] = load[c]
    load['P_Seed'] = pd.Series(dtype=float)

    targets = {'Gen': gen, 'Load': load}
    for df in targets.values():
        df['ExclusionReason'] = ''
    return {t: df.set_index('ObjectID') for t, df in targets.items()}

def prebalance_targets(targets: dict[str, pd.DataFrame], loss_change: float = 0.0, swing_change: float = 0.0) -> dict[str, pd.DataFrame] | None:
    """
    Before scaling: moves the targets so that scaling leaves the swing where it is. The change in
    load - gen - dist gen + losses from now to the targets would otherwise land on the swing as it scales (and set off a
    midrun balance every few steps). Gens and loads count only while Closed (an Open one injects nothing, whatever its MW).
    loss_change: estimated target losses less seed losses (loss_estimate()). swing_change: the case's own slack gens'
    seed MW less their EPC MW (swing_epc()): the rest of the gens make that up, so the slack ends at its EPC MW.
    Same rule as a balance: all onto gen, one
    factor on the target MW of every included gen Closed in the target with a positive target, spread_evenly() (capped
    at MWMax); load targets are never moved. What the gens can't take stays on the swing. Returns the moved tables for
    the `runs` sheet (mw_changes()), or None if nothing moved.
    """
    g, l = targets['Gen'], targets['Load']
    g_in, l_in = g[scale.included(g)], l[scale.included(l)]
    on = lambda df, suffix: df['Status' + suffix] == 'Closed'
    p = l_in[LOAD_P].sum(axis=1).where(on(l_in, ''), 0.0)
    p_target = l_in[[f'{c}_Target' for c in LOAD_P]].sum(axis=1).where(on(l_in, '_Target'), 0.0)
    gen_mw = lambda suffix: g_in['MWSetPoint' + suffix].where(on(g_in, suffix), 0.0).sum()
    def dist(suffix: str) -> float:       # Dist gen injects only while the load and its dist gen are both Closed.
        return l_in['DistMWInput' + suffix].where(on(l_in, suffix) & (l_in['DistStatus' + suffix] == 'Closed'), 0.0).sum()
    swing = ((p_target - p).sum() - (gen_mw('_Target') - gen_mw('')) - (dist('_Target') - dist(''))
             + loss_change + swing_change)
    if abs(swing) < 1.0:
        return None

    gen = g_in[(g_in['Status_Target'] == 'Closed') & (g_in['MWSetPoint_Target'] > 0) & ~is_load_unit(g_in)]   # Load units never take a share.
    seed = gen['MWSetPoint_Target']
    cap = gen['MWMax'].where(gen['MWMax'] > seed, seed)     # A target already above MWMax isn't raised.
    new = seed + spread_evenly(swing, seed, cap, *gen_keys(gen))[0] if len(gen) else seed
    g.loc[gen.index, 'MWSetPoint_Target'] = new

    left = swing - (new.sum() - seed.sum())
    print(f'Targets balanced before scaling: {swing:+.0f} MW would have landed on the swing'
          + (f' (losses {loss_change:+.0f} MW)' if abs(loss_change) >= 1.0 else '')
          + (f' (slack to its EPC MW {swing_change:+.0f} MW)' if abs(swing_change) >= 1.0 else '') + f'; gen {new.sum() - seed.sum():+.0f} MW'
          + (f'; {left:+.0f} MW could not be placed and stays on the swing.' if abs(left) >= 1.0 else '.'))
    return {'Gen': pd.DataFrame({'MWSetPoint': new, 'MWSetPoint_Seed': seed}),
            'Load': pd.DataFrame(columns=LOAD_P + ['P_Seed'], dtype=float)}

def mw_changes(moved: dict[str, pd.DataFrame]) -> dict[str, float]:
    """MW moved onto gens and loads by a balance (balance_targets() tables, after scaling)."""
    return {'Gen MW Change': (moved['Gen']['MWSetPoint'] - moved['Gen']['MWSetPoint_Seed']).sum(),
            'Load MW Change': (moved['Load'][LOAD_P].sum(axis=1) - moved['Load']['P_Seed']).sum()}

def run_correction(SimAuto: pw.SimAutoApi, run: scale.Run, label: str) -> bool:
    """
    Scales run.moved (balance_targets() / makeup_targets() tables) from where the case is, starting at the largest
    step. The engine edits run.moved in place, so afterwards it holds what was applied. Sets run.log. On a
    pw.SimAutoError the case is left solved at the last good checkpoint: prints 'WARNING: <label> stopped: <e>',
    sets run.log to the error's .log ({} if none), appends 'stopped: <e>' to run.note, and returns False. Any other
    exception propagates (balance_swing() and create_case() note a final balance's or make-up's as 'failed'; a
    midrun one ends the main scaling, so the hour). True: it ran to the end.
    """
    assert run.moved is not None, f'{run.name}: no tables to scale'     # Every caller builds the Run with moved tables.
    try:
        run.log = scale.iterate_to_gen_load_targets(SimAuto, run.moved, label=label, initial_step=scale.MAX_STEP)
        return True
    except pw.SimAutoError as e:
        print(f'WARNING: {label} stopped: {e}')
        run.log = getattr(e, 'log', {})
        run.note = '; '.join(filter(None, [run.note, f'stopped: {e}']))
        return False

def balance_swing(SimAuto: pw.SimAutoApi, scaled: dict[str, pd.DataFrame] | None = None,
                  epc: pd.DataFrame | None = None) -> list[scale.Run]:
    """
    With the case open: moves the swing onto the whole case's gen (see balance_targets()) until it is within
    BALANCE_TOL_MW of its goal (swing_goal(): 0 for the giant swing; the case's own slack gens at their EPC MW where
    their key is in the EPC (`epc`, swing_epc()), else anywhere within their limits). Returns a scale.Run per round that ran
    (`balance<N>`; the swing after a round is the next round's, or the end swing).
    scaled: the main scaling's tables, so units it held back or excluded are left alone here too (balance_skips()).
    """
    slack = prep.slack_buses(SimAuto)
    runs: list[scale.Run] = []
    exhausted = True
    for i in range(BALANCE_MAX_ROUNDS):
        try:
            if not _balance_round(SimAuto, i, slack, epc, scaled, runs):
                exhausted = False
                break
        except Exception as e:      # Keep the rounds that ran (their Runs hold their tables, with what each applied).
            print(f'WARNING: Final balance {i + 1} failed: {e!r}')
            if runs and runs[-1].name == f'balance{i + 1}':     # It failed inside its own scaling: note it on its row.
                runs[-1].note = '; '.join(filter(None, [runs[-1].note, f'failed: {e!r}']))
            else:
                runs.append(scale.Run(f'balance{i + 1}', note=f'failed: {e!r}'))
            exhausted = False
            break
    try:
        swing, _ = swing_mw(read_case(SimAuto)['Gen'], slack)
    except Exception:
        swing = np.nan
    for run, nxt in zip(runs, runs[1:]):
        run.after = nxt.before if pd.notna(nxt.before) else swing     # A failed round has no Before.
    if runs:
        runs[-1].after = swing
        if exhausted:
            runs[-1].note = '; '.join(filter(None, [runs[-1].note, 'stopped at max rounds']))
    return runs

def _balance_round(SimAuto: pw.SimAutoApi, i: int, slack: Collection[int], epc: pd.DataFrame | None, scaled: dict[str, pd.DataFrame] | None, runs: list[scale.Run]) -> bool:
    """One balance_swing() round; False once the swing is at its goal or the round's scaling stopped."""
    final = read_case(SimAuto)
    swing, swing_buses = swing_mw(final['Gen'], slack)
    lo, hi = swing_goal(final['Gen'], slack, epc)
    print(f'----- Balancing round {i + 1}: swing at {swing:.1f} MW' + (f' (goal {lo:.0f} to {hi:.0f} MW)' if (lo, hi) != (0.0, 0.0) else '') + ' -----')
    if lo - BALANCE_TOL_MW < swing < hi + BALANCE_TOL_MW:
        return False
    m = min(BALANCE_TOL_MW, (hi - lo) / 2)
    aim = float(np.clip(swing, lo + m, hi - m))
    targets = balance_targets(final, swing - aim, swing_buses, balance_skips(SimAuto, final, scaled))
    run = scale.Run(f'balance{i + 1}', moved=targets, before=swing)
    runs.append(run)
    return run_correction(SimAuto, run, f'Final balance {i + 1}')

def rescale_targets(targets: dict[str, pd.DataFrame], moved: dict[str, pd.DataFrame]) -> None:
    """
    After a balance (`moved`: balance_targets() tables, after scaling) in the middle of scaling to `targets`:
    works out the factor each moved row was moved by, and has scale.rescale() apply it to the rest of the scaling, so
    that keeps the balance instead of undoing it. Gen targets stay within MWMax.
    """
    gen = moved['Gen']
    scale.rescale(targets['Gen'], gen['MWSetPoint'] / gen['MWSetPoint_Seed'], scale.SCALED['Gen'], cap=gen['MWMax'])

# ------------------ Make-up ------------------
MAKEUP = True   # Keep area gen totals: plan Unmet and excluded units' shortfall go onto the group's, then the area's, other units.

def makeup_targets(final: dict[str, pd.DataFrame], targets: dict[str, pd.DataFrame], swing_buses: Collection[int],
                   skip: AbstractSet[str] = frozenset(), nonconforming: Iterable[str] = frozenset()) -> tuple[dict[str, pd.DataFrame], dict[str, float]] | None:
    """
    After the main scaling (area mode): per (AreaNumber, GenType) and per AreaNumber's load, the shortfall S = target -
    value of the main rows which were excluded (held units are excluded at the end of the main run; islanded rows are
    left out). S goes onto other units, read from the live case (`final`, read_case()), so the main tables are never
    touched. Gens: the same group's Closed gens with MW > 0 not on a swing bus, in proportion to MW (capped at MWMax
    going up, floor 0 going down); what they can't take goes onto the rest of the area's gens of every GenType, the same
    way (spread_by_group(), spill_all=False), and what the area can't take stays short. Loads: the area's Closed loads
    with MW > 0, one factor on MW and Mvar; the non-conforming loads (`nonconforming`: reports['nonconforming']) neither
    count as short nor take a share. A load unit (LOAD_UNIT_TYPES, in targets['Gen']) which was excluded counts its shortfall
    (-MW) as load shortfall, and never takes a gen share (movable_gens()). skip: ObjectIDs left out (balance_skips()).
    Returns (tables in balance_targets()' shape, {'Gen': MW asked, 'Load': MW asked}), or None if no group is short
    by 1 MW or more.
    """
    def shortfall(df: pd.DataFrame, cur: Callable[[pd.DataFrame], pd.Series], tgt: Callable[[pd.DataFrame], pd.Series],
                  group: Callable[[pd.DataFrame], pd.Series] | None, sign: float = 1.0) -> pd.Series:
        out = df[~scale.included(df) & ~scale.is_island_reason(df['ExclusionReason'])]
        return _by_group(out, sign * (tgt(out) - cur(out)), group(out) if group else None)
    tp = lambda df: df[[f'{c}_Target' for c in LOAD_P]].sum(axis=1)
    nonc = set(nonconforming)
    tg = targets['Gen']
    s_gen = shortfall(tg[~is_load_unit(tg)], lambda d: d['MWSetPoint'], lambda d: d['MWSetPoint_Target'], classify_gen_type)
    s_load = shortfall(targets['Load'][~targets['Load'].index.isin(nonc)], lambda d: d[LOAD_P].sum(axis=1), tp, None)
    # A load unit's shortfall is load shortfall (load = -MW).
    s_load = s_load.add(shortfall(tg[is_load_unit(tg)], lambda d: d['MWSetPoint'], lambda d: d['MWSetPoint_Target'], None, sign=-1.0), fill_value=0.0)
    s_gen, s_load = s_gen[s_gen.abs() >= 1.0], s_load[s_load.abs() >= 1.0]
    if not (len(s_gen) or len(s_load)):
        return None

    gen = movable_gens(final['Gen'], swing_buses, skip)
    gen = gen[gen['AreaNumber'].isin(s_gen.index.get_level_values('AreaNumber'))].copy()
    cap = gen['MWMax'].where(gen['MWMax'] > gen['MWSetPoint'], gen['MWSetPoint'])
    change, _ = spread_by_group(s_gen, gen['MWSetPoint'], cap, *gen_keys(gen), spill_all=False)
    gen = gen[change.abs() > 1e-9]
    gen['MWSetPoint_Target'] = gen['MWSetPoint'] + change[gen.index]
    gen['MWSetPoint_Seed'] = gen['MWSetPoint']
    gen['Status_Target'] = gen['Status']

    load = final['Load']
    load = load[closed(load) & ~load['ObjectID'].isin(nonc | set(skip))].copy()
    p = load[LOAD_P].sum(axis=1)
    load = load[(p > 0) & load['AreaNumber'].isin(s_load.index.get_level_values('AreaNumber'))]
    p = p[load.index]
    k = (1 + load['AreaNumber'].map(s_load.droplevel('Group')) / load['AreaNumber'].map(p.groupby(load['AreaNumber']).sum())).clip(lower=0.0)
    for c in scale.SCALED['Load']:
        load[f'{c}_Target'] = load[c] * k if c in LOAD_P + LOAD_Q else load[c]
    for c in scale.STATUS['Load']:
        load[f'{c}_Target'] = load[c]
    load['P_Seed'] = p

    tables = {'Gen': gen, 'Load': load}
    for df in tables.values():
        df['ExclusionReason'] = ''
    return {t: df.set_index('ObjectID') for t, df in tables.items()}, {'Gen': float(s_gen.sum()), 'Load': float(s_load.sum())}

def makeup(SimAuto: pw.SimAutoApi, targets: dict[str, pd.DataFrame], nonconforming: Iterable[str] = frozenset()) -> list[scale.Run]:
    """
    With the case open, after the main scaling: runs makeup_targets() (a `makeup` run; none if nothing is short).
    A make-up which fails part-way keeps what it applied and the hour carries on. areas() reads the Run's moved tables.
    """
    slack = prep.slack_buses(SimAuto)
    final = read_case(SimAuto)
    before, swing_buses = swing_mw(final['Gen'], slack)
    made = makeup_targets(final, targets, swing_buses, balance_skips(SimAuto, final, targets), nonconforming)
    if made is None:
        return []
    moved, asked = made
    run = scale.Run('makeup', moved=moved, before=before)
    run_correction(SimAuto, run, 'Make-up')     # A failed make-up keeps what it applied; the After read and the note still follow.
    run.after = swing_mw(read_case(SimAuto)['Gen'], slack)[0]
    placed = mw_changes(moved)
    run.note = '; '.join(filter(None, [f"gen asked {asked['Gen']:+,.0f} MW, placed {placed['Gen MW Change']:+,.0f} MW; "
                                       f"load asked {asked['Load']:+,.0f} MW, placed {placed['Load MW Change']:+,.0f} MW", run.note]))
    print(f'Make-up: {run.note}.')
    return [run]

def midrun_balancer(SimAuto: pw.SimAutoApi, epc: pd.DataFrame | None = None
                    ) -> tuple[scale.AfterStep, list[scale.Run]]:
    """
    Returns (after_step, runs) for scale.iterate_to_gen_load_targets(). After each step, if the swing is outside
    its band, moves it onto the whole case's gen (balance_targets()), and keeps that in the scaling still to come
    (rescale_targets()). The swing itself is never moved.
    - The giant swing: the band is swing_band(); a balance aims at 0 MW, or at the nearest point a quarter of the band
      inside its edges if 0 is not there.
    - The case's own slack: the pre-balance plans it to go from where it starts to its goal (swing_goal(), `epc`:
      swing_epc()) as the scaling goes, so at each step it is expected at that point of the way. The band is that
      point +/- BALANCE_TRIGGER_MW, within its _limits() (0 / MWMax), but at least a half trigger either side of the point a
      balance aims at (so a zero-width range still has a band); a balance aims back at that point. With a trigger of 0
      the band is its _limits(), and a range under MIN_OWN_RANGE_MW is not balanced midrun. A slack which strays far
      diverges (about 2 GW on the owner's case), so this keeps it near its plan.
    If a balance leaves the swing outside the band (e.g. gens at MWMax), the band is widened to where it got to, plus
    a margin (BALANCE_TRIGGER_MW, or 10% of the band if that's 0), so the next balance waits until the swing has moved
    that much further.
    Step size: after_step measures how fast the swing drifts from where it should be (per 1/RESOLUTION of progress)
    and returns the largest next step which keeps that drift within BALANCE_TRIGGER_MW, so one big step can't carry
    the swing far past its band before a balance sees it.
    runs: a scale.Run per balance (`midrun<N>`), filled in as they run.
    """
    slack = prep.slack_buses(SimAuto)
    gen0 = pw.get_df(SimAuto, 'Gen', GEN_FIELDS)
    lo, hi = swing_band(gen0, slack)
    units0 = swing_units(gen0, slack)
    own_slack = bool(len(units0)) and not (units0['ID'] == prep.SWING_ID).any()
    start = end = 0.0      # Used only with own_slack.
    if own_slack:
        start = swing_mw(gen0, slack)[0]
        end = float(np.clip(start, *swing_goal(gen0, slack, epc)))     # Where the pre-balance planned it to end.
    trigger = BALANCE_TRIGGER_MW
    # With no trigger the own slack's band is its limits; a range under MIN_OWN_RANGE_MW would balance almost every step: off.
    own_off = own_slack and not trigger and hi - lo < MIN_OWN_RANGE_MW
    if own_off:
        print(f'Midrun balancing off for the case\'s own slack: balance_trigger_mw is 0 and its range ({lo:.0f} to {hi:.0f} MW) is under {MIN_OWN_RANGE_MW:.0f} MW.')
    if not own_slack and not (np.isfinite(lo) or np.isfinite(hi)):
        print('Midrun balancing off: balance_trigger_mw is 0 and balance_at_swing_limits is false.')

    def expected(progress: int) -> float:
        return float(np.clip(start + (end - start) * progress / scale.RESOLUTION, lo, hi))

    def band(progress: int) -> tuple[float, float]:
        if not own_slack:
            return state['lo'], state['hi']
        if own_off:
            return -np.inf, np.inf
        ref = expected(progress)
        if not trigger:
            return lo - state['extra'], hi + state['extra']
        # Within the limits and +/- trigger of the plan, but at least trigger/2 either side of the aim (so a slack with a
        # zero or narrow range still gets a band to drift in).
        aim = aim_for(0.0, progress)
        return (min(max(lo, ref - trigger), aim - trigger / 2) - state['extra'],
                max(min(hi, ref + trigger), aim + trigger / 2) + state['extra'])

    # The case's own slack is aimed this far inside its limits at least, so a balance onto a planned point at a limit
    # (an EPC MW at its Pmax) leaves it room to drift before the next one, instead of a balance every 1% step.
    inside = min(BALANCE_TRIGGER_MW / 2 if BALANCE_TRIGGER_MW else np.inf, 0.25 * (hi - lo) if np.isfinite(hi - lo) else np.inf)
    inside = inside if np.isfinite(inside) else 0.0

    def aim_for(swing: float, progress: int) -> float:
        if own_slack:
            return float(np.clip(expected(progress), lo + inside, hi - inside))
        # Balance to a point inside the band, not to its edge, so the next small drift doesn't set off another balance:
        # 0, or with a swing whose MWMin is 0 (0 is the band's edge) a quarter of the band inside.
        if np.isfinite(lo) and np.isfinite(hi):
            return float(np.clip(0.0, lo + 0.25 * (hi - lo), hi - 0.25 * (hi - lo)))
        return float(np.clip(0.0, lo, hi))
    def ref(progress: int) -> float:     # Where the swing should be.
        return expected(progress) if own_slack else aim_for(0.0, progress)
    state = {'lo': lo, 'hi': hi, 'extra': 0.0, 'p': 0, 'dev': swing_mw(gen0, slack)[0] - ref(0)}
    runs: list[scale.Run] = []

    def step_cap(progress: int, swing_now: float, swing_after: float) -> int | None:
        # Drift per unit of progress since the last check, away from where the swing should be; the next step may
        # carry the swing at most to the edge of its band (as widened) in the direction it drifts.
        dev_now, dev_after = swing_now - ref(progress), swing_after - ref(progress)
        rate = (dev_now - state['dev']) / max(progress - state['p'], 1)
        state['p'], state['dev'] = progress, dev_after
        b_lo, b_hi = band(progress)
        room = (b_hi - swing_after) if rate > 0 else (swing_after - b_lo)
        if not np.isfinite(room) or abs(rate) < 1e-9:
            return None
        return max(1, int(room / abs(rate)))

    def after_step(SimAuto: pw.SimAutoApi, targets: dict[str, pd.DataFrame], progress: int) -> int | None:
        gen = pw.get_df(SimAuto, 'Gen', GEN_FIELDS)
        swing, swing_buses = swing_mw(gen, slack)
        b_lo, b_hi = band(progress)
        if b_lo <= swing <= b_hi:
            return step_cap(progress, swing, swing)
        print(f'----- Swing at {swing:.1f} MW, outside {b_lo:.0f} to {b_hi:.0f} MW: balancing onto gen -----')
        final = {'Load': pw.get_df(SimAuto, 'Load', LOAD_FIELDS), 'Gen': gen}
        # Gens the scaling takes to 0 MW or below get no share: rescale_targets() would undo it.
        skip = balance_skips(SimAuto, final, targets) | set(targets['Gen'].index[targets['Gen']['MWSetPoint_Target'] <= 0])
        moved = balance_targets(final, swing - aim_for(swing, progress), swing_buses, skip)
        label = f'Balance {len(runs) + 1} (main scaling at {progress} of {scale.RESOLUTION})'
        run = scale.Run(f'midrun{len(runs) + 1}', moved=moved, before=swing, at=f'{progress} of {scale.RESOLUTION}')
        runs.append(run)
        run_correction(SimAuto, run, label)
        notes = [run.note] if run.note else []
        rescale_targets(targets, moved)
        after, _ = swing_mw(pw.get_df(SimAuto, 'Gen', GEN_FIELDS), slack)
        run.after = after
        if own_slack:
            state['extra'] = 0.0
            n_lo, n_hi = band(progress)
            if not n_lo <= after <= n_hi:
                margin = BALANCE_TRIGGER_MW or (0.1 * (hi - lo) if np.isfinite(hi - lo) else 0.0)
                state['extra'] = max(n_lo - after, after - n_hi) + margin
                notes.append(f'band widened by {state["extra"]:.0f} MW')
        elif not lo <= after <= hi:
            finite = np.isfinite(lo) and np.isfinite(hi)
            margin = (0.1 * (hi - lo) if finite else 0.0) if not BALANCE_TRIGGER_MW else BALANCE_TRIGGER_MW
            state['lo'], state['hi'] = min(lo, after - margin), max(hi, after + margin)
            notes.append(f'band widened to {state["lo"]:.0f}..{state["hi"]:.0f} MW')
        else:
            state['lo'], state['hi'] = lo, hi
        run.note = '; '.join(notes)
        return step_cap(progress, swing, after)

    return after_step, runs
