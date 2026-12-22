"""
The gen & load tables read from a case: their fields, what each gen is (GenType, load unit, scalable), and their
totals by area & group.
"""
from collections.abc import Sequence
import numpy as np
import pandas as pd
from . import pw
from .swing import SWING_ID

# ------------------ Fields ------------------
# Per table: each status field, and the MW/Mvar fields which must be 0 while it is Open.
STATUS = {
    'Gen': {'Status': ['MWSetPoint']},
    'Load': {'Status': ['SMW', 'SMvar', 'IMW', 'IMvar', 'ZMW', 'ZMvar', 'DistMWInput', 'DistMvarInput'], 'DistStatus': ['DistMWInput', 'DistMvarInput']},
}
# The fields which get scaled.
SCALED = {table: statuses['Status'] for table, statuses in STATUS.items()}
LOAD_P = ['SMW', 'IMW', 'ZMW']
LOAD_Q = ['SMvar', 'IMvar', 'ZMvar']
NOT_CONSTANT_POWER = [c for c in SCALED['Load'] if c not in ('SMW', 'SMvar')]     # GridView uses SMW and SMvar only.

# Read from each case.
KEY_FIELDS = ['ObjectID', 'BusNum', 'BusName', 'NomkV', 'ID', 'AreaNumber']
LOAD_FIELDS = [*KEY_FIELDS, 'Status', 'AGC', 'DistStatus', *SCALED['Load']]
GEN_FIELDS = [*KEY_FIELDS, 'Status', 'MW', 'MWSetPoint', 'MWMax', 'MWMin', 'UnitTypeCode', 'FuelTypeCode']

def read_case(SimAuto: pw.SimAutoApi) -> dict[str, pd.DataFrame]:
    """Loads & gens of the open case (PWB, or an EPC opened in PowerWorld)."""
    return {'Load': pw.get_df(SimAuto, 'Load', LOAD_FIELDS), 'Gen': pw.get_df(SimAuto, 'Gen', GEN_FIELDS)}

def mark_seed(df: pd.DataFrame, table: str) -> None:
    """Target rows' _Seed columns, from the values in df now, and a blank ExclusionReason."""
    for c in [*STATUS[table], *SCALED[table]]:
        df[f'{c}_Seed'] = df[c]
    df['ExclusionReason'] = ''

def closed(df: pd.DataFrame) -> pd.Series:
    return df['Status'] == 'Closed'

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
    """GenType of each gen of a raw table (one without GenType), from its UnitTypeCode, else its FuelTypeCode. Codes in neither map are Unknown. LOAD_UNIT_TYPES: LOAD_UNIT."""
    by_unit = _code(df['UnitTypeCode']).map(UNIT_GENTYPE)
    by_fuel = _code(df['FuelTypeCode']).map(FUEL_GENTYPE)
    return by_unit.fillna(by_fuel).fillna('Unknown').where(~is_load_unit(df), LOAD_UNIT)

def is_load_unit(df: pd.DataFrame) -> pd.Series:
    """Load units: by the plan's GenType where the table has one, else by UnitTypeCode in LOAD_UNIT_TYPES (all False without either)."""
    if 'GenType' in df:
        return df['GenType'] == LOAD_UNIT
    if 'UnitTypeCode' not in df:
        return pd.Series(False, index=df.index)
    return _code(df['UnitTypeCode']).isin(LOAD_UNIT_TYPES)

def gen_type(df: pd.DataFrame) -> pd.Series:
    """The plan's GenType where the table has one (build_targets() decides it once), else classify_gen_type()."""
    return df['GenType'] if 'GenType' in df else classify_gen_type(df)

def scalable_gens(df: pd.DataFrame) -> pd.DataFrame:
    """All gens but the giant swing, MANUAL_UNIT_TYPES and the load units (LOAD_UNIT_TYPES)."""
    return df[(df['ID'] != SWING_ID) & ~_code(df['UnitTypeCode']).isin(MANUAL_UNIT_TYPES) & ~is_load_unit(df)]

# ------------------ Totals by area & group ------------------
def gen_keys(df: pd.DataFrame) -> tuple[pd.Series, pd.Series]:
    """(AreaNumber, GenType) of each gen; one area / one group for a table without the columns (some test tables)."""
    area = df['AreaNumber'] if 'AreaNumber' in df else pd.Series(0, index=df.index)
    group = gen_type(df) if 'UnitTypeCode' in df and len(df) else pd.Series('All', index=df.index, dtype=object)
    return area, group

def gen_group(gen: pd.DataFrame) -> pd.Series:
    """Area ledger group of each gen: its GenType, 'Load' for a load unit."""
    group = gen_type(gen)
    return group.where(group != LOAD_UNIT, 'Load')

def by_gen(gen: pd.DataFrame, value: pd.Series | np.ndarray | Sequence[float] | float) -> pd.Series:
    """by_group() of a gen table's MW-like `value`: a load unit counts as load (-value), under 'Load'."""
    sign = np.where(is_load_unit(gen), -1.0, 1.0)
    return by_group(gen, np.asarray(value, dtype=float) * sign, gen_group(gen))

def by_group(df: pd.DataFrame, value: pd.Series | np.ndarray | Sequence[float] | float, group: pd.Series | np.ndarray | None = None) -> pd.Series:
    """Sum of `value` (aligned to df's rows) by (AreaNumber, Group). Group: GenType of a gen table, else 'Load'."""
    if group is None:
        group = pd.Series('Load', index=df.index)
    frame = pd.DataFrame({'AreaNumber': df['AreaNumber'].to_numpy(), 'Group': np.asarray(group, dtype=object),
                          'v': np.asarray(value, dtype=float)})
    if frame.empty:
        return pd.Series(dtype=float, index=pd.MultiIndex.from_arrays([[], []], names=['AreaNumber', 'Group']))
    return frame.groupby(['AreaNumber', 'Group'])['v'].sum()
