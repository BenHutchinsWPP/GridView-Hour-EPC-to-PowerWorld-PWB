"""
Topology mode: step 01 makes the PWB seed case match the GridView topology (missing elements, transformer taps,
branch statuses, distributed generation loads). Step 02 targets each gen & load to its own EPC value (build_targets()).
The preparation both modes share is in prep.py.
"""
from collections.abc import Collection
from pathlib import Path
from typing import Any
import pandas as pd
from . import islands, pw, scale
from .swing import SWING_ID, slack_buses, swing_epc

# ------------------ Tuning thresholds ------------------
TAP_THRESHOLD = 0.15            # Transformer taps / nominal kV further than this from 1.0 PU are reset to 1.0.

# Branch types which GridView may drop from EPC exports. Excluded from branch status matching.
# Check these match BranchDeviceType values in your PowerWorld version.
UNSUPPORTED_GV_BRANCH_TYPES = ['Breaker', 'Disconnect', 'Fuse', 'Ground Disconnect', 'Load Break Disconnect', 'ZBR']

# ------------------ Case data ------------------
CaseDict = dict[str, dict[str, Any]]    # get_case_data(): table -> {'df': its DataFrame, ...}.
# All the required network-parameters to fully define each object, for copying missing elements.
def _owners(n: int) -> list[str]:
    return [k for i in range(1, n + 1) for k in (f'OwnerNum{i}', f'OwnerPerc{i}')]

_LIMITS_MVA = [f'LimitMVA{c}' for c in 'ABCDEFGHIJKLMNO']

_EMS_BRANCH = [
    'EMSType'
    ,'EMSID'
    ,'EMSLineID'
    ,'EMSCBTyp'
    ,'EMSID2From'
    ,'EMSID2To'
    ,'DataMaintainerAssign'
    ,'DataMaintainerInherit'
    ,'AllLabels'
]

BUS_PARAMS: list[str] = [
    'ObjectID'
    ,'Number'
    ,'Name'
    ,'NomkV'
    ,'Slack'
    ,'NomB'
    ,'NomG'
    ,'Vpu'
    ,'Vangle'
    ,'DCLossMultiplier'
    ,'AreaNumber'
    ,'ZoneNumber'
    ,'BANumber'
    ,'OwnerNumber'
    ,'SubNumber'
    ,'Monitor'
    ,'LimitSet'
    ,'UseSpecificLimits'
    ,*[f'LimitLow{c}' for c in 'ABCD']
    ,*[f'LimitHigh{c}' for c in 'ABCD']
    ,'Latitude'
    ,'Longitude'
    ,'TopologyBusType'
    ,'Priority'
    ,'EMSType'
    ,'EMSID'
    ,'DataMaintainerAssign'
    ,'DataMaintainerInherit'
    ,'DataMaintainerInheritBlock'
    ,'AllLabels'
]

LOAD_PARAMS: list[str] = [
    'ObjectID'
    ,'BusNum'
    ,'ID'
    ,'Status'
    ,'AGC'
    ,'SMW'
    ,'SMvar'
    ,'IMW'
    ,'IMvar'
    ,'ZMW'
    ,'ZMvar'
    ,'DistStatus'
    ,'DistMWInput'
    ,'DistMvarInput'
    ,'Interruptible'
    ,'MWMax'
    ,'MWMin'
    ,'DistMWMax'
    ,'DistMWMin'
    ,'DistUnitTypeCode'
    ,'LoadModelGroup'
    ,'AreaNumber'
    ,'ZoneNumber'
    ,'BANumber'
    ,'OwnerNumber'
    ,'EMSType'
    ,'EMSID'
    ,'DataMaintainerAssign'
    ,'DataMaintainerInherit'
    ,'AllLabels'
]

GEN_PARAMS: list[str] = [
    # Note: ReactiveCapability curve data is not necessary in the comparisons.
    # The Anchor Data Set may have additional generators, but none of them use ReactiveCapability curves.
    'ObjectID'
    ,'BusNum'
    ,'ID'
    ,'Status'
    ,'VoltSet'
    ,'VoltSetTol'
    ,'RegBusNum'
    ,'RegFactor'
    ,'AGC'
    ,'PartFact'
    ,'MWSetPoint'
    ,'MWMax'
    ,'MWMin'
    ,'EnforceMWLimit'
    ,'AVR'
    ,'MvarSetPoint'
    ,'MvarMax'
    ,'MvarMin'
    ,'UseCapCurve'
    ,'WindContMode'
    ,'WindContModePF'
    ,'UseLineDrop'
    ,'Rcomp'
    ,'Xcomp'
    ,'VoltageDroopControl'
    ,'MVABase'
    ,'GenR'
    ,'GenX'
    ,'StepR'
    ,'StepX'
    ,'StepTap'
    ,'GovRespLimit'
    ,'UnitTypeCode'
    ,'FuelTypeCode'
    ,'AreaNumber'
    ,'ZoneNumber'
    ,'BANumber'
    ,*_owners(8)
    ,'EMSType'
    ,'EMSID'
    ,'DataMaintainerAssign'
    ,'DataMaintainerInherit'
    ,'AllLabels'
]

BRANCH_PARAMS: list[str] = [
    # Non-transformer branches.
    'ObjectID'
    ,'BusNumFrom'
    ,'BusNumTo'
    ,'Circuit'
    ,'BranchDeviceType'
    ,'ConsolidateAllow'
    ,'OpenOrCloseBreakersAllow'
    ,'Status'
    ,'StatusNormal'
    ,'ByPass'
    ,'MeteredBus'
    ,'R'
    ,'X'
    ,'B'
    ,'G'
    ,'LineLength'
    ,'Monitor'
    ,'LimitSet'
    ,*_LIMITS_MVA
    ,*_owners(8)
    ,*_EMS_BRANCH
]

TRANSFORMER_PARAMS: list[str] = [
    # Transformers in the branch table.
    'ObjectID'
    ,'BusNumFrom'
    ,'BusNumTo'
    ,'Circuit'
    ,'BranchDeviceType'
    ,'Status'
    ,'StatusNormal'
    ,'ByPass'
    ,'MeteredBus'
    ,'ControlType'
    ,'AutoControl'
    ,'RegBusNum'
    ,'UseLineDrop'
    ,'Rcomp'
    ,'Xcomp'
    ,'RegMax'
    ,'RegMin'
    ,'RegTargetType'
    ,'XFMVABase'
    ,'XFNomkVbaseFrom'
    ,'XFNomkVbaseTo'
    ,'Rxfbase'
    ,'Xxfbase'
    ,'Gxfbase'
    ,'Bxfbase'
    ,'Gmagxfbase'
    ,'Bmagxfbase'
    ,'TapFixedFrom'
    ,'TapFixedTo'
    ,'TapMaxxfbase'
    ,'TapMinxfbase'
    ,'TapStepSizexfbase'
    ,'Tapxfbase'
    ,'Phase'
    ,'ImpCorrTable'
    ,'LineLength'
    ,'Monitor'
    ,'LimitSet'
    ,*_LIMITS_MVA
    ,*_owners(8)
    ,*_EMS_BRANCH
]

LINESHUNT_PARAMS: list[str] = [
    'ObjectID'
    ,'BusNumFrom'
    ,'BusNumTo'
    ,'Circuit'
    ,'ID'
    ,'BusNumLoc'
    ,'Status'
    ,'MWNom'
    ,'MvarNom'
    ,*_owners(4)
    ,'DataMaintainerAssign'
    ,'DataMaintainerInherit'
]


def get_case_data(SimAuto: pw.SimAutoApi) -> CaseDict:
    print('get_case_data()')
    return {
        'Bus':{
            'table_name': 'Bus'
            ,'df': pw.get_df(SimAuto, 'Bus', BUS_PARAMS)
        }
        ,'Load':{
            'table_name': 'Load'
            ,'df': pw.get_df(SimAuto, 'Load', LOAD_PARAMS)
        }
        ,'Gen':{
            'table_name': 'Gen'
            ,'df': pw.get_df(SimAuto, 'Gen', GEN_PARAMS)
        }
        ,'Branch':{
            'table_name': 'Branch'
            ,'df': pw.get_df(SimAuto, 'Branch', BRANCH_PARAMS, "BranchDeviceType notcontains 'Transformer'")
        }
        ,'Transformer':{
            'table_name': 'Branch'
            ,'df': pw.get_df(SimAuto, 'Branch', TRANSFORMER_PARAMS, "BranchDeviceType = 'Transformer'")
        }
        ,'LineShunt':{
            'table_name': 'LineShunt'
            ,'df': pw.get_df(SimAuto, 'LineShunt', LINESHUNT_PARAMS)
        }
    }

# ------------------ Dummy buses ------------------
def create_dummy_bus_aux(SimAuto: pw.SimAutoApi, dummy_bus_fp: Path) -> None:
    """Saves the open case's multi-section line dummy bus numbers, as an aux file which renumbers another case to match."""
    pw.run(SimAuto, 'SaveData("'+str(dummy_bus_fp)+'", AUX, MultiSectionLine, [BusNumFrom,BusNameFrom,BusNumTo,BusNameTo,Circuit], [Bus], , [], NO, NO);')

    content = dummy_bus_fp.read_text(encoding="utf-8")
    content = content.replace("&", " ")
    content = content.replace("<SUBDATA Bus>", "<SUBDATA BusRenumber>")
    dummy_bus_fp.write_text(content, encoding="utf-8")

def open_gv_case(SimAuto: pw.SimAutoApi, fp: Path, dummy_bus_fp: Path) -> None:
    """Opens a GridView EPC, and renumbers its multi-section line dummy buses to match the PWB seed."""
    pw.open_case(SimAuto, fp)
    pw.run(SimAuto, 'EnterMode(EDIT);')
    result = SimAuto.RunScriptCommand(f'LoadAux("{dummy_bus_fp}",YES);')
    # Printed rather than raised, as before: lines which aren't in this EPC may report errors.
    if result[0] != '':
        print(f'LoadAux DummyBus messages: {result[0]}')

# ------------------ Missing elements ------------------
def missing_rows(left_df: pd.DataFrame, right_df: pd.DataFrame) -> pd.DataFrame:
    """Rows of left_df whose ObjectID is not in right_df."""
    return left_df[~left_df['ObjectID'].isin(right_df['ObjectID'])].copy()

def create_missing_elements(SimAuto: pw.SimAutoApi, left_case_dict: CaseDict, right_case_dict: CaseDict) -> dict[str,pd.DataFrame]:
    # Any elements on the left, which aren't on the right, will get created.
    print('create_missing_elements()')

    missing_dict: dict[str,pd.DataFrame] = {}

    with pw.creating(SimAuto):
        for element_type, left in left_case_dict.items():
            print(f'Creating missing {element_type} elements')
            missing_df = missing_rows(left['df'], right_case_dict[element_type]['df'])
            missing_dict[element_type] = missing_df

            # Insert the elements into the case with an initially open status.
            create_df = missing_df.copy()
            if 'Status' in create_df.columns:
                create_df['Status'] = 'Open'

            # Several GridView transformers are in automatic control with crazy tap settings. Disable automatic controls.
            if element_type == 'Transformer':
                create_df['AutoControl'] = 'NO'

            # To create objects, you cannot have 'ObjectID' in the list of fields.
            fields = [c for c in create_df.columns if c != 'ObjectID']
            pw.set_df(SimAuto, left['table_name'], create_df, fields)

    return missing_dict

def set_created_line_shunts(SimAuto: pw.SimAutoApi, created_df: pd.DataFrame) -> pd.DataFrame:
    """
    Closes the line shunts which create_missing_elements() made Open (`created_df`, with their EPC statuses) and the EPC has
    Closed. Before set_branch_statuses(), so a new line comes in with its reactors. Returns those which diverged (left Open), or
    are not in the case (PowerWorld didn't create them).
    """
    closed = created_df[created_df['Status'] == 'Closed']
    lost = missing_rows(closed, pw.get_df(SimAuto, 'LineShunt', ['ObjectID']))
    if len(lost):
        print(f'WARNING: {len(lost)} of the {len(closed)} line shunts to close were not created.')
        closed = closed.drop(index=lost.index)
    failed = pw.set_df_bisect(SimAuto, 'LineShunt', closed, ['ObjectID', 'Status'])
    if failed:
        print(f'WARNING: {len(failed)} of the {len(closed)} line shunts to close diverged, and stay Open.')
    return pd.concat([closed.loc[failed], lost])

def get_gv_loads(SimAuto: pw.SimAutoApi, gv_fps: list[Path], dummy_bus_fp: Path) -> pd.DataFrame:
    """
    Gathers load data from all GridView EPCs, since X1/X2/X3 etc distributed generation loads
    are dynamically generated by GridView for each hour.
    """
    gv_load_df_list = []
    for gv_fp in gv_fps:
        open_gv_case(SimAuto, gv_fp, dummy_bus_fp)
        gv_load_df_list.append(pw.get_df(SimAuto, 'Load', LOAD_PARAMS))
        SimAuto.CloseCase()
    return pd.concat(gv_load_df_list, ignore_index=True).drop_duplicates(subset='ObjectID', keep='first')

def create_distgen_XN_loads(SimAuto: pw.SimAutoApi, gv_load_df: pd.DataFrame) -> pd.DataFrame:
    """
    With the TopoSeed case open, creates all loads from gv_load_df which don't exist already.
    New loads will be in a normal-open status, with MW=0 MVAR=0 for all related values.
    Returns a dataframe of all distributed generation loads which were created.
    """
    pw_load_df = pw.get_df(SimAuto, 'Load', ['ObjectID'])
    missing_df = missing_rows(gv_load_df, pw_load_df)
    missing_df[['Status', 'DistStatus']] = 'Open'
    missing_df[['SMW', 'SMvar', 'DistMWInput', 'DistMvarInput', 'IMW', 'IMvar', 'ZMW', 'ZMvar']] = 0

    # To create objects, you cannot have 'ObjectID' in the list of fields.
    with pw.creating(SimAuto):
        pw.set_df(SimAuto, 'Load', missing_df, [c for c in missing_df.columns if c != 'ObjectID'])

    return missing_df

# ------------------ Transformer taps ------------------
def transformer_is_okay(df: pd.DataFrame) -> pd.Series:
    def near_one(s: pd.Series) -> pd.Series:
        return (s - 1.0).abs() < TAP_THRESHOLD
    return (near_one(df['Tap'])
            & near_one(df['NomkVFrom'] / df['XFNomkVbaseFrom']) & near_one(df['TapFixedFrom'])
            & near_one(df['NomkVTo'] / df['XFNomkVbaseTo']) & near_one(df['TapFixedTo']))

def fix_transformer_taps(SimAuto: pw.SimAutoApi) -> pd.DataFrame:
    """On the open, solved case. Returns the transformers with bad taps as they were; Fixed False: the fix diverged."""
    # In GridView, some transformer models may have transformer nominal kV and tap positions which are aggregious errors.
    # GridView doesn't have issues with this (DC Loadflow), but this certainly will cause problems in PowerWorld.
    # If Nominal kV and Tap positions are far out of range, fix them to 1.0 PU based on the bus nominal kV.
    fields = [
        'ObjectID'
        ,'ControlType'
        ,'NomkVFrom'
        ,'XFNomkVbaseFrom'
        ,'NomkVTo'
        ,'XFNomkVbaseTo'
        ,'TapFixedFrom'
        ,'TapFixedTo'
        ,'Tap'
    ]
    df = pw.get_df(SimAuto, 'Branch', fields, "BranchDeviceType = 'Transformer'")
    bad_df = df[~transformer_is_okay(df)]

    fix_df = bad_df.assign(
        XFNomkVbaseFrom=bad_df['NomkVFrom']
        ,XFNomkVbaseTo=bad_df['NomkVTo']
        ,TapFixedFrom=1.0
        ,TapFixedTo=1.0
        ,Tap=1.0
    )
    failed = pw.set_df_bisect(SimAuto, 'Branch', fix_df, ['ObjectID', 'XFNomkVbaseFrom', 'XFNomkVbaseTo', 'TapFixedFrom', 'TapFixedTo', 'Tap'])
    if failed:
        print(f'WARNING: {len(failed)} of the {len(bad_df)} transformers with bad taps keep them: the case diverged with them fixed.')
    return bad_df.assign(Fixed=~bad_df.index.isin(failed))

# ------------------ Branch statuses ------------------
def branch_status_changes(left_case_dict: CaseDict, right_case_dict: CaseDict,
                          created: Collection[str] = ()) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    created: ObjectIDs which create_missing_elements() made (Open). They take their EPC status whatever their type.
    Returns:
        status_targets_df: branches whose status differs between the models (for reporting).
        changes_df: ['ObjectID', 'Status', 'StatusLeft'] for right-model branches which need a status change.
    """
    def branches(case_dict: CaseDict) -> pd.DataFrame:
        # Get Transformer and Non-Transformer branch statuses by ObjectID.
        return pd.concat([case_dict[k]['df'][['ObjectID','Status','BranchDeviceType']] for k in ('Branch', 'Transformer')], ignore_index=True)

    # GridView may drop some branch types from its EPC exports. Exclude them from the status changes, by the right model's
    # type only: the EPC may type the same branch otherwise, and it must not look missing there.
    right_df = branches(right_case_dict)
    unsupported = right_df['BranchDeviceType'].isin(UNSUPPORTED_GV_BRANCH_TYPES) & ~right_df['ObjectID'].isin(created)
    right_df = right_df[~unsupported].drop(columns=['BranchDeviceType'])

    # right df, with ['ObjectID', 'Status', 'StatusLeft']
    merged_df = right_df.merge(branches(left_case_dict).drop(columns=['BranchDeviceType']), on='ObjectID', how='left', suffixes=('', 'Left'))

    # Save a copy of the status targets for reporting purposes.
    status_targets_df = merged_df[merged_df['Status'] != merged_df['StatusLeft']].sort_values(by='StatusLeft')

    # Any branches that don't exist on the left will need to be opened.
    merged_df['StatusLeft'] = merged_df['StatusLeft'].fillna('Open')
    changes_df = merged_df[merged_df['Status'] != merged_df['StatusLeft']].copy()

    return status_targets_df, changes_df

def set_branch_statuses(SimAuto: pw.SimAutoApi, left_case_dict: CaseDict, right_case_dict: CaseDict, created: Collection[str] = ()) -> list[pd.DataFrame]:
    """
    With the "Right" case open, sets the "Right" model branch statuses to match those from the "Left" model.
    created: see branch_status_changes().
    Returns [status_targets_df, fail_df].
    """
    status_targets_df, changes_df = branch_status_changes(left_case_dict, right_case_dict, created)
    failed = pw.set_df_bisect(SimAuto, 'Branch', changes_df.assign(Status=changes_df['StatusLeft']), ['ObjectID', 'Status'])
    return [status_targets_df, changes_df.loc[failed]]

# ------------------ Targets (step 02) ------------------
TARGET_FIELDS = {
    table: ['ObjectID', 'BusNum', 'BusName', 'NomkV', 'ID', *scale.STATUS[table], *scale.SCALED[table],
            # Gens: the swing balances raise them up to MWMax, spread by area & GenType like area mode.
            *(['MW', 'MWMin', 'MWMax', 'AreaNumber', 'UnitTypeCode', 'FuelTypeCode'] if table == 'Gen' else [])]
    for table in scale.STATUS
}

EPC_ONLY_COLUMNS = ['Table', 'ObjectID', 'BusNum', 'BusName', 'ID', 'MW']

def epc_only_elements(gv: dict[str,pd.DataFrame], case: dict[str,pd.DataFrame]) -> pd.DataFrame:
    """
    The EPC's Closed gens and loads whose ObjectID is not in the case (build_targets() has nothing to put them on, so they
    drop out of the targets), as EPC_ONLY_COLUMNS rows: gens (MW = MWSetPoint) before loads (MW = SMW, GridView's constant
    power), biggest |MW| first. Elements carrying nothing (gen at 0 MW, load at 0 MW and 0 Mvar) are left out. Warns when any.
    """
    frames = []
    for table, mw, zero in (('Gen', 'MWSetPoint', ['MWSetPoint']), ('Load', 'SMW', ['SMW', 'SMvar'])):
        df = missing_rows(gv[table], case[table])
        df = df[(df['Status'] == 'Closed') & (df[zero].fillna(0.0) != 0).any(axis=1)]
        df = df.assign(Table=table, MW=df[mw].fillna(0.0))
        frames.append(df.sort_values('MW', ascending=False, key=abs, kind='stable')[EPC_ONLY_COLUMNS])
    out = pd.concat(frames, ignore_index=True)
    if len(out):
        parts = []
        for table, g in out.groupby('Table', sort=False):
            names = ', '.join(f'{r.BusName.strip() if isinstance(r.BusName, str) else r.BusNum} {r.ID}' for r in g.head(3).itertuples())
            parts.append(f'{len(g)} {table.lower()}{"s" if len(g) > 1 else ""} {g["MW"].sum():,.1f} MW net (e.g. {names})')
        print(f'WARNING: the EPC has Closed elements which the case lacks, left out of the targets: {"; ".join(parts)}.')
    return out

def compute_pw_targets(SimAuto: pw.SimAutoApi, gv_fp: Path, pw_fp: Path, dummy_bus_fp: Path) -> tuple[dict[str, pd.DataFrame], dict[str, Any]]:
    """
    Returns (targets {'Gen': df, 'Load': df}, reports {'swing': swing_epc() of the main island's gens, 'epc_only':
    epc_only_elements(): the EPC's Closed gens & loads which the case lacks}), taking the GridView EPC's gens & loads into
    the PWB case. See build_targets().
    """
    open_gv_case(SimAuto, gv_fp, dummy_bus_fp)
    gv = {table: pw.get_df(SimAuto, table, fields) for table, fields in TARGET_FIELDS.items()}

    pw.open_case(SimAuto, pw_fp)
    case = {table: pw.get_df(SimAuto, table, fields) for table, fields in TARGET_FIELDS.items()}
    slack = slack_buses(SimAuto)
    island_by_bus = islands.seed_islands(SimAuto, slack)
    SimAuto.CloseCase()

    targets = build_targets(gv, case, slack)
    islands.exclude_islands(targets, island_by_bus)     # Gens/loads outside the main island are turned off before scaling.
    main_gen = case['Gen'][islands.island_reason(case['Gen'], island_by_bus) == '']    # A second island's slack has no goal.
    return targets, {'swing': swing_epc(gv['Gen'], main_gen, slack), 'epc_only': epc_only_elements(gv, case)}

def build_targets(gv: dict[str,pd.DataFrame], case: dict[str,pd.DataFrame], swing_buses: Collection[int] = ()) -> dict[str,pd.DataFrame]:
    """
    Puts the case's gens & loads side by side with their GridView targets (each element to its own EPC value).
    The swing is never scaled: the giant swing, and any gen on swing_buses (the slack bus). The solution sets their MW.
    """
    targets = {}
    for table, statuses in scale.STATUS.items():
        gv_df = gv[table]
        if table == 'Load':
            # GridView uses constant power (SMW/SMvar) only. Its I, Z and distributed generation are ignored (left in the
            # load table at seed-case values): target them 0 / Open.
            gv_df = gv_df.assign(IMW=0.0, IMvar=0.0, ZMW=0.0, ZMvar=0.0, DistStatus='Open', DistMWInput=0.0, DistMvarInput=0.0)

        fields = [*statuses, *scale.SCALED[table]]
        df = case[table].merge(gv_df[['ObjectID', *fields]], on='ObjectID', how='left', suffixes=('', '_Target'))
        for f in fields:
            df[f'{f}_Seed'] = df[f]

        # Elements which aren't in the GridView hour are opened.
        df = df.fillna({**{f'{s}_Target': 'Open' for s in statuses}, **{f'{c}_Target': 0.0 for c in scale.SCALED[table]}})

        # Anything open, now or in the target, is at 0 MW / 0 Mvar.
        for suffix in ('', '_Target'):
            for status, zeroed in statuses.items():
                df.loc[df[status + suffix] == 'Open', [c + suffix for c in zeroed]] = 0.0

        df['ExclusionReason'] = ''
        targets[table] = df.set_index('ObjectID')

    gen_df = targets['Gen']
    swing = (gen_df['ID'] == SWING_ID) | gen_df['BusNum'].isin(swing_buses)
    gen_df.loc[swing, 'Status_Target'] = 'Closed'
    scale.exclude(gen_df, swing, 'Swing Unit')
    return targets
