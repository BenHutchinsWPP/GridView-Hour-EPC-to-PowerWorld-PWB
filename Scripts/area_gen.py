"""
Area mode's gen targets: each area & GenType's EPC total spread over the PWB's units (unit commitment, dispatch, plan make-up).
area.build_targets() puts them in the plan. The balances spread their MW with the same functions (spread_by_group()).
"""
from collections.abc import Callable, Sequence
import numpy as np
import pandas as pd
from . import case_tables

# ------------------ Spreading MW over gens ------------------
def capacity_share(target: float, cap: pd.Series) -> pd.Series:
    """Spreads target (>= 0) over units in proportion to cap (>= 0): the same fraction of cap on each, at most all of it."""
    total = cap.sum()
    return cap * (min(target / total, 1.0) if total > 0 else 0.0)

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
COMMIT_MAX_CF = 0.94
# Warn when a group is scaled below this fraction of its basis: its units stay online at low output (maybe under MWMin).
LOW_FACTOR_WARNING = 0.3

def commit(rows: pd.DataFrame, target: float, gen_type: str, epc_online: set) -> pd.Series:
    """
    Which units of one bucket are online (True) for `target` MW. Only units with capacity in the direction of the
    target count (MWMax > 0, or MWMin < 0 for a negative target); units without keep their seed status.
    """
    cap = (rows['MWMax'] if target >= 0 else -rows['MWMin']).fillna(0.0).clip(lower=0)
    able = cap > 0
    online = case_tables.closed(rows).copy()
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
    the others). Any MW still left goes onto units at 0 MW, offline or online, picked by commit() and shared by capacity.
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
            off = rows[(status != 'Closed') | (basis == 0)]       # One online at 0 MW has room too, and took no share above.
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

# ------------------ Gen targets ------------------
MAKEUP = True   # Keep area gen totals: plan Unmet and excluded units' shortfall go onto the group's, then the area's, other units.

# Stop before scaling if more than this share of the EPC's generation (|MW|) has no GenType: its unit & fuel codes are
# probably blank, and every typed bucket in the PWB would be scaled to 0. 1.0 turns the check off.
MAX_UNKNOWN_SHARE = 0.5

def gen_targets(epc_gen: pd.DataFrame, case_gen: pd.DataFrame,
                repack: Callable[[pd.DataFrame], None] | None = None) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Returns (targets, bucket report). targets holds the case's gens which are online now or after commitment,
    except the giant swing and DC ties.
    repack: called on the working table (every scalable gen) after the make-up, to change Status_Target and
    MWSetPoint_Target within the plan (hydro.pack()); what it sets is part of the plan (Planned MW).
    """
    epc_gen, case_gen = case_tables.scalable_gens(epc_gen), case_tables.scalable_gens(case_gen)
    epc = epc_gen.assign(GenType=case_tables.classify_gen_type(epc_gen), P=epc_gen['MWSetPoint'].fillna(0.0).where(case_tables.closed(epc_gen), 0.0))
    # With GEN_TYPES_FROM_PWB a keyed gen has the PWB's codes, Unknown in both cases alike (its PWB unit takes its MW), so
    # only the EPC-only gens can leave typed PWB buckets without their EPC MW.
    own_codes = ~epc['ObjectID'].isin(case_gen['ObjectID']) if case_tables.GEN_TYPES_FROM_PWB else pd.Series(True, index=epc.index)
    unknown, total = epc.loc[(epc['GenType'] == 'Unknown') & own_codes, 'P'].abs().sum(), epc['P'].abs().sum()
    if unknown > MAX_UNKNOWN_SHARE * total:
        raise ValueError(f'{unknown:.0f} MW of the EPC\'s {total:.0f} MW of generation has no GenType (its unit and fuel codes '
                         f'are blank or unknown). Scaling would take the rest of the fleet offline. Map the codes in '
                         f'[area.unit_gentype] / [area.fuel_gentype] in settings.toml, or raise [area] max_unknown_share.')
    epc_online = set(epc.loc[case_tables.closed(epc), 'ObjectID'])

    df = case_gen.copy()
    df['GenType'] = case_tables.classify_gen_type(df)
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
        # units offline or at 0 MW are re-dispatched with a bigger target, so commit() picks units by the usual rules.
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
            idle = (rows_a['Status_Target'] != 'Closed') | (rows_a['MWSetPoint_Target'] == 0)
            off_cap = rows_a['MWMax'].where(idle, 0.0).clip(lower=0).groupby(rows_a['GenType']).sum()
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
    df['Planned MW'] = df['MWSetPoint_Target']      # What the plan placed. Never rescaled: hour_log.areas() measures the balances against it.

    df['MWSetPoint'] = df['MWSetPoint'].where(case_tables.closed(df), 0.0)   # Open units are at 0 MW, as the engine expects.
    case_tables.mark_seed(df, 'Gen')

    on_seed, on_plan = case_tables.closed(df), df['Status_Target'] == 'Closed'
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
        'EPC Online': epc[case_tables.closed(epc)].groupby(keys).size(),
        'EPC Online MWMax': epc[case_tables.closed(epc)].groupby(keys)['MWMax'].sum(),
    }).fillna(0.0)
    report = report[(report.drop(columns='All Units MWMax') != 0).any(axis=1)]   # Drop buckets with nothing online anywhere.
    report['Method'] = report.index.map(lambda k: bucket_method.get(k, ''))
    # Unmet: what the bucket's own units couldn't take. Planned includes what it took for the area's other buckets.
    report['Unmet MW'] = report['Target MW'] - (report['Planned MW'] - report['Make-up MW'])
    df = df.drop(columns='Plan Make-up MW')
    # Units offline before and after aren't touched.
    df = df[on_seed | on_plan]
    return df.set_index('ObjectID'), report.reset_index()
