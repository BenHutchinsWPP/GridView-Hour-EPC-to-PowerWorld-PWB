"""
Hydro priority packing (area mode). The plan spreads a hydro group's MW over every unit it commits, so a site at 50% has
all its units online at 50%, which is unstable; operators run fewer units near their best output. With a priority file,
the plan's Hydro MW is re-dispatched onto fewer units, each at about UNIT_TARGET of its MWMax, in the file's order.

The file (CSV; other columns are ignored):
    Number of Bus, ID, Site, Priority Order
MODE:
    'off'   : nothing changes.
    'river' : per area, the listed units' planned MW in total is re-dispatched over all of that area's listed units,
              by Priority Order (one order for the whole file).
    'site'  : per area & Site, each site keeps its planned MW, re-dispatched over its own units by Priority Order.
Either way each area's (and each area & GenType's) planned total is unchanged: only which listed Hydro units carry it.

pack() runs inside area_gen.gen_targets(), after the plan's make-up, so the plan (Planned MW) includes it.
"""
from pathlib import Path
import pandas as pd

MODE = 'off'
FILE = 'Seed/HydroPriority.csv'     # Relative to the repo folder (or an absolute path).
UNIT_TARGET = 0.90                  # Online units run at about this share of their MWMax.
UNIT_MIN = 0.80                     # A group packed outside UNIT_MIN..UNIT_MAX is flagged in the `hydro` sheet. UNIT_MIN
UNIT_MAX = 0.95                     # is also the lowest share a unit is brought on at while the group is short of capacity.
MODES = ('off', 'river', 'site')
GEN_TYPE = 'Hydro'                  # Only units of this GenType are packed; other listed units are ignored (warned).

COLUMNS = {'Number of Bus': 'BusNum', 'ID': 'ID', 'Site': 'Site', 'Priority Order': 'Priority'}
REPO = Path(__file__).resolve().parents[1]

def file_path() -> Path:
    fp = Path(FILE)
    return fp if fp.is_absolute() else REPO / fp

def read_priority(fp: Path | None = None) -> pd.DataFrame:
    """
    The priority file as BusNum (int), ID (text, stripped), Site, Priority (number). Raises ValueError on a missing
    column, a blank or non-numeric cell, a unit listed twice, or a Priority Order used twice in one group (the whole
    file in 'river' mode, one Site in 'site' mode). Fully blank rows are dropped.
    """
    fp = file_path() if fp is None else Path(fp)
    try:
        raw = pd.read_csv(fp, dtype=str, keep_default_na=False, encoding='utf-8-sig')
    except UnicodeDecodeError:      # Excel's plain "CSV" on Windows.
        raw = pd.read_csv(fp, dtype=str, keep_default_na=False, encoding='cp1252')
    raw.columns = [str(c).strip() for c in raw.columns]
    missing = [c for c in COLUMNS if c not in raw.columns]
    if missing:
        raise ValueError(f'{fp.name}: missing column(s) {missing}. It needs {list(COLUMNS)} (other columns are ignored).')
    df = raw[list(COLUMNS)].rename(columns=COLUMNS).apply(lambda s: s.str.strip())
    df = df[(df != '').any(axis=1)]
    blank = df[(df == '').any(axis=1)]
    if len(blank):
        first = blank.iloc[0]
        raise ValueError(f'{fp.name}: blank cells in {len(blank)} row(s), first in the row with bus {first["BusNum"]!r} ID {first["ID"]!r} '
                         f'Site {first["Site"]!r}.')
    for col, name in (('BusNum', 'Number of Bus'), ('Priority', 'Priority Order')):
        num = pd.to_numeric(df[col], errors='coerce')
        if num.isna().any():
            raise ValueError(f'{fp.name}: {name} must be a number, not {df.loc[num.isna(), col].iloc[0]!r}.')
        df[col] = num
    if (df['BusNum'] % 1 != 0).any():
        raise ValueError(f'{fp.name}: Number of Bus must be a whole number.')
    df['BusNum'] = df['BusNum'].astype(int)
    df['ID'] = df['ID'].str.upper()
    twice = df[df.duplicated(['BusNum', 'ID'], keep=False)]
    if len(twice):
        raise ValueError(f'{fp.name}: unit(s) listed twice: ' + ', '.join(f'bus {b} ID {i}' for b, i in twice[['BusNum', 'ID']].drop_duplicates().head(5).itertuples(index=False)))
    group = ['Site'] if MODE == 'site' else []
    same = df[df.duplicated(group + ['Priority'], keep=False)]
    if len(same):
        where = ' within a Site' if group else ' (river mode: one order for the whole file)'
        raise ValueError(f'{fp.name}: Priority Order used twice{where}: ' + ', '.join(
            f'{s} {p:g}' if group else f'{p:g}' for s, p in same[['Site', 'Priority']].drop_duplicates().head(5).itertuples(index=False)))
    return df.reset_index(drop=True)

def _walk(target: float, cap: list[float], order: list[int], first: int | None = None) -> list[int]:
    """
    choose()'s walk over cap in `order`. While the chosen units can't carry the target, a unit is added if the group
    would then be at UNIT_MIN or more (a unit that would take it lower is skipped for now: a later, smaller one may fit
    better). Once they can carry it, a unit is added only if it brings the group's share closer to UNIT_TARGET. If the
    walk ends short of capacity, the skipped units are added in order until the target fits. first: a unit taken
    before the walk, whatever its share.
    """
    chosen, total, skipped = ([], 0.0, []) if first is None else ([first], cap[first], [])
    for i in order:
        if i == first:
            continue
        new = total + cap[i]
        if total < target:      # Short of capacity.
            if target / new >= UNIT_MIN:
                chosen.append(i); total = new
            else:
                skipped.append(i)
        elif abs(target / new - UNIT_TARGET) < abs(target / total - UNIT_TARGET):
            chosen.append(i); total = new
    for i in skipped:
        if total >= target:
            break
        chosen.append(i); total += cap[i]
    return chosen

def _in_band(share: float) -> bool:
    return UNIT_MIN - 1e-9 <= share <= UNIT_MAX + 1e-9

def _drop_unneeded(target: float, cap: list[float], chosen: list[int]) -> list[int]:
    """
    While chosen is outside UNIT_MIN..UNIT_MAX: drops the units it can do without, last in priority order first, where
    the rest still carry the target and land closer to UNIT_TARGET.
    """
    kept, total = sorted(chosen), sum(cap[i] for i in chosen)
    for i in reversed(kept.copy()):
        if _in_band(target / total):
            break
        rest = total - cap[i]
        if rest >= target and abs(target / rest - UNIT_TARGET) < abs(target / total - UNIT_TARGET):
            kept.remove(i); total = rest
    return kept

def choose(target: float, cap: list[float]) -> list[int]:
    """
    Which units (positions in cap, in priority order) carry target MW (> 0), each at the same share of its cap.
    Priority order wins while it lands inside UNIT_MIN..UNIT_MAX (_walk()). Outside the band, the units it can do without
    are dropped (_drop_unneeded()): e.g. 100, 100, 800 MW units at 700 MW run the 800 alone at 88%, not all three at 70%.
    If that is still outside, each unit is tried first in turn (whatever its share; the rest in priority order, then the
    same dropping), and the result closest to UNIT_TARGET is taken.
    """
    order = list(range(len(cap)))
    share = lambda picked: target / sum(cap[i] for i in picked)
    best = _walk(target, cap, order)
    if _in_band(share(best)):
        return sorted(best)
    best = _drop_unneeded(target, cap, best)
    if _in_band(share(best)):
        return best
    for u in order:         # The first unit too: _walk() may have skipped it.
        other = _drop_unneeded(target, cap, _walk(target, cap, order, first=u))
        if abs(share(other) - UNIT_TARGET) < abs(share(best) - UNIT_TARGET) - 1e-9:
            best = other
    return best

def _names(df: pd.DataFrame, n: int = 5) -> str:
    return ', '.join(f'bus {b} ID {i}' for b, i in df[['BusNum', 'ID']].head(n).itertuples(index=False)) + (' ...' if len(df) > n else '')

REPORT_COLUMNS = ['AreaNumber', 'Site', 'Units', 'Target MW', 'Units MWMax', 'Before Online', 'Before Online MWMax', 'Before %',
                  'After Online', 'After Online MWMax', 'After %', 'Flag']

def pack(df: pd.DataFrame, priority: pd.DataFrame | None) -> pd.DataFrame:
    """
    Re-dispatches the listed Hydro units of gen_targets()' working table df (all the case's scalable gens: BusNum, ID,
    AreaNumber, GenType, MWMax, Status_Target, MWSetPoint_Target), in place, and returns the `hydro` sheet (a row per
    group). Each group (an area in 'river' mode, an area & Site in 'site' mode) keeps its total planned MW: choose()
    picks its online units, all at the same share of MWMax, the rest go Open at 0 MW. A group is left as planned when
    any unit plans negative MW (pumping), or its MW exceeds the MWMax of all its units. A 0 MW group goes all Open.
    """
    if MODE == 'off' or priority is None:
        return pd.DataFrame(columns=REPORT_COLUMNS)
    key = df['ID'].astype(str).str.strip().str.upper()
    p = priority.set_index(['BusNum', 'ID'])
    idx = pd.MultiIndex.from_arrays([df['BusNum'].astype(int), key])
    listed = idx.isin(p.index)
    found = set(idx[listed])
    absent = priority[[k not in found for k in zip(priority['BusNum'], priority['ID'])]]
    if len(absent):
        print(f'Hydro priority: {len(absent)} listed unit(s) are not among the plan\'s gens (not in the case, on the slack '
              f'bus, outside the main island, or a DC tie / load unit): {_names(absent)}.')
    units = df[listed].copy()
    info = p.reindex(idx[listed])
    units['Site'] = info['Site'].to_numpy()
    units['Priority'] = info['Priority'].to_numpy()
    other = units['GenType'] != GEN_TYPE
    if other.any():
        print(f'Hydro priority: {other.sum()} listed unit(s) are not {GEN_TYPE} and are left as planned: {_names(units[other])}.')
    no_cap = ~other & ~(units['MWMax'].fillna(0.0) > 0)
    if no_cap.any():
        print(f'Hydro priority: {no_cap.sum()} listed unit(s) have no MWMax and are left as planned: {_names(units[no_cap])}.')
    units = units[~other & ~no_cap]
    if MODE == 'site':
        split = units.groupby('Site')['AreaNumber'].nunique()
        if (split > 1).any():
            print(f'Hydro priority: site(s) {", ".join(map(str, split.index[split > 1]))} span more than one area: '
                  f'each area\'s part is packed on its own.')

    rows = []
    for keys, g in units.groupby(['AreaNumber', 'Site'] if MODE == 'site' else ['AreaNumber']):
        g = g.sort_values('Priority', kind='stable')
        on = g['Status_Target'] == 'Closed'
        mw = g['MWSetPoint_Target'].where(on, 0.0).fillna(0.0)
        cap = g['MWMax'].astype(float)
        target = float(mw.sum())
        row = {'AreaNumber': keys[0], 'Site': keys[1] if MODE == 'site' else '(river)', 'Units': len(g), 'Target MW': target,
               'Units MWMax': cap.sum(), 'Before Online': int(on.sum()), 'Before Online MWMax': cap[on].sum()}
        row['Before %'] = target / row['Before Online MWMax'] if row['Before Online MWMax'] else 0.0
        if (mw < -1e-6).any() or target > cap.sum() + 1e-6:
            flag, status, new = ('pumping: left as planned' if (mw < -1e-6).any() else 'over MWMax: left as planned'), g['Status_Target'], mw
        elif target <= 1e-6:
            flag, status, new = '', pd.Series('Open', index=g.index), pd.Series(0.0, index=g.index)
        else:
            pick = g.index[choose(target, cap.tolist())]
            share = target / cap[pick].sum()
            status = pd.Series('Open', index=g.index).mask(g.index.isin(pick), 'Closed')
            new = (cap * share).where(g.index.isin(pick), 0.0)
            flag = '' if _in_band(share) else 'outside band'
        df.loc[g.index, 'Status_Target'] = status
        df.loc[g.index, 'MWSetPoint_Target'] = new
        after = status == 'Closed'
        row.update({'After Online': int(after.sum()), 'After Online MWMax': cap[after].sum()})
        row['After %'] = target / row['After Online MWMax'] if row['After Online MWMax'] else 0.0
        row['Flag'] = flag
        rows.append(row)
    report = pd.DataFrame(rows, columns=REPORT_COLUMNS)
    if len(report):
        out = report[report['Flag'] != '']
        flagged = '; flagged: ' + ', '.join(f'area {a} {s} ({f})' for a, s, f in out[['AreaNumber', 'Site', 'Flag']].itertuples(index=False)) if len(out) else ''
        print(f'Hydro priority ({MODE}): {len(report)} group(s), {int(report["Before Online"].sum())} -> '
              f'{int(report["After Online"].sum())} units online{flagged}.')
    return report
