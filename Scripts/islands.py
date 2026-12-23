"""
Electrical islands: which buses are outside the main island of the seed (both modes: its gens & loads there are turned off before
scaling) and of the EPC (area mode: its gens & loads there are left out of the targets).
"""
from collections.abc import Collection, Iterable, Sequence
import numpy as np
import pandas as pd
from . import case_tables, pw, scale
from .swing import SWING_ID, slack_buses

MAIN_ISLAND = 1     # Bus IslandNumber of the main island. Any other (or blank) is a separate island.

def bus_islands(SimAuto: pw.SimAutoApi) -> pd.Series:
    """IslandNumber of each bus (NaN where blank), by bus number."""
    return pw.get_df(SimAuto, 'Bus', ['Number', 'IslandNumber']).set_index('Number')['IslandNumber']

def main_island_buses(SimAuto: pw.SimAutoApi) -> set[int]:
    """The buses of the open, solved case's main island."""
    by_bus = bus_islands(SimAuto)
    return set(by_bus.index[(by_bus == MAIN_ISLAND).fillna(False)])

def seed_islands(SimAuto: pw.SimAutoApi, swing_buses: Collection[int]) -> pd.Series | None:
    """
    With the seed PWB open: solves it, and returns checked_islands(), or None (islands not checked, with a warning) if
    the case doesn't solve.
    """
    if not pw.solve(SimAuto):
        print('WARNING: the seed does not solve; islands are not checked.')
        return None
    return checked_islands(SimAuto, swing_buses)

def epc_islands(SimAuto: pw.SimAutoApi) -> pd.Series | None:
    """
    With the EPC open: solves it as a DC power flow (GridView's own balance is DC, and PowerWorld numbers the islands
    when it solves), and returns checked_islands(), or None (a warning: all of the EPC counts) if it doesn't solve. Read
    the EPC's tables first: the solution moves its slack.
    """
    dc = lambda value: pw.set_df(SimAuto, 'Sim_Solution_Options_Value', pd.DataFrame({'VariableName': ['DCApprox'], 'ValueField': [value]}),
                                 ['VariableName', 'ValueField'])
    dc('YES')
    try:
        if not pw.solve_dc(SimAuto):
            print('WARNING: the EPC does not solve as a DC power flow; its islands are not checked.')
            return None
        return checked_islands(SimAuto, slack_buses(SimAuto), 'EPC')
    finally:
        dc('NO')        # The PWB, opened next, must solve as AC.

def pwb_islands_for_epc(epc: dict[str, pd.DataFrame], island_by_bus: pd.Series | None) -> pd.Series | None:
    """The PWB's islands (seed_islands()) for the EPC's units: an EPC bus which the PWB lacks counts as in the main island."""
    if island_by_bus is None:
        return None
    buses = {n for df in epc.values() for n in df['BusNum']}
    return island_by_bus.reindex(island_by_bus.index.union(sorted(buses)), fill_value=MAIN_ISLAND)

def checked_islands(SimAuto: pw.SimAutoApi, swing_buses: Collection[int], case: str = 'PWB') -> pd.Series | None:
    """
    bus_islands() of the open, solved case, or None (with a warning) if no swing bus is in island MAIN_ISLAND (the
    numbering isn't what this code expects, or there is no swing bus). A live second island has a slack
    bus of its own: one swing bus in the main island is enough.
    """
    islands = bus_islands(SimAuto)
    on_swing = islands.reindex(list(swing_buses))
    if not (on_swing == MAIN_ISLAND).any():
        print(f'WARNING: the {case}\'s swing bus is in island {on_swing.tolist()}, not {MAIN_ISLAND}; its islands are not checked.')
        return None
    return islands

def island_reason(df: pd.DataFrame, island_by_bus: pd.Series | None) -> pd.Series:
    """
    Per row: '' if its bus is in the main island (or islands weren't checked), else why it is left out:
    'Island 3, not the main island', or 'No island' (blank IslandNumber, or a bus not found).
    """
    if island_by_bus is None or not len(df):
        return pd.Series('', index=df.index, dtype=object)
    island = df['BusNum'].map(island_by_bus)
    reason = island.map(lambda i: 'No island' if pd.isna(i) else f'Island {int(i)}, not the main island')
    return reason.where((island != MAIN_ISLAND).fillna(True), '').astype(object)

def mark_cut_off(final: dict[str, pd.DataFrame], targets: dict[str, pd.DataFrame], island_by_bus: pd.Series | None) -> None:
    """
    Adds a CutOff column to the scaled case's tables: island_reason() of each gen/load which is Closed there but on a bus
    outside the main island, else ''. Those are on a section which lost its connection while scaling (e.g.
    scale.drop_collapsed_sections()): PowerWorld may leave their Status Closed, but they aren't served. Units already
    Islanded in the targets are not marked (the log accounts for them), nor STATCOMs the scaling added. One warning if any.
    """
    found = []
    for table, df in final.items():
        known = targets[table].index[targets[table]['Islanded']]
        added = (df['ID'] == scale.STATCOM_ID) & ~df['ObjectID'].isin(targets[table].index)
        on = (df['Status'] == 'Closed') & (df['ID'] != SWING_ID) & ~df['ObjectID'].isin(known) & ~added
        df['CutOff'] = island_reason(df, island_by_bus).where(on, '')
        cut = df[df['CutOff'] != '']
        if len(cut):
            mw = cut['MWSetPoint'] if table == 'Gen' else cut[case_tables.LOAD_P].sum(axis=1)
            found.append(f'{len(cut)} {table.lower()}s ({mw.sum():,.1f} MW)')
    if found:
        print(f'WARNING: cut off from the main island while scaling, though still Closed: {" and ".join(found)}. '
              'Left out of Final MW; the exceptions sheet lists them.')

def print_islanded(counts: dict[str, int], reasons: Iterable[str]) -> None:
    """One line for the units found outside the main island, if any."""
    if any(counts.values()):
        names = sorted({r.split(',')[0].replace('Island ', '') if r != 'No island' else 'blank' for r in reasons})
        print(f'Outside the main island, to be turned off: {counts.get("Gen", 0)} gens and {counts.get("Load", 0)} loads '
              f'(islands {", ".join(names)}).')

def turn_off_targets(df: pd.DataFrame, table: str, mask: Sequence[bool] | pd.Series | np.ndarray) -> None:
    """Targets of the rows in mask: every status Open, and the MW/Mvar fields it zeroes at 0 (case_tables.STATUS)."""
    for status, zeroed in case_tables.STATUS[table].items():
        df.loc[mask, f'{status}_Target'] = 'Open'
        df.loc[mask, [f'{c}_Target' for c in zeroed]] = 0.0

def exclude_islands(targets: dict[str, pd.DataFrame], island_by_bus: pd.Series | None) -> None:
    """
    Per-unit (topology) targets: gens/loads outside the main island (island_reason()) are excluded from scaling, with
    that reason even over an earlier one (e.g. a second island's own 'Swing Unit'), and targeted Open at 0 MW, for
    turn_off_islanded() to write. Their Islanded column is True (all False when islands weren't checked).
    """
    counts, reasons = {}, set()
    for table, df in targets.items():
        r = island_reason(df, island_by_bus)
        off = (r != '') & (df['ID'] != SWING_ID)     # Never the giant swing.
        df.loc[off, 'ExclusionReason'] = r[off]
        df['Islanded'] = off
        turn_off_targets(df, table, off)
        counts[table] = int((off & (df['Status'] == 'Closed')).sum())
        reasons |= set(r[off])
    print_islanded(counts, reasons)

def turn_off_islanded(SimAuto: pw.SimAutoApi, targets: dict[str, pd.DataFrame]) -> None:
    """
    With the case open, before scaling: writes every gen/load outside the main island (its Islanded column is True)
    that is Closed now Open at 0 MW, as its targets say. Each write is solve-checked and bisected; those which diverge stay as they are (printed; the exceptions sheet's Final Status shows them Closed).
    """
    counts, failed_ids = {}, []
    for table in ('Load', 'Gen'):       # Loads first: a live island's gens (its slack too) can't go while it has load.
        df = targets[table]
        rows = df[df['Islanded'] & (df['Status'] == 'Closed')]
        if not len(rows):
            continue
        new_df = rows.copy()
        for c in [*case_tables.STATUS[table], *case_tables.SCALED[table]]:
            new_df[c] = rows[f'{c}_Target']
        failed = scale.apply_rows(SimAuto, table, df, new_df[['BusNum', 'ID', *case_tables.STATUS[table], *case_tables.SCALED[table]]])
        counts[table] = len(rows) - len(failed)
        failed_ids += list(failed)
    if counts:
        print(f'Turned off {counts.get("Gen", 0)} gens and {counts.get("Load", 0)} loads outside the main island'
              + (f'; {len(failed_ids)} stay on (the case diverged without them): {", ".join(map(str, failed_ids[:5]))}'
                 + (' ...' if len(failed_ids) > 5 else '') if failed_ids else '') + '.')
