"""
Step 02's log: the workbook of one hour (areas, exceptions, runs), the hours row step 03 merges, and the console summary line.

Built from the scaled case, the targets and the scale.Runs; nothing here changes a case.
"""
from collections.abc import Collection, Iterable
import numpy as np
import pandas as pd
from . import area_gen, area_load, balance, case_tables, scale

AREAS_COLUMNS = ['AreaNumber', 'Group', 'Seed MW', 'Target MW', 'Unmet MW', 'Not Reached MW', 'Make-up MW', 'Balance MW', 'Final MW', 'Error MW',
                 'Target Mvar', 'Final Mvar', 'Online Seed', 'Online Final', 'Seed Loss MW', 'Est. Loss MW', 'Final Loss MW', 'Note']

LEDGER_TOL_MW = 1.0     # A row's Final further than this from its ledger is noted as unexplained.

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
    runs with a `ledger` (the final balance rounds and the make-up) are read from them (midrun and prebalance runs have
    none: they reach Balance through _Target - Planned MW). Gens on swing_buses are left out, as in build_targets(). The
    non-conforming loads (reports['nonconforming']) are left out of every column but the Load row's Note,
    unless area_load.MATCH_TOTAL_LOAD: then the Load row is all of the area's load.
    Units cut off from the main island while scaling (final's CutOff column, islands.mark_cut_off()) are not in Final MW:
    their MW is in the Note, not 'unexplained'.
    Losses go on each area's Load row: Seed and Est. from reports['area_loss'] (loss_estimate()), Final from final_loss
    (area_losses() of the scaled case). An area with losses but no load gets a Load row for them.
    """
    key = ['AreaNumber', 'Group']
    nonc = set() if area_load.MATCH_TOTAL_LOAD else reports['nonconforming']
    plan = pd.concat([reports['area_gen'].rename(columns={'GenType': 'Group'}),
                      reports['area_load'].rename(columns={'Seed Loads': 'Seed Online'}).assign(Group='Load')]).set_index(key)
    parts: dict[str, pd.Series] = {}

    p_of = lambda df, cols: df[cols].sum(axis=1)
    if targets is not None:
        g, l = targets['Gen'], targets['Load']
        # Islanded rows are out of the ledger, as they are out of Seed, Target and Final (even one that stayed on).
        g, l = g[~g['Islanded']], l[~l['Islanded'] & ~l.index.isin(nonc)]
        not_reached = (case_tables.by_gen(g, g['MWSetPoint_Target'] - g['MWSetPoint'])
                       .add(case_tables.by_group(l, p_of(l, [f'{c}_Target' for c in case_tables.LOAD_P]) - p_of(l, case_tables.LOAD_P)), fill_value=0.0))
        end_target = (case_tables.by_gen(g, g['MWSetPoint_Target']).add(case_tables.by_group(l, p_of(l, [f'{c}_Target' for c in case_tables.LOAD_P])), fill_value=0.0))
        planned = case_tables.by_gen(g, g['Planned MW']).add(case_tables.by_group(l, l['Planned MW']), fill_value=0.0)
        parts['Not Reached MW'] = not_reached
        parts['Balance MW'] = end_target.sub(planned, fill_value=0.0)        # The midrun part.
    for col in ('Balance MW', 'Make-up MW'):
        for t in [r.moved for r in runs if r.ledger == col and r.moved is not None]:
            g, l = t['Gen'], t['Load']
            g = g[~g['BusNum'].isin(swing_buses)]       # Left out of Final MW too (a second slack bus beside the giant swing).
            start = parts[col] if col in parts else case_tables.by_group(g.iloc[:0], [])
            parts[col] = (start.add(case_tables.by_gen(g, g['MWSetPoint'] - g['MWSetPoint_Seed']), fill_value=0.0)
                          .add(case_tables.by_group(l, p_of(l, case_tables.LOAD_P) - l['P_Seed']), fill_value=0.0))
    out_ids: set = set()
    cut_mw = pd.Series(dtype=float)     # Per (AreaNumber, Group): Closed in the scaled case, but cut off.
    if final is not None:
        # Islanded units (excluded rows of the targets) are left out of Final MW, as they are out of Seed and Target.
        out_ids = set().union(*[df.index[df['Islanded']] for df in (targets or {}).values()])
        load = final['Load'][case_tables.closed(final['Load']) & ~final['Load']['ObjectID'].isin(out_ids | nonc)]
        fg = final['Gen']
        lu_ids = set(targets['Gen'].index[case_tables.is_load_unit(targets['Gen'])]) if targets is not None else set()
        # Load units count as load (one coded otherwise in the PWB is a load unit by key: its target row says so).
        fg = fg.assign(GenType=case_tables.classify_gen_type(fg).mask(fg['ObjectID'].isin(lu_ids), case_tables.LOAD_UNIT))
        gen = pd.concat([case_tables.scalable_gens(fg[~case_tables.is_load_unit(fg)]), fg[case_tables.is_load_unit(fg)]])
        # STATCOMs the scaling added (ID 'SC', not in the targets) are not generation; a seed gen with that ID is.
        added = (gen['ID'] == scale.STATCOM_ID) & ~gen['ObjectID'].isin(targets['Gen'].index if targets is not None else [])
        gen = gen[case_tables.closed(gen) & ~gen['BusNum'].isin(swing_buses) & ~gen['ObjectID'].isin(out_ids) & ~added]
        cut_gen, cut_load = _cut_off(gen), _cut_off(load)
        cut_mw = (case_tables.by_gen(gen[cut_gen], gen.loc[cut_gen, 'MWSetPoint'])
                  .add(case_tables.by_group(load[cut_load], p_of(load[cut_load], case_tables.LOAD_P)), fill_value=0.0))
        gen, load = gen[~cut_gen], load[~cut_load]
        parts['Final MW'] = case_tables.by_gen(gen, gen['MWSetPoint']).add(case_tables.by_group(load, p_of(load, case_tables.LOAD_P)), fill_value=0.0)
        parts['Final Mvar'] = case_tables.by_group(load, p_of(load, case_tables.LOAD_Q))
        parts['Online Final'] = case_tables.by_group(gen, 1.0, case_tables.gen_group(gen)).add(case_tables.by_group(load, 1.0), fill_value=0.0)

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
    cut_mw = cut_mw.reindex(index).fillna(0.0)
    out['Note'] = _area_notes(out, plan.reindex(index), ledger - cut_mw)
    islanded = reports.get('islanded', pd.Series(dtype=float)).reindex(index).fillna(0.0)
    still_on = pd.Series(0.0, index=index)
    if final is not None and targets is not None:     # Island units whose turn-off diverged: still Closed at the end.
        on_g = final['Gen'][case_tables.closed(final['Gen']) & final['Gen']['ObjectID'].isin(out_ids)]
        on_l = final['Load'][case_tables.closed(final['Load']) & final['Load']['ObjectID'].isin(out_ids)]
        still_on = (case_tables.by_gen(on_g, on_g['MWSetPoint']).add(case_tables.by_group(on_l, p_of(on_l, case_tables.LOAD_P)), fill_value=0.0)
                    .reindex(index).fillna(0.0))
    note = pd.Series([('outside main island, turned off: ' + (f'{mw - on:.1f} MW' if not on else f'{mw:.1f} MW, of which {on:.1f} MW stayed on'))
                      if mw else '' for mw, on in zip(islanded.to_numpy(), still_on.to_numpy())], index=index)
    epc_off = reports.get('islanded_epc', pd.Series(dtype=float)).reindex(index).fillna(0.0)
    epc_note = ['EPC outside main island, left out: ' + f'{mw:.1f} MW' if mw else '' for mw in epc_off]
    cut_note = [f'cut off from the main island while scaling: {mw:.1f} MW' if mw else '' for mw in cut_mw]
    out['Note'] = ['; '.join(filter(None, n)) for n in zip(out['Note'], note, epc_note, cut_note)]
    return out.reset_index()[AREAS_COLUMNS]

def _cut_off(df: pd.DataFrame) -> pd.Series:
    """Rows of a scaled case's table which islands.mark_cut_off() marked (none without its column)."""
    return df['CutOff'] != '' if 'CutOff' in df else pd.Series(False, index=df.index)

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
            n_only = p.get('EPC-only Nonconforming Loads', 0)
            if pd.notna(n_only) and n_only:
                n.append(f"non-conforming only in the EPC, {'carried by the conforming loads' if area_load.MATCH_TOTAL_LOAD else 'not served'}: {p['EPC-only Nonconforming MW']:.1f} MW ({int(n_only)} load{'s' if n_only != 1 else ''})")
            shift = p.get('Conforming Shift MW', 0)
            if pd.notna(shift) and abs(shift) > 0.05:
                n.append(f'conforming load moved to match the total: {shift:+.1f} MW')
            label = f"load units ({'/'.join(sorted(case_tables.LOAD_UNIT_TYPES))})"
            for what, mw, count in (('set to EPC', 'LU Set To EPC MW', 'LU Set To EPC Loads'), ('scaled with load', 'LU Scaled MW', 'LU Scaled Loads')):
                if p.get(count, 0) and pd.notna(p.get(count)):
                    n.append(f'{label} {what}: {p[mw]:.1f} MW ({int(p[count])})')
            if p.get('Netted Gens', 0) and pd.notna(p.get('Netted Gens')):
                n.append(f"EPC gens ({'/'.join(sorted(area_load.NETTED_GEN_IDS))}) netted from load: {p['Netted Gen MW']:.1f} MW ({int(p['Netted Gens'])})")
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
            if p.get('Method') == 'Scaled' and basis and 0 < (target - unmet) / basis < area_gen.LOW_FACTOR_WARNING:
                n.append(f'scaled to {(target - unmet) / basis:.0%} of basis')
        if pd.notna(o['Final MW']) and abs(o['Final MW'] - ledger.iloc[i]) > LEDGER_TOL_MW:
            n.append(f"unexplained {o['Final MW'] - ledger.iloc[i]:.1f} MW")
        notes.append('; '.join(n))
    return notes

EXCEPTION_COLUMNS = ['Table', 'ObjectID', 'AreaNumber', 'Group', 'BusNum', 'Seed MW', 'Target MW', 'Final MW', 'Final Status', 'Reason']

RUN_COLUMNS = ['Run', 'At', 'Swing MW Before', 'Swing MW After', 'Gen MW Moved', 'Load MW Moved', 'Steps', 'Diverged Steps', 'Note']

def _by_id(df: pd.DataFrame) -> pd.DataFrame:
    return df.set_index('ObjectID') if 'ObjectID' in df.columns else df

def _mw(table: str, df: pd.DataFrame, suffix: str = '') -> pd.Series:
    """Gen MWSetPoint, or Load SMW + IMW + ZMW (the columns present), each with `suffix`."""
    if table == 'Gen':
        return df[f'MWSetPoint{suffix}']
    return df[[f'{c}{suffix}' for c in case_tables.LOAD_P if f'{c}{suffix}' in df.columns]].sum(axis=1)

def _element_info(table: str, df: pd.DataFrame) -> dict:
    """{ObjectID: AreaNumber, Group, BusNum, Seed MW, Target MW} of a targets table (blank where the table lacks it)."""
    if not len(df):
        return {}
    nan = pd.Series(np.nan, index=df.index)
    if table == 'Gen':
        seed = df['MWSetPoint_Seed'] if 'MWSetPoint_Seed' in df else nan
        group = case_tables.gen_type(df) if {'UnitTypeCode', 'FuelTypeCode'} <= set(df.columns) else pd.Series('', index=df.index)
        target = df['Planned MW'] if 'Planned MW' in df else df['MWSetPoint_Target'] if 'MWSetPoint_Target' in df else nan
    else:
        seed = df['P_Seed'] if 'P_Seed' in df else _mw(table, df, '_Seed') if f'{case_tables.LOAD_P[0]}_Seed' in df else nan
        group = pd.Series('Load', index=df.index)
        target = df['Planned MW'] if 'Planned MW' in df else _mw(table, df, '_Target') if f'{case_tables.LOAD_P[0]}_Target' in df else nan
    frame = pd.DataFrame({'AreaNumber': df['AreaNumber'] if 'AreaNumber' in df else nan, 'Group': group,
                          'BusNum': df['BusNum'] if 'BusNum' in df else nan, 'Seed MW': seed, 'Target MW': target})
    return frame.to_dict('index')

def exceptions(runs: list[scale.Run], targets: dict[str, pd.DataFrame] | None = None, final: dict[str, pd.DataFrame] | None = None) -> pd.DataFrame:
    """
    The `exceptions` sheet (EXCEPTION_COLUMNS): a row per gen, load, STATCOM or opened branch not left on plan.
    Reason: '<run>: <reason>' for each run which excluded it or changed the network, joined by '; ' in run order.
    Gens/loads whose final status differs from their target (main `targets`) with no other reason get 'not on target status'.
    Those cut off from the main island while scaling (final's CutOff column) get that reason, and Final MW 0.
    The swing ('Swing Unit') is left out. targets: the main scaling's tables (Seed, Target; None: blank). final: read_case()
    tables of the scaled case, with ObjectID, Status and MW (None: Final columns blank).
    """
    reasons: dict[tuple, list[str]] = {}
    network: dict[tuple, dict] = {}
    for run in runs:
        for table in ('Gen', 'Load'):
            df = run.log.get(table.lower())
            if df is None or not len(df):
                continue
            for oid, reason in df['ExclusionReason'].items():
                if reason and reason != 'Swing Unit':
                    reasons.setdefault((table, oid), []).append(f'{run.name}: {reason}')
        sc = run.log.get('statcom_bus_df')
        if sc is not None and 'BusNum' in sc.columns:
            for bus, closed in zip(sc['BusNum'], sc['Closed']):
                key = ('STATCOM', f'{bus} {scale.STATCOM_ID}')
                reasons.setdefault(key, []).append(f'{run.name}: ' + ('STATCOM added' if closed else 'STATCOM tried, rolled back (not in the case)'))
                network[key] = {'BusNum': bus, 'Final Status': 'Closed' if closed else ''}
        br = run.log.get('dropped_branch_df')
        if br is not None and 'ObjectID' in br.columns:
            for oid in br['ObjectID']:
                reasons.setdefault(('Branch', oid), []).append(f'{run.name}: branch opened (collapse)')
                network[('Branch', oid)] = {'Final Status': 'Open'}

    finals = {t: _by_id(df) for t, df in (final or {}).items()}
    for table, f in finals.items():
        for oid in f.index[_cut_off(f)]:
            reasons.setdefault((table, oid), []).append(f"cut off from the main island ({f.at[oid, 'CutOff']})")
    info: dict[str, dict] = {}
    for table in ('Gen', 'Load'):
        sources = [] if targets is None or table not in targets else [targets[table]]
        sources += [r.log[table.lower()] for r in runs if table.lower() in r.log]
        if table in finals:         # Those in no targets (e.g. non-conforming loads left as is).
            sources.append(finals[table][_cut_off(finals[table])])
        info[table] = {}
        for df in sources:
            for oid, v in _element_info(table, df).items():
                info[table].setdefault(oid, v)
        if targets is not None and table in targets and table in finals and 'Status_Target' in targets[table]:
            t, f = targets[table], finals[table]
            common = t.index.intersection(f.index)
            off = (t.loc[common, 'Status_Target'] != f.loc[common, 'Status']) & (t.loc[common, 'ExclusionReason'] != 'Swing Unit')
            for oid in common[off.to_numpy()]:
                reasons.setdefault((table, oid), ['not on target status'])

    rows = []
    for key in sorted(reasons, key=lambda k: ('Gen', 'Load', 'STATCOM', 'Branch').index(k[0])):
        table, oid = key
        row = {'Table': table, 'ObjectID': oid, 'AreaNumber': pd.NA, 'Group': '', 'BusNum': pd.NA, 'Seed MW': np.nan,
               'Target MW': np.nan, 'Final MW': np.nan, 'Final Status': '', **network.get(key, {}), **info.get(table, {}).get(oid, {})}
        if table in finals and oid in finals[table].index:
            f = finals[table].loc[[oid]]
            row['Final MW'], row['Final Status'] = float(_mw(table, f).iloc[0]), f['Status'].iloc[0]
            if _cut_off(f).any():
                row['Final MW'] = 0.0       # Closed, but not served.
        row['Reason'] = '; '.join(dict.fromkeys(reasons[key]))
        rows.append(row)
    out = pd.DataFrame(rows, columns=EXCEPTION_COLUMNS)
    for c in ('AreaNumber', 'BusNum'):
        out[c] = pd.to_numeric(out[c]).astype('Int64')
    for c in ('Seed MW', 'Target MW', 'Final MW'):
        out[c] = out[c].astype(float)
    return out

def runs_sheet(runs: list[scale.Run]) -> pd.DataFrame:
    """The `runs` sheet (RUN_COLUMNS): a row per scaling run. MW moved: balances only (balance.mw_changes())."""
    rows = []
    for run in runs:
        moved = balance.mw_changes(run.moved) if run.moved is not None else {}
        steps = run.log.get('step_df')
        result = steps['Result'] if steps is not None and 'Result' in steps.columns else pd.Series(dtype=object)
        rows.append({'Run': run.name, 'At': run.at, 'Swing MW Before': run.before, 'Swing MW After': run.after,
                     'Gen MW Moved': moved.get('Gen MW Change', np.nan), 'Load MW Moved': moved.get('Load MW Change', np.nan),
                     'Steps': len(result), 'Diverged Steps': int((result != 'Solved').sum()),
                     'Note': run.note})
    out = pd.DataFrame(rows, columns=RUN_COLUMNS)
    for c in ('Swing MW Before', 'Swing MW After', 'Gen MW Moved', 'Load MW Moved'):
        out[c] = out[c].astype(float)
    return out

HOUR_COLUMNS = ['Hour', 'Status', 'Final Swing MW', 'Unmet MW', 'Not Reached MW', 'Make-up MW', 'Balance MW', 'Worst Error MW', 'Worst AreaNumber',
                'Worst Group', 'Exceptions Gen/Load', 'Exceptions STATCOM', 'Exceptions Branch']

# A run's Note starting 'failed' or 'stopped' (Run.add_note makes the text); old workbooks are read by the same rule.
_CHECK_NOTE = r'(?:^|; )(?:failed|stopped)'

def hour_row(hour: str, sheets: dict[str, pd.DataFrame]) -> dict:
    """One `hours` row from one hour's sheets (missing or empty sheets give blanks, or 0 for counts)."""
    row: dict[str, object] = dict.fromkeys(HOUR_COLUMNS, np.nan)
    row['Hour'] = hour
    runs = sheets.get('runs')
    # Step 02 writes the plan's log before scaling: without a `main` run the hour failed or never finished, and the
    # columns below are the plan's (or blank), not a result.
    if runs is None or 'Run' not in runs or not (runs['Run'] == 'main').any():
        row['Status'] = 'incomplete'
    else:       # Scaled, but a later run (make-up, dist gen, a balance) failed or stopped: the swing may be off its goal.
        notes = runs['Note'].astype(str) if 'Note' in runs else pd.Series(dtype=str)
        row['Status'] = 'check' if notes.str.contains(_CHECK_NOTE).any() else 'ok'
    # Near 0 with a giant swing; with the case's own slack, its end MW (its goal is its EPC MW, or within its limits).
    row['Final Swing MW'] = runs['Swing MW After'].iloc[-1] if runs is not None and len(runs) else np.nan
    areas = sheets.get('areas')
    if areas is not None and len(areas):
        for col in ('Unmet MW', 'Not Reached MW', 'Make-up MW'):
            # Unmet: what groups' own units couldn't take; Make-up covers some of it (and Not Reached) within each area.
            row[col] = areas[col].sum() if col in areas else np.nan      # Make-up MW: not in older logs.
        row['Balance MW'] = areas.loc[areas['Group'] != 'Load', 'Balance MW'].sum()     # Balancing moves gens only.
        err = areas['Error MW'].abs()
        if err.notna().any():
            worst = areas.iloc[int(np.nanargmax(err.to_numpy()))]
            row['Worst Error MW'] = worst['Error MW']
            row['Worst AreaNumber'] = worst['AreaNumber']
            row['Worst Group'] = worst['Group']
    exc = sheets.get('exceptions')
    if exc is not None and len(exc):
        row['Exceptions Gen/Load'] = int(exc['Table'].isin(['Gen', 'Load']).sum())
        row['Exceptions STATCOM'] = int(((exc['Table'] == 'STATCOM') & (exc['Final Status'] == 'Closed')).sum())     # Not those rolled back.
        row['Exceptions Branch'] = int((exc['Table'] == 'Branch').sum())
    else:
        row['Exceptions Gen/Load'] = row['Exceptions STATCOM'] = row['Exceptions Branch'] = 0
    return row

def summary_line(hour: str, log: dict[str, pd.DataFrame]) -> str:
    """The hour's one-line result, from the same `hours` row step 03 merges (hour_row())."""
    row = hour_row(hour, log)
    line = (f'{hour}: swing {row["Final Swing MW"]:.1f} MW; {row["Exceptions Gen/Load"]} exceptions; '
            f'{row["Exceptions STATCOM"]} STATCOMs, {row["Exceptions Branch"]} branches opened')
    if pd.notna(row['Worst Error MW']):        # Area mode: the areas sheet's worst |Error MW|.
        line += f'; worst error area {row["Worst AreaNumber"]} {row["Worst Group"]} {row["Worst Error MW"]:.0f} MW'
    return line
