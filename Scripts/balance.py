"""
Everything that moves MW because of the swing or a shortfall: the balance before scaling (prebalance_targets()), the
balances during it (midrun_balancer()), the final balance (balance_swing()) and the make-up (makeup()). The swing's
own rules (who it is, its limits and goal) are in Scripts/swing.py.
"""
from collections.abc import Callable, Collection, Iterable
from collections.abc import Set as AbstractSet
import numpy as np
import pandas as pd
from . import area_gen, area_load, case_tables, islands, pw, scale
from .swing import SWING_ID, limits, slack_buses, swing_goal, swing_mw, swing_units

BALANCE_TOL_MW = 25.0       # Stop balancing once the swing is within this of 0 MW...
BALANCE_MAX_ROUNDS = 10     # ...or after this many rounds (losses move with each round, so it takes a few).
# While scaling (midrun_balancer()), balance once the swing goes outside its band:
BALANCE_TRIGGER_MW = 1000.0         # further than this from 0 MW (0: not used)...
BALANCE_AT_SWING_LIMITS = False     # ...or past the swing unit's own MWMax / MWMin (summed, if several).
MIN_OWN_RANGE_MW = 100.0            # With no trigger, the case's own slack needs a range at least this wide to be balanced midrun.


def swing_band(gen: pd.DataFrame, slack_buses: Collection[int]) -> tuple[float, float]:
    """
    (low, high) MW the swing may sit within while scaling, before midrun_balancer() rebalances. The case's own slack
    gens (no giant swing): their limits(), 0 to MWMax (summed). The giant swing: the narrowest of +/- BALANCE_TRIGGER_MW
    (if not 0) and its MWMin / MWMax (if BALANCE_AT_SWING_LIMITS).
    """
    swing = swing_units(gen, slack_buses)
    if len(swing) and not (swing['ID'] == SWING_ID).any():
        lo, hi = limits(swing)
        return float(lo.sum()), float(hi.sum())
    lo, hi = -np.inf, np.inf
    if BALANCE_TRIGGER_MW:
        lo, hi = -BALANCE_TRIGGER_MW, BALANCE_TRIGGER_MW
    if BALANCE_AT_SWING_LIMITS:
        swing = swing_units(gen, slack_buses)
        lo, hi = max(lo, float(swing['MWMin'].sum())), min(hi, float(swing['MWMax'].sum()))
    return lo, hi

def balance_skips(SimAuto: pw.SimAutoApi, final: dict[str, pd.DataFrame], targets: dict[str, pd.DataFrame] | None = None) -> set[str]:
    """
    ObjectIDs a balance leaves alone: gens/loads on buses outside the main island (the swing can't take what they
    move) or outside the scaling voltage band (the balance's own scaling would hold them at once, so their share would
    never move), and, during scaling, those the main scaling holds back or has excluded (`targets`).
    """
    vpu, island = scale.bus_vpu(SimAuto), islands.bus_islands(SimAuto)
    if not (island == islands.MAIN_ISLAND).any():     # Numbering not as expected (or blank): don't skip everything.
        island = pd.Series(islands.MAIN_ISLAND, index=island.index)
    skip = {oid for df in final.values()
            for oid in df.loc[~scale.voltage_ok(df, vpu) | (df['BusNum'].map(island) != islands.MAIN_ISLAND).fillna(True), 'ObjectID']}
    for df in (targets or {}).values():
        skip |= set(df.index[~scale.included(df) | scale.held(df)])
    if targets is not None and 'Gen' in targets:      # Load units (by key) are never moved by a balance.
        skip |= set(targets['Gen'].index[case_tables.is_load_unit(targets['Gen'])])
    return skip

def movable_gens(gen: pd.DataFrame, swing_buses: Collection[int], skip: AbstractSet[str] = frozenset()) -> pd.DataFrame:
    """Gens a balance or make-up may move (a copy): scalable_gens(), Closed, MWSetPoint > 0, not on a swing bus, not in skip (ObjectIDs)."""
    gen = case_tables.scalable_gens(gen)
    return gen[case_tables.closed(gen) & (gen['MWSetPoint'] > 0) & ~gen['BusNum'].isin(swing_buses) & ~gen['ObjectID'].isin(skip)].copy()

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
    change, _ = area_gen.spread_evenly(swing, gen['MWSetPoint'], cap, *case_tables.gen_keys(gen))
    gen['MWSetPoint_Target'] = gen['MWSetPoint'] + change
    gen['MWSetPoint_Seed'] = gen['MWSetPoint']
    gen['Status_Target'] = gen['Status']

    load = final['Load'].iloc[0:0].copy()
    for c in case_tables.SCALED['Load'] + list(case_tables.STATUS['Load']):
        load[f'{c}_Target'] = load[c]
    load['P_Seed'] = pd.Series(dtype=float)

    targets = {'Gen': gen, 'Load': load}
    for df in targets.values():
        df['ExclusionReason'] = ''
    return {t: df.set_index('ObjectID') for t, df in targets.items()}

def prebalance_targets(targets: dict[str, pd.DataFrame], epc: pd.DataFrame | None, loss_change: float = 0.0) -> dict[str, pd.DataFrame] | None:
    """
    Before scaling: moves the targets so that scaling leaves the swing where it is. The change in
    load - gen - dist gen + losses from now to the targets would otherwise land on the swing as it scales (and set off a
    midrun balance every few steps). Gens and loads count only while Closed (an Open one injects nothing, whatever its MW).
    loss_change: estimated target losses less seed losses (loss_estimate()). epc: swing_epc(), the case's own slack gens'
    seed and EPC MW: the rest of the gens make up the difference, so the slack ends at its EPC MW.
    Same rule as a balance: all onto gen, one
    factor on the target MW of every included gen Closed in the target with a positive target, spread_evenly() (capped
    at MWMax); load targets are never moved. What the gens can't take stays on the swing. Returns the moved tables for
    the `runs` sheet (mw_changes()), or None if nothing moved.
    """
    swing_change = float((epc['Seed MW'] - epc['EPC MW']).sum()) if epc is not None else 0.0
    g, l = targets['Gen'], targets['Load']
    g_in, l_in = g[scale.included(g)], l[scale.included(l)]
    on = lambda df, suffix: df['Status' + suffix] == 'Closed'
    p = l_in[case_tables.LOAD_P].sum(axis=1).where(on(l_in, ''), 0.0)
    p_target = l_in[[f'{c}_Target' for c in case_tables.LOAD_P]].sum(axis=1).where(on(l_in, '_Target'), 0.0)
    gen_mw = lambda suffix: g_in['MWSetPoint' + suffix].where(on(g_in, suffix), 0.0).sum()
    def dist(suffix: str) -> float:       # Dist gen injects only while the load and its dist gen are both Closed.
        return l_in['DistMWInput' + suffix].where(on(l_in, suffix) & (l_in['DistStatus' + suffix] == 'Closed'), 0.0).sum()
    swing = ((p_target - p).sum() - (gen_mw('_Target') - gen_mw('')) - (dist('_Target') - dist(''))
             + loss_change + swing_change)
    if abs(swing) < 1.0:
        return None

    gen = g_in[(g_in['Status_Target'] == 'Closed') & (g_in['MWSetPoint_Target'] > 0) & ~case_tables.is_load_unit(g_in)]   # Load units never take a share.
    seed = gen['MWSetPoint_Target']
    cap = gen['MWMax'].where(gen['MWMax'] > seed, seed)     # A target already above MWMax isn't raised.
    new = seed + area_gen.spread_evenly(swing, seed, cap, *case_tables.gen_keys(gen))[0] if len(gen) else seed
    g.loc[gen.index, 'MWSetPoint_Target'] = new

    left = swing - (new.sum() - seed.sum())
    print(f'Targets balanced before scaling: {swing:+.0f} MW would have landed on the swing'
          + (f' (losses {loss_change:+.0f} MW)' if abs(loss_change) >= 1.0 else '')
          + (f' (slack to its EPC MW {swing_change:+.0f} MW)' if abs(swing_change) >= 1.0 else '') + f'; gen {new.sum() - seed.sum():+.0f} MW'
          + (f'; {left:+.0f} MW could not be placed and stays on the swing.' if abs(left) >= 1.0 else '.'))
    return {'Gen': pd.DataFrame({'MWSetPoint': new, 'MWSetPoint_Seed': seed}),
            'Load': pd.DataFrame(columns=case_tables.LOAD_P + ['P_Seed'], dtype=float)}

def mw_changes(moved: dict[str, pd.DataFrame]) -> dict[str, float]:
    """MW moved onto gens and loads by a balance (balance_targets() tables, after scaling)."""
    return {'Gen MW Change': (moved['Gen']['MWSetPoint'] - moved['Gen']['MWSetPoint_Seed']).sum(),
            'Load MW Change': (moved['Load'][case_tables.LOAD_P].sum(axis=1) - moved['Load']['P_Seed']).sum()}

def run_correction(SimAuto: pw.SimAutoApi, run: scale.Run, label: str) -> bool:
    """
    Scales run.moved (balance_targets() / makeup_targets() tables) from where the case is, starting at the largest
    step. The engine edits run.moved in place, so afterwards it holds what was applied. Sets run.log. On a
    pw.SimAutoError the case is left solved at the last good checkpoint: prints 'WARNING: <label> stopped: <e>',
    sets run.log to the error's .log ({} if none), appends 'stopped: <e>' to run.note, and returns False. Any other
    exception propagates (balance_swing() and the hour's own code note a final balance's or make-up's as 'failed'; a
    midrun one ends the main scaling, so the hour). True: it ran to the end.
    """
    assert run.moved is not None, f'{run.name}: no tables to scale'     # Every caller builds the Run with moved tables.
    try:
        run.log = scale.iterate_to_gen_load_targets(SimAuto, run.moved, label=label, initial_step=scale.MAX_STEP)
        return True
    except pw.SimAutoError as e:
        print(f'WARNING: {label} stopped: {e}')
        run.log = e.log or {}      # None when it failed before its first step.
        run.add_note(f'stopped: {e}')
        return False

def balance_swing(SimAuto: pw.SimAutoApi, epc: pd.DataFrame | None, scaled: dict[str, pd.DataFrame] | None = None) -> list[scale.Run]:
    """
    With the case open: moves the swing onto the whole case's gen (see balance_targets()) until it is within
    BALANCE_TOL_MW of its goal (swing_goal(): 0 for the giant swing; the case's own slack gens at their EPC MW where
    their key is in the EPC (`epc`, swing_epc()), else anywhere within their limits). Returns a scale.Run per round that ran
    (`balance<N>`; the swing after a round is the next round's, or the end swing).
    scaled: the main scaling's tables, so units it held back or excluded are left alone here too (balance_skips()).
    """
    slack = slack_buses(SimAuto)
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
                runs[-1].add_note(f'failed: {e!r}')
            else:
                runs.append(scale.Run(f'balance{i + 1}', note=f'failed: {e!r}'))
            exhausted = False
            break
    try:
        swing, _ = swing_mw(case_tables.read_case(SimAuto)['Gen'], slack)
    except Exception:
        swing = np.nan
    for run, nxt in zip(runs, runs[1:]):
        run.after = nxt.before if pd.notna(nxt.before) else swing     # A failed round has no Before.
    if runs:
        runs[-1].after = swing
        if exhausted:
            runs[-1].add_note('stopped at max rounds')
    return runs

def _balance_round(SimAuto: pw.SimAutoApi, i: int, slack: Collection[int], epc: pd.DataFrame | None, scaled: dict[str, pd.DataFrame] | None, runs: list[scale.Run]) -> bool:
    """One balance_swing() round; False once the swing is at its goal, the gens can take no more, or the round's scaling stopped."""
    final = case_tables.read_case(SimAuto)
    swing, swing_buses = swing_mw(final['Gen'], slack)
    lo, hi = swing_goal(final['Gen'], slack, epc)
    print(f'----- Balancing round {i + 1}: swing at {swing:.1f} MW' + (f' (goal {lo:.0f} to {hi:.0f} MW)' if (lo, hi) != (0.0, 0.0) else '') + ' -----')
    if lo - BALANCE_TOL_MW < swing < hi + BALANCE_TOL_MW:
        return False
    m = min(BALANCE_TOL_MW, (hi - lo) / 2)
    aim = float(np.clip(swing, lo + m, hi - m))
    targets = balance_targets(final, swing - aim, swing_buses, balance_skips(SimAuto, final, scaled))
    planned = (targets['Gen']['MWSetPoint_Target'] - targets['Gen']['MWSetPoint']).sum()
    if abs(planned) < 0.01 * abs(swing - aim):      # More rounds would only solve the same case again.
        runs.append(scale.Run(f'balance{i + 1}', before=swing, note='stopped: the gens have no room left to take the swing\'s MW'))
        return False
    run = scale.Run(f'balance{i + 1}', moved=targets, before=swing, ledger='Balance MW')
    runs.append(run)
    return run_correction(SimAuto, run, f'Final balance {i + 1}')

def rescale_targets(targets: dict[str, pd.DataFrame], moved: dict[str, pd.DataFrame]) -> None:
    """
    After a balance (`moved`: balance_targets() tables, after scaling) in the middle of scaling to `targets`:
    works out the factor each moved row was moved by, and has scale.rescale() apply it to the rest of the scaling, so
    that keeps the balance instead of undoing it. Gen targets stay within MWMax.
    """
    gen = moved['Gen']
    scale.rescale(targets['Gen'], gen['MWSetPoint'] / gen['MWSetPoint_Seed'], case_tables.SCALED['Gen'], cap=gen['MWMax'])

def makeup_targets(final: dict[str, pd.DataFrame], targets: dict[str, pd.DataFrame], swing_buses: Collection[int],
                   skip: AbstractSet[str] = frozenset(), nonconforming: Iterable[str] = frozenset()) -> tuple[dict[str, pd.DataFrame], dict[str, float]] | None:
    """
    After the main scaling (area mode): per (AreaNumber, GenType) and per AreaNumber's load, the shortfall S = target -
    value of the main rows which were excluded (held units are excluded at the end of the main run; islanded rows are
    left out). S goes onto other units, read from the live case (`final`, read_case()), so the main tables are never
    touched. Gens: the same group's Closed gens with MW > 0 not on a swing bus, in proportion to MW (capped at MWMax
    going up, floor 0 going down); what they can't take goes onto the rest of the area's gens of every GenType, the same
    way (spread_by_group(), spill_all=False), and what the area can't take stays short. Loads: the area's Closed loads
    with MW > 0, one factor on MW and Mvar; the non-conforming loads (`nonconforming`: reports['nonconforming']) never
    take a share, and count as short only with area_load.MATCH_TOTAL_LOAD. A load unit (LOAD_UNIT_TYPES, in targets['Gen']) which was excluded counts its shortfall
    (-MW) as load shortfall, and never takes a gen share (movable_gens()). skip: ObjectIDs left out (balance_skips()).
    Returns (tables in balance_targets()' shape, {'Gen': MW asked, 'Load': MW asked}), or None if no group is short
    by 1 MW or more.
    """
    def shortfall(df: pd.DataFrame, cur: Callable[[pd.DataFrame], pd.Series], tgt: Callable[[pd.DataFrame], pd.Series],
                  group: Callable[[pd.DataFrame], pd.Series] | None, sign: float = 1.0) -> pd.Series:
        out = df[~scale.included(df) & ~df['Islanded']]
        return case_tables.by_group(out, sign * (tgt(out) - cur(out)), group(out) if group else None)
    tp = lambda df: df[[f'{c}_Target' for c in case_tables.LOAD_P]].sum(axis=1)
    nonc = set(nonconforming)
    tg = targets['Gen']
    s_gen = shortfall(tg[~case_tables.is_load_unit(tg)], lambda d: d['MWSetPoint'], lambda d: d['MWSetPoint_Target'], case_tables.gen_type)
    tl = targets['Load']
    s_load = shortfall(tl if area_load.MATCH_TOTAL_LOAD else tl[~tl.index.isin(nonc)], lambda d: d[case_tables.LOAD_P].sum(axis=1), tp, None)
    # A load unit's shortfall is load shortfall (load = -MW).
    s_load = s_load.add(shortfall(tg[case_tables.is_load_unit(tg)], lambda d: d['MWSetPoint'], lambda d: d['MWSetPoint_Target'], None, sign=-1.0), fill_value=0.0)
    s_gen, s_load = s_gen[s_gen.abs() >= 1.0], s_load[s_load.abs() >= 1.0]
    if not (len(s_gen) or len(s_load)):
        return None

    gen = movable_gens(final['Gen'], swing_buses, skip)
    gen = gen[gen['AreaNumber'].isin(s_gen.index.get_level_values('AreaNumber'))].copy()
    cap = gen['MWMax'].where(gen['MWMax'] > gen['MWSetPoint'], gen['MWSetPoint'])
    change, _ = area_gen.spread_by_group(s_gen, gen['MWSetPoint'], cap, *case_tables.gen_keys(gen), spill_all=False)
    gen = gen[change.abs() > 1e-9]
    gen['MWSetPoint_Target'] = gen['MWSetPoint'] + change[gen.index]
    gen['MWSetPoint_Seed'] = gen['MWSetPoint']
    gen['Status_Target'] = gen['Status']

    load = final['Load']
    load = load[case_tables.closed(load) & ~load['ObjectID'].isin(nonc | set(skip))].copy()
    p = load[case_tables.LOAD_P].sum(axis=1)
    load = load[(p > 0) & load['AreaNumber'].isin(s_load.index.get_level_values('AreaNumber'))]
    p = p[load.index]
    k = (1 + load['AreaNumber'].map(s_load.droplevel('Group')) / load['AreaNumber'].map(p.groupby(load['AreaNumber']).sum())).clip(lower=0.0)
    for c in case_tables.SCALED['Load']:
        load[f'{c}_Target'] = load[c] * k if c in case_tables.LOAD_P + case_tables.LOAD_Q else load[c]
    for c in case_tables.STATUS['Load']:
        load[f'{c}_Target'] = load[c]
    load['P_Seed'] = p

    tables = {'Gen': gen, 'Load': load}
    for df in tables.values():
        df['ExclusionReason'] = ''
    return {t: df.set_index('ObjectID') for t, df in tables.items()}, {'Gen': float(s_gen.sum()), 'Load': float(s_load.sum())}

def makeup(SimAuto: pw.SimAutoApi, targets: dict[str, pd.DataFrame], nonconforming: Iterable[str] = frozenset()) -> list[scale.Run]:
    """
    With the case open, after the main scaling: runs makeup_targets() (a `makeup` run; none if nothing is short).
    A make-up which fails part-way keeps what it applied and the hour carries on. hour_log.areas() reads the Run's moved tables.
    """
    slack = slack_buses(SimAuto)
    final = case_tables.read_case(SimAuto)
    before, swing_buses = swing_mw(final['Gen'], slack)
    made = makeup_targets(final, targets, swing_buses, balance_skips(SimAuto, final, targets), nonconforming)
    if made is None:
        return []
    moved, asked = made
    run = scale.Run('makeup', moved=moved, before=before, ledger='Make-up MW')
    run_correction(SimAuto, run, 'Make-up')     # A failed make-up keeps what it applied; the After read and the note still follow.
    run.after = swing_mw(case_tables.read_case(SimAuto)['Gen'], slack)[0]
    placed = mw_changes(moved)
    run.note = '; '.join(filter(None, [f"gen asked {asked['Gen']:+,.0f} MW, placed {placed['Gen MW Change']:+,.0f} MW; "
                                       f"load asked {asked['Load']:+,.0f} MW, placed {placed['Load MW Change']:+,.0f} MW", run.note]))
    print(f'Make-up: {run.note}.')
    return [run]

def midrun_balancer(SimAuto: pw.SimAutoApi, epc: pd.DataFrame | None) -> tuple[scale.AfterStep, list[scale.Run]]:
    """
    Returns (after_step, runs) for scale.iterate_to_gen_load_targets(). After each step, if the swing is outside
    its band, moves it onto the whole case's gen (balance_targets()), and keeps that in the scaling still to come
    (rescale_targets()). The swing itself is never moved.
    - The giant swing: the band is swing_band(); a balance aims at 0 MW, or at the nearest point a quarter of the band
      inside its edges if 0 is not there.
    - The case's own slack: the pre-balance plans it to go from where it starts to its goal (swing_goal(), `epc`:
      swing_epc()) as the scaling goes, so at each step it is expected at that point of the way. The band is that
      point +/- BALANCE_TRIGGER_MW, within its limits() (0 / MWMax), but at least a half trigger either side of the point a
      balance aims at (so a zero-width range still has a band); a balance aims back at that point. With a trigger of 0
      the band is its limits(), and a range under MIN_OWN_RANGE_MW is not balanced midrun. A slack which strays far
      diverges (about 2 GW on the owner's case), so this keeps it near its plan.
    If a balance leaves the swing outside the band (e.g. gens at MWMax), the band is widened to where it got to, plus
    a margin (BALANCE_TRIGGER_MW, or 10% of the band if that's 0), so the next balance waits until the swing has moved
    that much further.
    Step size: after_step measures how fast the swing drifts from where it should be (per 1/RESOLUTION of progress)
    and returns the largest next step which keeps that drift within BALANCE_TRIGGER_MW, so one big step can't carry
    the swing far past its band before a balance sees it.
    runs: a scale.Run per balance (`midrun<N>`), filled in as they run.
    """
    slack = slack_buses(SimAuto)
    gen0 = pw.get_df(SimAuto, 'Gen', case_tables.GEN_FIELDS)
    lo, hi = swing_band(gen0, slack)
    units0 = swing_units(gen0, slack)
    own_slack = bool(len(units0)) and not (units0['ID'] == SWING_ID).any()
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
        gen = pw.get_df(SimAuto, 'Gen', case_tables.GEN_FIELDS)
        swing, swing_buses = swing_mw(gen, slack)
        b_lo, b_hi = band(progress)
        if b_lo <= swing <= b_hi:
            return step_cap(progress, swing, swing)
        print(f'----- Swing at {swing:.1f} MW, outside {b_lo:.0f} to {b_hi:.0f} MW: balancing onto gen -----')
        final = {'Load': pw.get_df(SimAuto, 'Load', case_tables.LOAD_FIELDS), 'Gen': gen}
        # Gens the scaling takes to 0 MW or below get no share: rescale_targets() would undo it.
        skip = balance_skips(SimAuto, final, targets) | set(targets['Gen'].index[targets['Gen']['MWSetPoint_Target'] <= 0])
        moved = balance_targets(final, swing - aim_for(swing, progress), swing_buses, skip)
        label = f'Balance {len(runs) + 1} (main scaling at {progress} of {scale.RESOLUTION})'
        run = scale.Run(f'midrun{len(runs) + 1}', moved=moved, before=swing, at=f'{progress} of {scale.RESOLUTION}')
        runs.append(run)
        run_correction(SimAuto, run, label)
        notes = [run.note] if run.note else []
        rescale_targets(targets, moved)
        after, _ = swing_mw(pw.get_df(SimAuto, 'Gen', case_tables.GEN_FIELDS), slack)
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
