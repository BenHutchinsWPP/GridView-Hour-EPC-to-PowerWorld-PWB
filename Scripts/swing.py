"""
The swing: who it is (the giant swing, else the case's own slack gens), its MW, its limits and where it should end.
"""
from collections.abc import Collection
import numpy as np
import pandas as pd
from . import pw

SWING_ID = 'xx'     # ID of the giant swing generator.

def slack_buses(SimAuto: pw.SimAutoApi) -> list[int]:
    """The case's swing buses."""
    return pw.get_df(SimAuto, 'Bus', ['Number', 'Slack']).query("Slack == 'YES'")['Number'].tolist()

def _closed(df: pd.DataFrame) -> pd.Series:
    return df['Status'] == 'Closed'

def swing_units(gen: pd.DataFrame, slack_buses: Collection[int]) -> pd.DataFrame:
    """The giant swing (ID SWING_ID) if the case has one Closed, else every Closed gen on a slack bus."""
    on = gen[_closed(gen)]
    swing = on[on['ID'] == SWING_ID]
    return swing if len(swing) else on[on['BusNum'].isin(slack_buses)]

def swing_mw(gen: pd.DataFrame, slack_buses: Collection[int]) -> tuple[float, list[int]]:
    """MW on the swing, and the swing's bus numbers."""
    swing = swing_units(gen, slack_buses)
    return float(swing['MW'].sum()), sorted(set(swing['BusNum']))

def limits(units: pd.DataFrame) -> tuple[pd.Series, pd.Series]:
    """
    (low, high) MW limits of each of the case's own slack gens: 0 (or MWMin, if below 0) to MWMax, a blank one
    unlimited. 0 rather than a positive MWMin (owner 2026-11-17): a wider range for the slack to take up imbalance.
    """
    a, b = units['MWMin'].astype(float).fillna(-np.inf), units['MWMax'].astype(float).fillna(np.inf)
    return a.where(a < b, b).clip(upper=0.0), a.where(a > b, b)

def swing_goal(gen: pd.DataFrame, slack_buses: Collection[int], epc: pd.DataFrame | None = None) -> tuple[float, float]:
    """
    (low, high) MW the swing should end within. The giant swing: 0. The case's own slack gens: each one in `epc`
    (swing_epc()) at its EPC MW kept within limits(), 0 to MWMax (an EPC MW past a limit, or 0 for a slack Open in the
    EPC, aims at that limit), any other anywhere within its limits (a blank limit: unlimited); summed.
    """
    swing = swing_units(gen, slack_buses)
    if not len(swing) or (swing['ID'] == SWING_ID).any():
        return 0.0, 0.0
    lo, hi = limits(swing)
    epc_mw = swing['ObjectID'].map(epc['EPC MW']) if epc is not None and len(epc) else pd.Series(np.nan, index=swing.index)
    matched = epc_mw.notna()
    goal = epc_mw[matched].clip(lower=lo[matched], upper=hi[matched])
    return float(goal.sum() + lo[~matched].sum()), float(goal.sum() + hi[~matched].sum())

def swing_epc(epc_gen: pd.DataFrame, case_gen: pd.DataFrame, swing_buses: Collection[int]) -> pd.DataFrame:
    """
    The case's own slack gens (Closed, on swing_buses) whose key is also in the EPC: 'Seed MW' (their solved MW, or
    MWSetPoint if MW isn't read) and 'EPC MW' (0 if Open in the EPC; kept within limits(): 0 to MWMax), by ObjectID. The balances aim
    each at its EPC MW (swing_goal()). Empty if the case has a Closed giant swing: that one always aims at 0.
    """
    empty = pd.DataFrame(columns=['Seed MW', 'EPC MW'], dtype=float)
    swing = swing_units(case_gen, swing_buses)
    if (swing['ID'] == SWING_ID).any():
        return empty
    slack = swing[swing['ObjectID'].isin(epc_gen['ObjectID'])]
    if not len(slack):
        return empty
    epc = epc_gen.set_index('ObjectID')
    epc_mw = epc['MWSetPoint'].fillna(0.0).where(_closed(epc), 0.0)
    seed = slack['MW'] if 'MW' in slack else slack['MWSetPoint']
    lo, hi = limits(slack)
    goal = slack['ObjectID'].map(epc_mw).clip(lower=lo, upper=hi)     # Within its own limits (swing_goal()).
    return pd.DataFrame({'Seed MW': seed.to_numpy(dtype=float), 'EPC MW': goal.to_numpy(dtype=float)},
                        index=pd.Index(slack['ObjectID'], name='ObjectID'))
