"""
Step 02 with [run] workers > 1: hours scaled side by side, each in a process and PowerWorld instance of its own, with a
progress bar read from their consoles.
"""
import contextlib
import multiprocessing as mp
import multiprocessing.connection
import os
import re
from pathlib import Path
import traceback
from typing import Any
from . import hour, pw, scale

def _init_worker(workers: int) -> None:
    """Runs in each worker process (which has re-imported pcm_to_pf.py, so the modules' settings are loaded)."""
    # pretest_gens starts its own PowerWorld instances: share the CPUs out between the hours running at once.
    scale.MAX_WORKERS = max(1, (scale.MAX_WORKERS or os.cpu_count() or 1) // workers)

def _scale_one(gv_fp: Path, out_fp: Path, console_fp: Path, s: hour.HourSettings) -> tuple[str | None, str | None]:
    """One hour in a worker, its console written to console_fp. Returns (summary line, error text)."""
    with open(console_fp, 'w', encoding='utf-8', buffering=1) as f, contextlib.redirect_stdout(f), contextlib.redirect_stderr(f):
        print(f'=== {gv_fp.name} ===')
        try:
            # Connected here, so a failed connect (e.g. no free SimAuto seat) costs this hour only.
            return hour.scale_hour(pw.connect(), gv_fp, out_fp, s), None
        except Exception as e:
            traceback.print_exc()
            return None, repr(e)

def _worker(gv_fp: Path, out_fp: Path, console_fp: Path, s: hour.HourSettings, workers: int,
            conn: multiprocessing.connection.Connection) -> None:
    """A worker process: one hour, its result sent back on conn."""
    _init_worker(workers)
    conn.send(_scale_one(gv_fp, out_fp, console_fp, s))
    conn.close()

_MAIN_STEP = re.compile(r'^Main scaling: \d+ -> (\d+) of (\d+)')
_MIDRUN = re.compile(r'\(main scaling at (\d+) of (\d+)\)')
_ANY_STEP = re.compile(r'^([^:]+?)(?: \(main scaling at [^)]*\))?: \d+ -> \d+ of \d+')
MAIN_SHARE = 95         # The progress bar counts an hour's main scaling as 95 of its 100; the runs after it, the rest.

def hour_progress(console_fp: Path) -> tuple[int, str]:
    """
    (0..MAIN_SHARE, what it is doing) for a running hour, from the end of its console: how far its main scaling has
    got, and the label of its latest scaling step (e.g. 'Main scaling', 'Balance 2', 'Final balance 1').
    """
    try:
        with open(console_fp, 'rb') as f:
            f.seek(0, os.SEEK_END)
            f.seek(max(0, f.tell() - 16384))
            lines = f.read().decode('utf-8', 'replace').splitlines()
    except OSError:
        return 0, 'starting'
    stage = next((m[1] for line in reversed(lines) if (m := _ANY_STEP.match(line))), 'planning')
    for line in reversed(lines):
        if line.startswith('Main scaling: done'):
            return MAIN_SHARE, stage
        if (m := _MAIN_STEP.match(line) or _MIDRUN.search(line)):
            return MAIN_SHARE * int(m[1]) // int(m[2]), stage
    return 0, stage

def scale_hours(todo: list[tuple[Path, Path]], workers: int, s: hour.HourSettings, out_dir: Path) -> None:
    """
    Scales every (EPC, output PWB) of todo; the consoles go to out_dir.
    settings.toml must not change meanwhile: s is fixed now, but each process reads the modules' settings as it starts.
    Each hour in a process of its own (spawn, as on Windows: it re-imports pcm_to_pf.py) with its own PowerWorld, at most
    `workers` at once. A process which dies (e.g. PowerWorld takes it down) costs only its own hour. A progress bar
    (tqdm) counts 100 per hour, moving with each running hour's main scaling, and shows what each is doing.
    """
    from tqdm import tqdm
    print(f'Scaling {len(todo)} hours, {workers} at a time. Each hour\'s console: {out_dir / "<hour>_Console.txt"}')
    ctx = mp.get_context('spawn')
    pending, n, failed = list(todo), 0, 0
    running: dict[Any, tuple[Any, Path, Path]] = {}     # Pipe end -> (process, EPC, console).
    seen: dict[str, int] = {}       # Hour -> its progress so far (never goes back on the bar).
    with tqdm(total=100 * len(todo), unit='%', dynamic_ncols=True, smoothing=0.05,
              bar_format='{percentage:3.0f}% |{bar}| {elapsed}<{remaining} {desc}') as bar:
        def redraw() -> None:
            hours = []
            for _, gv_fp, console_fp in running.values():
                progress, stage = hour_progress(console_fp)
                seen[gv_fp.stem] = max(seen.get(gv_fp.stem, 0), progress)
                hours.append(f'{gv_fp.stem} {stage} {progress}%')
            bar.update(100 * n + sum(seen[gv.stem] for _, gv, _ in running.values()) - bar.n)
            bar.set_description_str(f'{n}/{len(todo)} done' + (f', {failed} failed' if failed else '') + ' | ' + ' | '.join(hours))

        while pending or running:
            while pending and len(running) < workers:
                gv_fp, out_fp = pending.pop(0)
                console_fp = out_dir / (gv_fp.stem + '_Console.txt')
                recv, send = ctx.Pipe(duplex=False)
                p = ctx.Process(target=_worker, args=(gv_fp, out_fp, console_fp, s, workers, send))
                p.start()
                send.close()        # The child's end: recv then sees EOF if the child dies without sending.
                running[recv] = (p, gv_fp, console_fp)
            # On the pipes: a child with a long error text can't exit until it is read. And on the processes: on Windows, one that
            # dies while starting may leave its pipe open, with no EOF.
            ready = multiprocessing.connection.wait([*running, *(p.sentinel for p, _, _ in running.values())], timeout=2.0)
            for recv in [r for r, (p, _, _) in running.items() if r in ready or p.sentinel in ready]:
                p, gv_fp, _ = running.pop(recv)
                try:
                    summary, error = recv.recv() if recv.poll() else (None, None)
                except (EOFError, OSError):         # OSError: it died in the middle of sending.
                    summary, error = None, None
                p.join()
                recv.close()
                n += 1
                seen.pop(gv_fp.stem, None)
                if error is None and summary is None and p.exitcode != 0:
                    error = f'its process died (exit code {p.exitcode})'
                if error:
                    failed += 1
                    bar.write(f'[{n}/{len(todo)}] FAILED: {gv_fp.name}: {error} (see {gv_fp.stem}_Console.txt)')
                else:
                    bar.write(f'[{n}/{len(todo)}] {summary or gv_fp.stem + ": done (no log, see its console)"}')
            redraw()
