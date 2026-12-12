#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""FX hourly news-surprise backtest - WALK FORWARD WINDOW SCAN (1..N) + bar chart.

Vectorized version: every event x TP x SL grid is simulated with numpy at once,
then walk-forward only slices pre-computed arrays.
"""
from __future__ import annotations
import csv, os, sys
from datetime import datetime, date, time, timezone, timedelta
from zoneinfo import ZoneInfo
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import numpy as np

PAIRS = ['AUDUSD','EURUSD','GBPUSD','NZDUSD','USDCAD','USDCHF','USDJPY']
TP_VALUES = list(range(1,16))
SL_VALUES = list(range(1,16))
LOT_UNITS = 1000
COMMISSION_USD = 0.05

TP_ARR = np.array(TP_VALUES)
SL_ARR = np.array(SL_VALUES)
NT, NS = len(TP_VALUES), len(SL_VALUES)
OUTCOMES = ['SL', 'TP', 'WEEKEND_CLOSE', 'WEEKEND_CLOSE_FALLBACK', 'OPEN']
C_SL, C_TP, C_WC, C_WCF, C_OPEN = range(5)
NOT_TRADABLE = -1

MAJOR_BROKER_SWAP_POINTS = {
    "EURUSD": {"long": -7.8, "short": 3.2},
    "GBPUSD": {"long": -1.8, "short": -0.3},
    "USDJPY": {"long": 0.1,  "short": -25.0},
    "AUDUSD": {"long": 0.4, "short": -2.3},
    "NZDUSD": {"long": -4.4, "short": 0.3},
    "USDCAD": {"long": 5.7,  "short": -6.9},
    "USDCHF": {"long": 8, "short": -10.9},
}

EASTERN = ZoneInfo('America/New_York')
WEEKEND_CLOSE_LOCAL_TIME = time(17, 0)
WEEKEND_FLATTEN_HOURS_BEFORE = 2
WEEKEND_CUTOFF_WEEKDAY = 4


def weekly_cutoff_local(event_date):
    friday = event_date + timedelta(days=WEEKEND_CUTOFF_WEEKDAY - event_date.weekday())
    close_local = datetime.combine(friday, WEEKEND_CLOSE_LOCAL_TIME).replace(tzinfo=EASTERN)
    return close_local - timedelta(hours=WEEKEND_FLATTEN_HOURS_BEFORE)



def read_market(folder):
    """Returns {pair: dict(ts=minutes-since-epoch int64, o,h,l,c=float64 arrays)} sorted by time."""
    market = {}
    for pair in PAIRS:
        path = os.path.join(folder, pair + '60.csv')
        if not os.path.isfile(path):
            raise FileNotFoundError(f'File not found: {path}')
        ts_s, vals = [], []
        with open(path, newline='', encoding='utf-8-sig') as f:
            for line_no, row in enumerate(csv.reader(f, delimiter='\t'), 1):
                if not row or all(not x.strip() for x in row): continue
                if len(row) < 6: raise ValueError(f'{path} line {line_no}: six columns required.')
                try:
                    vals.append((float(row[1]), float(row[2]), float(row[3]), float(row[4])))
                    ts_s.append(row[0].strip())
                except Exception as e:
                    raise ValueError(f'{path} line {line_no}: invalid data ({e})')
        try:
            ts = np.array(ts_s, dtype='datetime64[m]').astype(np.int64)
        except ValueError:
            ts = np.array([int(datetime.strptime(s, '%Y-%m-%d %H:%M').replace(tzinfo=timezone.utc).timestamp()) // 60
                           for s in ts_s], dtype=np.int64)
        a = np.array(vals, dtype=float).reshape(-1, 4)
        order = np.argsort(ts, kind='stable')
        ts, a = ts[order], a[order]
        market[pair] = dict(ts=ts, o=np.ascontiguousarray(a[:, 0]), h=np.ascontiguousarray(a[:, 1]),
                            l=np.ascontiguousarray(a[:, 2]), c=np.ascontiguousarray(a[:, 3]))
    return market


def parse_num(s):
    cleaned = s.strip().replace('%','').replace(',','').replace('<','').replace('>','')
    if not cleaned:
        return None
    return float(cleaned)


def parse_events(text, limit, require_surprise=True):
    rows=list(csv.reader(text.splitlines(), delimiter='\t'))
    if not rows: return []
    headers=[x.strip().lower() for x in rows[0]]
    if not all(k in headers for k in ('history','actual','forecast')):
        rows=[line.split() for line in text.splitlines() if line.strip()]
        headers=[x.strip().lower() for x in rows[0]]
    try: hi,ai,fi=(headers.index(k) for k in ('history','actual','forecast'))
    except ValueError: raise ValueError('History, Actual, and Forecast headers are required.')
    parsed=[]
    for n,row in enumerate(rows[1:],2):
        if len(row)<=hi: continue
        try:
            d=datetime.strptime(row[hi].strip(), '%b %d, %Y').date()
        except Exception: continue
        
        if not require_surprise:
            parsed.append({'date':d,'actual':0,'forecast':0,'surprise':0})
            continue
        
        if len(row)<=max(ai,fi): continue
        try:
            a = parse_num(row[ai])
            f = parse_num(row[fi])
            if a is None:
                continue
            if f is None:
                f = a
        except Exception: continue
        surprise = a - f
        if surprise != 0:
            parsed.append({'date':d,'actual':a,'forecast':f,'surprise':surprise})
    parsed.sort(key=lambda e:e['date'])
    return parsed[-limit:]



def event_schedule(events, entry_clock):
    """Per event: (entry_utc_minutes, cutoff_utc_minutes) or None if not tradable. Computed once."""
    out = []
    for ev in events:
        cutoff_local = weekly_cutoff_local(ev['date'])
        local = datetime.combine(ev['date'], entry_clock).replace(tzinfo=EASTERN)
        if ev['date'].weekday() >= 5 or local >= cutoff_local:
            out.append(None)
            continue
        out.append((int(local.astimezone(timezone.utc).timestamp()) // 60,
                    int(cutoff_local.astimezone(timezone.utc).timestamp()) // 60))
    return out


def simulate_event(pair, m, idx, side, cutoff):
    """Simulate the whole TP x SL grid for one trade at once.
    Returns (net_pnl[NT,NS], outcome_code[NT,NS]). Same rules as the old simulate_fast + pnl_usd."""
    ts, o_, h_, l_, c_ = m['ts'], m['o'], m['h'], m['l'], m['c']
    entry = o_[idx]
    usd_quote = pair.endswith('USD')

    if usd_quote:
        target = entry + side * TP_ARR / LOT_UNITS
        stop = entry - side * SL_ARR / LOT_UNITS
    else:
        if side == 1:
            tp_move = TP_ARR * entry / (LOT_UNITS - TP_ARR)
            sl_move = SL_ARR * entry / (LOT_UNITS + SL_ARR)
        else:
            tp_move = TP_ARR * entry / (LOT_UNITS + TP_ARR)
            sl_move = SL_ARR * entry / (LOT_UNITS - SL_ARR)
        target = entry + side * tp_move
        stop = entry - side * sl_move
    tgt = target[:, None]
    stp = stop[None, :]

    end = int(np.searchsorted(ts, cutoff, 'left'))        # first bar at/after cutoff
    nb = end - idx - 1                                     # bars after entry, before cutoff

    # fallback (identical for every TP/SL that never triggers)
    if end < len(ts) and ts[end] == cutoff:
        fcode, fexit = C_WC, o_[end]
    else:
        fcode = C_WCF if (ts[end - 1] + 60 >= cutoff or ts[-1] >= cutoff) else C_OPEN
        fexit = c_[end - 1]

    code = np.full((NT, NS), fcode, dtype=np.int8)
    exitp = np.full((NT, NS), fexit, dtype=float)
    held = np.full((NT, NS), float(nb))

    if nb > 0:
        sl_ = slice(idx + 1, end)
        o, h, l = o_[sl_], h_[sl_], l_[sl_]
        ob, hb, lb = o[:, None, None], h[:, None, None], l[:, None, None]
        if side == 1:
            trig = (ob <= stp) | (ob >= tgt) | (hb >= tgt) | (lb <= stp)
        else:
            trig = (ob >= stp) | (ob <= tgt) | (lb <= tgt) | (hb >= stp)
        hit = trig.any(axis=0)
        if hit.any():
            k = trig.argmax(axis=0)                        # first triggering bar per (tp, sl)
            ok, lk, hk = o[k], l[k], h[k]
            if side == 1:
                gsl, gtp, hsl = ok <= stp, ok >= tgt, lk <= stp
            else:
                gsl, gtp, hsl = ok >= stp, ok <= tgt, hk >= stp
            sb = np.broadcast_to(stp, (NT, NS)); tb = np.broadcast_to(tgt, (NT, NS))
            ex = np.where(gsl | gtp, ok, np.where(hsl, sb, tb))
            cd = np.where(gsl, C_SL, np.where(gtp, C_TP, np.where(hsl, C_SL, C_TP))).astype(np.int8)
            code = np.where(hit, cd, code)
            exitp = np.where(hit, ex, exitp)
            held = np.where(hit, k + 1.0, held)

    delta = side * (exitp - entry)
    gross = LOT_UNITS * delta if usd_quote else LOT_UNITS * delta / exitp
    swap_points = MAJOR_BROKER_SWAP_POINTS[pair]['long' if side == 1 else 'short']
    net = gross - COMMISSION_USD - swap_points * 0.01 * (held / 24.0)
    return net, code


def preprocess_all_events(market, events, entry_clock, strategy_mode):
    """pnl[P,E,NT,NS] and code[P,E,NT,NS] (code -1 = not tradable)."""
    print(f'🔄 Pre-processing {len(events)} events for all pairs...')
    sched = event_schedule(events, entry_clock)
    E, P = len(events), len(PAIRS)
    pnl = np.zeros((P, E, NT, NS))
    code = np.full((P, E, NT, NS), NOT_TRADABLE, dtype=np.int8)

    for p, pair in enumerate(PAIRS):
        m = market[pair]
        ts = m['ts']
        usd_quote = pair.endswith('USD')
        for e, ev in enumerate(events):
            sc = sched[e]
            if sc is None: continue
            entry_ts, cutoff = sc
            idx = int(np.searchsorted(ts, entry_ts, 'right')) - 1
            if idx < 0 or ts[idx] != entry_ts: continue

            if strategy_mode in ('candle_color', 'candle_color_fade'):
                if idx == 0: continue
                green = m['c'][idx - 1] > m['o'][idx - 1]
                side = (1 if green else -1) if strategy_mode == 'candle_color' else (-1 if green else 1)
            elif strategy_mode == 'inverse':
                side = (1 if ev['surprise'] > 0 else -1) if usd_quote else (-1 if ev['surprise'] > 0 else 1)
            else:
                side = (-1 if ev['surprise'] > 0 else 1) if usd_quote else (1 if ev['surprise'] > 0 else -1)

            pnl[p, e], code[p, e] = simulate_event(pair, m, idx, side, cutoff)

    print('✅ Pre-processing complete!')
    return dict(pnl=pnl, code=code, closed=(code >= 0) & (code != C_OPEN))


def best_3x3_cell(grid):
    """grid[NT,NS] with NaN for invalid cells. Pick the 3x3 block with the highest summed PnL
    (all 9 cells must be valid), then the highest-PnL cell inside it.
    Falls back to the best single cell if no full 3x3 block exists."""
    nt, ns = grid.shape
    blocks = sum(grid[i:nt - 2 + i, j:ns - 2 + j] for i in range(3) for j in range(3))
    if np.isfinite(blocks).any():
        bi, bj = np.unravel_index(int(np.nanargmax(np.where(np.isfinite(blocks), blocks, -np.inf))), blocks.shape)
        sub = grid[bi:bi + 3, bj:bj + 3]
        si, sj = np.unravel_index(int(np.argmax(sub)), sub.shape)
        return bi + si, bj + sj
    return np.unravel_index(int(np.nanargmax(grid)), grid.shape)


def find_best_strategy_from_window(R, a, b):
    """Pair = highest % of green (avg PnL > 0) TP/SL cells (tie -> higher overall avg PnL).
    TP/SL = highest-PnL cell inside the best 3x3 block of that pair."""
    best_p, best_key, best_grid = None, None, None
    for p in range(len(PAIRS)):
        cnt = R['closed'][p, a:b].sum(axis=0)
        valid = cnt > 0
        if not valid.any(): continue
        sums = np.add.reduce(R['pnl_c'][p, a:b], axis=0)
        avg = sums[valid] / cnt[valid]
        key = (float((avg > 0).sum()) / len(avg), sum(avg.tolist()) / len(avg))
        if best_key is None or key > best_key:
            best_key, best_p = key, p
            grid = np.full((NT, NS), np.nan)
            grid[valid] = avg
            best_grid = grid
    if best_p is None:
        return None, None, None, None
    ti, si = best_3x3_cell(best_grid)
    return best_p, TP_VALUES[ti], SL_VALUES[si], float(best_grid[ti, si])


def walk_forward_test_optimized(R, events, window_size, verbose=True):
    if 'pnl_c' not in R:
        R['pnl_c'] = np.where(R['closed'], R['pnl'], 0.0)
    pr = print if verbose else (lambda *a, **k: None)
    results = []
    total_events = len(events)
    pr(f'\n🚀 Starting walk-forward test:')
    pr(f'   Window size: {window_size} events')
    pr(f'   Total events: {total_events}')
    pr(f'   Test events: {total_events - window_size}\n')

    for i in range(window_size, total_events):
        a = i - window_size
        test_event = events[i]
        step_num = i - window_size + 1
        base = {'step': step_num, 'train_start': a + 1, 'train_end': i, 'test_event_num': i + 1,
                'test_date': test_event['date']}
        pr(f'Step {step_num}/{total_events - window_size}: Train {a+1}-{i}, test {i+1} ({test_event["date"]})', end=' ')

        p, tp, sl, avg_pnl = find_best_strategy_from_window(R, a, i)
        if p is None:
            pr('⚠️ No valid strategy')
            results.append({**base, 'best_pair': None, 'best_tp': None, 'best_sl': None,
                            'train_avg_pnl': None, 'test_pnl': None, 'test_outcome': None})
            continue

        pair = PAIRS[p]
        ti, si = TP_VALUES.index(tp), SL_VALUES.index(sl)
        c = int(R['code'][p, i, ti, si])
        if c == NOT_TRADABLE:
            pr(f'→ {pair} TP{tp}/SL{sl} → NOT_TRADABLE')
            results.append({**base, 'best_pair': pair, 'best_tp': tp, 'best_sl': sl,
                            'train_avg_pnl': avg_pnl, 'test_pnl': None, 'test_outcome': 'NOT_TRADABLE'})
            continue
        test_pnl = float(R['pnl'][p, i, ti, si])
        pr(f'→ {pair} TP{tp}/SL{sl} → {OUTCOMES[c]} ${test_pnl:.2f}')
        results.append({**base, 'best_pair': pair, 'best_tp': tp, 'best_sl': sl, 'train_avg_pnl': avg_pnl,
                        'test_pnl': test_pnl if c != C_OPEN else None, 'test_outcome': OUTCOMES[c]})
    return results


def create_walkforward_report(results, folder, window_size, strategy_mode):
    """Create Excel report with walk-forward test results."""
    wb = Workbook()
    ws = wb.active
    ws.title = 'Walk Forward Results'
    
    # Headers
    ws.append([
        'Step',
        'Train Start',
        'Train End',
        'Test Event #',
        'Test Date',
        'Best Pair',
        'Best TP',
        'Best SL',
        'Train Avg PnL',
        'Test PnL',
        'Test Outcome',
        'Cumulative PnL'
    ])
    
    # Data
    cumulative_pnl = 0
    tradable_results = [r for r in results if r['test_pnl'] is not None]
    
    for r in results:
        if r['test_pnl'] is not None:
            cumulative_pnl += r['test_pnl']
        
        ws.append([
            r['step'],
            r['train_start'],
            r['train_end'],
            r['test_event_num'],
            r['test_date'],
            r['best_pair'],
            r['best_tp'],
            r['best_sl'],
            r['train_avg_pnl'],
            r['test_pnl'],
            r['test_outcome'],
            cumulative_pnl if r['test_pnl'] is not None else None
        ])
    
    # Summary sheet
    summary = wb.create_sheet('Summary', 0)
    summary.append(['Walk-Forward Test Summary'])
    summary.append([])
    summary.append(['Parameter', 'Value'])
    summary.append(['Window Size', window_size])
    summary.append(['Strategy Mode', strategy_mode.upper()])
    summary.append(['Total Steps', len(results)])
    summary.append(['Tradable Events', len(tradable_results)])
    summary.append([])
    
    if tradable_results:
        total_pnl = sum(r['test_pnl'] for r in tradable_results)
        wins = sum(1 for r in tradable_results if r['test_pnl'] > 0)
        losses = sum(1 for r in tradable_results if r['test_pnl'] < 0)
        breakeven = sum(1 for r in tradable_results if r['test_pnl'] == 0)
        win_rate = wins / len(tradable_results) * 100 if tradable_results else 0
        avg_pnl = total_pnl / len(tradable_results)
        avg_win = sum(r['test_pnl'] for r in tradable_results if r['test_pnl'] > 0) / wins if wins > 0 else 0
        avg_loss = sum(r['test_pnl'] for r in tradable_results if r['test_pnl'] < 0) / losses if losses > 0 else 0
        
        summary.append(['Results', ''])
        summary.append(['Total PnL', total_pnl])
        summary.append(['Winning Trades', wins])
        summary.append(['Losing Trades', losses])
        summary.append(['Breakeven Trades', breakeven])
        summary.append(['Win Rate %', win_rate])
        summary.append(['Average PnL per Trade', avg_pnl])
        summary.append(['Average Win', avg_win])
        summary.append(['Average Loss', avg_loss])
        if losses > 0 and avg_loss != 0:
            pf = abs(avg_win * wins / (avg_loss * losses))
            summary.append(['Profit Factor', pf])
    
    # Format
    for ws_format in wb.worksheets:
        ws_format.freeze_panes = 'A2'
        for cell in ws_format[1]:
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = PatternFill('solid', fgColor='1F4E78')
            cell.alignment = Alignment(horizontal='center', wrap_text=True)
        for col in ws_format.columns:
            letter = get_column_letter(col[0].column)
            max_length = max(len(str(c.value or '')) for c in col)
            ws_format.column_dimensions[letter].width = min(40, max(12, max_length + 2))
    
    # Save
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    out = os.path.join(folder, f'fx_walkforward_{strategy_mode}_{stamp}.xlsx')
    wb.save(out)
    return out


def get_paste():
    print('Paste the news table with headers; type END to finish (or use two blank lines):')
    lines = []
    blanks = 0
    while True:
        try:
            line = input()
        except EOFError:
            break
        if line.strip().upper() == 'END':
            break
        if not line.strip():
            blanks += 1
            if blanks >= 2:
                break
        else:
            blanks = 0
            lines.append(line)
    return '\n'.join(lines)


def summarize(results):
    tr = [r['test_pnl'] for r in results if r['test_pnl'] is not None]
    n = len(tr)
    wins = sum(1 for x in tr if x > 0)
    return {'total_pnl': float(sum(tr)), 'trades': n, 'win_rate': (wins / n * 100) if n else 0.0,
            'avg_pnl': (sum(tr) / n) if n else 0.0}


def save_scan_report(rows, folder, strategy_mode, best_w):
    from openpyxl.chart import BarChart, Reference
    wb = Workbook()
    ws = wb.active
    ws.title = 'Window Scan'
    ws.append(['Window Size', 'Total PnL', 'Trades', 'Win Rate %', 'Avg PnL per Trade'])
    for r in rows:
        ws.append([r['window'], r['total_pnl'], r['trades'], r['win_rate'], r['avg_pnl']])
    for cell in ws[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='1F4E78')
        cell.alignment = Alignment(horizontal='center', wrap_text=True)
    ws.freeze_panes = 'A2'
    for i in range(1, 6):
        ws.column_dimensions[get_column_letter(i)].width = 18
    ch = BarChart()
    ch.type = 'col'
    ch.title = f'Total walk-forward PnL by window size ({strategy_mode})'
    ch.x_axis.title = 'Window size (events)'
    ch.y_axis.title = 'Total PnL ($)'
    ch.add_data(Reference(ws, min_col=2, min_row=1, max_row=len(rows) + 1), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=len(rows) + 1))
    ch.legend = None
    ch.width, ch.height = 34, 14
    ws.add_chart(ch, 'G2')
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    out = os.path.join(folder, f'fx_window_scan_{strategy_mode}_{stamp}.xlsx')
    wb.save(out)
    return out


def plot_scan(rows, folder, strategy_mode, best_w):
    try:
        import matplotlib
        import matplotlib.pyplot as plt
    except ImportError:
        print('matplotlib not installed -> chart only in Excel (pip install matplotlib for PNG).')
        return None
    xs = [r['window'] for r in rows]
    ys = [r['total_pnl'] for r in rows]
    colors = ['#1b9e4b' if w == best_w else ('#2f6db5' if y >= 0 else '#c0392b') for w, y in zip(xs, ys)]
    fig, ax = plt.subplots(figsize=(16, 6))
    ax.bar(xs, ys, color=colors)
    ax.axhline(0, color='black', lw=0.8)
    ax.set_xlabel('Window size (events)')
    ax.set_ylabel('Total walk-forward PnL ($)')
    ax.set_title(f'Walk-forward PnL by window size ({strategy_mode}) - best: {best_w}')
    ax.set_xticks(xs[::max(1, len(xs) // 25)])
    fig.tight_layout()
    png = os.path.join(folder, f'fx_window_scan_{strategy_mode}_{datetime.now().strftime("%Y%m%d_%H%M%S")}.png')
    fig.savefig(png, dpi=150)
    try:
        plt.show()
    except Exception:
        pass
    return png


def main():
    folder = os.path.dirname(os.path.abspath(__file__))
    try:
        market = read_market(folder)

        max_w = int(input('Max window size to scan (scans 1..N, e.g., 100): ').strip())
        if max_w < 1:
            raise ValueError('Max window must be at least 1.')
        entry_hour = int(input('Entry hour in US/Eastern (e.g., 9 or 14): ').strip())
        entry_clock = time(hour=entry_hour, minute=0)

        paste_data = get_paste()

        print('\nSelect strategy mode:')
        print('1) NORMAL  2) INVERSE  3) CANDLE COLOR  4) CANDLE COLOR FADE')
        mode_input = input('Enter mode (1, 2, 3, or 4): ').strip()
        strategy_mode, require_surprise = {
            '2': ('inverse', True), '3': ('candle_color', False), '4': ('candle_color_fade', False)
        }.get(mode_input, ('normal', True))
        print(f'Selected: {strategy_mode.upper()}')

        events = parse_events(paste_data, limit=999999, require_surprise=require_surprise)
        if len(events) < 2:
            raise ValueError('Not enough events.')
        print(f'✅ Parsed {len(events)} events')

        R = preprocess_all_events(market, events, entry_clock, strategy_mode)
        R['pnl_c'] = np.where(R['closed'], R['pnl'], 0.0)

        rows = []
        top = min(max_w, len(events) - 1)
        if top < max_w:
            print(f'⚠️ Only {len(events)} events -> scanning 1..{top}')
        for w in range(1, top + 1):
            res = walk_forward_test_optimized(R, events, w, verbose=False)
            s = summarize(res)
            rows.append({'window': w, **s})
            print(f'Window {w:>3}: PnL ${s["total_pnl"]:>9.2f} | trades {s["trades"]:>4} | win {s["win_rate"]:.1f}%')

        best = max(rows, key=lambda r: r['total_pnl'])
        print('\n' + '=' * 70)
        print(f'🏆 Best window: {best["window"]}  PnL ${best["total_pnl"]:.2f}  trades {best["trades"]}  win {best["win_rate"]:.1f}%')
        top5 = sorted(rows, key=lambda r: r['total_pnl'], reverse=True)[:5]
        print('Top 5:', ', '.join(f'{r["window"]} (${r["total_pnl"]:.0f})' for r in top5))
        out = save_scan_report(rows, folder, strategy_mode, best['window'])
        print(f'Excel: {out}')
        png = plot_scan(rows, folder, strategy_mode, best['window'])
        if png: print(f'Chart: {png}')
        print('=' * 70)

    except Exception as exc:
        print('Error:', exc, file=sys.stderr)
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == '__main__':
    main()
