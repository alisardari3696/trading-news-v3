#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""FX hourly news backtest - TWO-MODE WALK FORWARD WINDOW SCAN (1..N) + bar chart.

SURPRISE family : at each step the train window decides NORMAL vs INVERSE.
CANDLE family   : at each step the train window decides CANDLE COLOR vs CANDLE COLOR FADE.
The chosen variant then picks pair + TP/SL and trades the next event.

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


FAMILIES = {
    'surprise': {'label': 'SURPRISE', 'require_surprise': True,
                 'variants': [('normal', 'NORMAL'), ('inverse', 'INVERSE')]},
    'candle':   {'label': 'CANDLE COLOR', 'require_surprise': False,
                 'variants': [('candle_color', 'CANDLE COLOR'), ('candle_color_fade', 'CANDLE COLOR FADE')]},
}


def best_3x3_cell(grid):
    """grid[NT(tp), NS(sl)]. Same rule as 2_allmode.find_best_tp_sl: matrix is [sl][tp], best 3x3 block by
    summed PnL (missing cells count as 0), then the best cell inside that block."""
    g = grid.T                                    # rows = SL, cols = TP
    n0, n1 = g.shape
    blocks = sum(g[i:n0 - 2 + i, j:n1 - 2 + j] for i in range(3) for j in range(3))
    bi, bj = np.unravel_index(int(np.argmax(blocks)), blocks.shape)
    sub = g[bi:bi + 3, bj:bj + 3]
    di, dj = np.unravel_index(int(np.argmax(sub)), sub.shape)
    return bj + dj, bi + di                       # (tp_index, sl_index)


def analyze_window(R, a, b):
    """Per pair stats on events [a, b): green % (cells with avg PnL > 0 out of 225), total, 15x15 grid."""
    out = []
    for p in range(len(PAIRS)):
        cnt = R['closed'][p, a:b].sum(axis=0)
        valid = cnt > 0
        if not valid.any():
            out.append(None)
            continue
        sums = np.add.reduce(R['pnl_c'][p, a:b], axis=0)
        grid = np.zeros((NT, NS))
        grid[valid] = sums[valid] / cnt[valid]
        out.append({'green': float((grid > 0).sum()) / (NT * NS) * 100.0, 'total': float(grid.sum()), 'grid': grid})
    return out


def variant_score(stats):
    """How good a variant was on the train window: avg green % over pairs (tie -> avg total PnL)."""
    st = [s for s in stats if s is not None]
    if not st:
        return None
    return (sum(s['green'] for s in st) / len(st), sum(s['total'] for s in st) / len(st))


def pick_strategy(stats):
    """Pair with the highest green % (tie -> higher total), then best cell of its best 3x3 block."""
    best_key, best_p = None, None
    for p, s in enumerate(stats):
        if s is None: continue
        key = (s['green'], s['total'])
        if best_key is None or key > best_key:
            best_key, best_p = key, p
    ti, si = best_3x3_cell(stats[best_p]['grid'])
    return best_p, ti, si, float(stats[best_p]['grid'][ti, si]), stats[best_p]['green']


def walk_forward_two(Rs, variants, events, w, collect=False):
    """Rs/variants: the two variants of one family. Returns summary dict (+ per-step rows if collect)."""
    E = len(events)
    total, trades, wins = 0.0, 0, 0
    picks = [0, 0]
    rows = []
    for i in range(w, E):
        a = i - w
        stats = [analyze_window(R, a, i) for R in Rs]
        scores = [variant_score(s) for s in stats]
        ok = [k for k in range(2) if scores[k] is not None]
        base = {'step': i - w + 1, 'test_event_num': i + 1, 'test_date': events[i]['date']}
        if not ok:
            if collect: rows.append({**base, 'variant': None, 'pair': None, 'tp': None, 'sl': None,
                                      'train_green': None, 'outcome': None, 'pnl': None})
            continue
        v = max(ok, key=lambda k: scores[k])
        picks[v] += 1
        p, ti, si, cell_avg, green = pick_strategy(stats[v])
        c = int(Rs[v]['code'][p, i, ti, si])
        pnl = None
        if c == NOT_TRADABLE:
            outcome = 'NOT_TRADABLE'
        else:
            outcome = OUTCOMES[c]
            if c != C_OPEN:
                pnl = float(Rs[v]['pnl'][p, i, ti, si])
                total += pnl; trades += 1; wins += pnl > 0
        if collect:
            rows.append({**base, 'variant': variants[v][1], 'pair': PAIRS[p], 'tp': TP_VALUES[ti],
                         'sl': SL_VALUES[si], 'train_green': green, 'outcome': outcome, 'pnl': pnl})
    return {'total_pnl': total, 'trades': trades, 'win_rate': (wins / trades * 100) if trades else 0.0,
            'avg_pnl': (total / trades) if trades else 0.0, 'picks': picks, 'rows': rows}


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


def save_scan_report(scan, best_rows, folder, family_label, variants, best_w):
    from openpyxl.chart import BarChart, Reference
    wb = Workbook()
    ws = wb.active
    ws.title = 'Window Scan'
    ws.append(['Window Size', 'Total PnL', 'Trades', 'Win Rate %', 'Avg PnL per Trade',
               f'Chosen: {variants[0][1]}', f'Chosen: {variants[1][1]}'])
    for r in scan:
        ws.append([r['window'], r['total_pnl'], r['trades'], r['win_rate'], r['avg_pnl'], r['picks'][0], r['picks'][1]])
    ch = BarChart()
    ch.type = 'col'
    ch.title = f'Total walk-forward PnL by window size ({family_label})'
    ch.x_axis.title = 'Window size (events)'
    ch.y_axis.title = 'Total PnL ($)'
    ch.add_data(Reference(ws, min_col=2, min_row=1, max_row=len(scan) + 1), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=len(scan) + 1))
    ch.legend = None
    ch.width, ch.height = 34, 14
    ws.add_chart(ch, 'I2')

    ws2 = wb.create_sheet(f'Best Window {best_w} Steps')
    ws2.append(['Step', 'Test Event #', 'Test Date', 'Chosen Variant', 'Pair', 'TP', 'SL',
                'Train Green %', 'Outcome', 'Test PnL', 'Cumulative PnL'])
    cum = 0.0
    for r in best_rows:
        if r['pnl'] is not None: cum += r['pnl']
        ws2.append([r['step'], r['test_event_num'], r['test_date'], r['variant'], r['pair'], r['tp'], r['sl'],
                    r['train_green'], r['outcome'], r['pnl'], cum if r['pnl'] is not None else None])
    for sh in wb.worksheets:
        sh.freeze_panes = 'A2'
        for cell in sh[1]:
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = PatternFill('solid', fgColor='1F4E78')
            cell.alignment = Alignment(horizontal='center', wrap_text=True)
        for i in range(1, sh.max_column + 1):
            sh.column_dimensions[get_column_letter(i)].width = 16
    out = os.path.join(folder, f'fx_twomode_scan_{family_label.replace(" ", "_").lower()}_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
    wb.save(out)
    return out


def plot_scan(scan, folder, family_label, best_w):
    try:
        import matplotlib
        import matplotlib.pyplot as plt
    except ImportError:
        print('matplotlib not installed -> chart only in Excel (pip install matplotlib for PNG).')
        return None
    xs = [r['window'] for r in scan]
    ys = [r['total_pnl'] for r in scan]
    colors = ['#1b9e4b' if w == best_w else ('#2f6db5' if y >= 0 else '#c0392b') for w, y in zip(xs, ys)]
    fig, ax = plt.subplots(figsize=(16, 6))
    ax.bar(xs, ys, color=colors)
    ax.axhline(0, color='black', lw=0.8)
    ax.set_xlabel('Window size (events)')
    ax.set_ylabel('Total walk-forward PnL ($)')
    ax.set_title(f'{family_label}: walk-forward PnL by window size - best: {best_w}')
    ax.set_xticks(xs[::max(1, len(xs) // 25)])
    fig.tight_layout()
    png = os.path.join(folder, f'fx_twomode_scan_{family_label.replace(" ", "_").lower()}_{datetime.now().strftime("%Y%m%d_%H%M%S")}.png')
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
        entry_clock = time(hour=int(input('Entry hour in US/Eastern (e.g., 9 or 14): ').strip()), minute=0)

        print('\nSelect mode:')
        print('1) SURPRISE      (each step picks NORMAL or INVERSE from the train window)')
        print('2) CANDLE COLOR  (each step picks CANDLE COLOR or CANDLE COLOR FADE from the train window)')
        fam = FAMILIES['candle' if input('Enter mode (1 or 2): ').strip() == '2' else 'surprise']
        variants = fam['variants']
        print(f'Selected: {fam["label"]}')

        paste_data = get_paste()
        events = parse_events(paste_data, limit=999999, require_surprise=fam['require_surprise'])
        if len(events) < 2:
            raise ValueError('Not enough events.')
        print(f'✅ Parsed {len(events)} events')

        Rs = []
        for key, name in variants:
            print(f'▶ {name}')
            R = preprocess_all_events(market, events, entry_clock, key)
            R['pnl_c'] = np.where(R['closed'], R['pnl'], 0.0)
            Rs.append(R)

        top = min(max_w, len(events) - 1)
        if top < max_w:
            print(f'⚠️ Only {len(events)} events -> scanning 1..{top}')
        scan = []
        for w in range(1, top + 1):
            s = walk_forward_two(Rs, variants, events, w)
            scan.append({'window': w, **{k: s[k] for k in ('total_pnl', 'trades', 'win_rate', 'avg_pnl', 'picks')}})
            print(f'Window {w:>3}: PnL ${s["total_pnl"]:>9.2f} | trades {s["trades"]:>4} | win {s["win_rate"]:.1f}% '
                  f'| chose {variants[0][1]} {s["picks"][0]} / {variants[1][1]} {s["picks"][1]}')

        best = max(scan, key=lambda r: r['total_pnl'])
        best_rows = walk_forward_two(Rs, variants, events, best['window'], collect=True)['rows']
        print('\n' + '=' * 70)
        print(f'🏆 Best window: {best["window"]}  PnL ${best["total_pnl"]:.2f}  trades {best["trades"]}  win {best["win_rate"]:.1f}%')
        print('Top 5:', ', '.join(f'{r["window"]} (${r["total_pnl"]:.0f})' for r in sorted(scan, key=lambda r: r['total_pnl'], reverse=True)[:5]))
        out = save_scan_report(scan, best_rows, folder, fam['label'], variants, best['window'])
        print(f'Excel: {out}')
        png = plot_scan(scan, folder, fam['label'], best['window'])
        if png: print(f'Chart: {png}')
        print('=' * 70)

    except Exception as exc:
        print('Error:', exc, file=sys.stderr)
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == '__main__':
    main()
