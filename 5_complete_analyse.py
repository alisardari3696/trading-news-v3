#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""FX hourly news backtest - WALK FORWARD WINDOW SCAN, INSTANT entry vs LIMIT-ORDER entry (offset grid).

Same engine as 3_walkforward_scan_separate_modes.py (same pair / TP / SL / window rules), plus an execution layer:

  INSTANT      : market entry at the open of the entry-hour candle (offset 0, the old behaviour)
  LIMIT $X     : at the entry hour a limit order is placed X dollars (per 1000 units, same scale as TP/SL) away from the
                 entry-candle open: BUY LIMIT below, SELL LIMIT above. If price never reaches it before the Friday
                 cutoff (or the optional expiry) the trade is MISSED (no PnL, no commission).
  AUTO offset  : the offset is one more thing the walk-forward selects (same rule as the pair: highest train green %).

Each execution mode gets its own window scan 1..N, its own best window and its own NEXT TRADE, so you can see
whether the limit order beats instant execution, how many trades were missed and what the missed trades would have made.
"""
from __future__ import annotations
import csv, os, re, sys
from datetime import datetime, date, time, timezone, timedelta
from zoneinfo import ZoneInfo
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import numpy as np

PAIRS = ['AUDUSD','EURUSD','GBPUSD','NZDUSD','USDCAD','USDCHF','USDJPY']
TP_VALUES = list(range(1,11))
SL_VALUES = list(range(1,11))
LOT_UNITS = 1000
COMMISSION_USD = 0.05

# True  -> instant entries also check the entry candle for an SL hit (same rule limit fills use) = fair comparison.
# False -> exactly the old behaviour (the entry candle's range is ignored after the open); numbers match the old script.
INSTANT_CHECKS_ENTRY_BAR = True

TP_ARR = np.array(TP_VALUES)
SL_ARR = np.array(SL_VALUES)
NT, NS = len(TP_VALUES), len(SL_VALUES)
OUTCOMES = ['SL', 'TP', 'WEEKEND_CLOSE', 'WEEKEND_CLOSE_FALLBACK', 'OPEN']
C_SL, C_TP, C_WC, C_WCF, C_OPEN = range(5)
NOT_TRADABLE = -1
NOT_FILLED = -2          # limit order never filled -> trade missed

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


_NUM_RE = re.compile(r'([-+]?)\s*(\d[\d,]*(?:\.\d+)?|\.\d+)\s*([KMBTkmbt])?(?![A-Za-z])')
_SCALE = {'K': 1e3, 'M': 1e6, 'B': 1e9, 'T': 1e12}


def parse_num(s):
    """Reads the number of a ForexFactory cell and ignores the decoration.
    Handles 1.2K, -3.4M, 0.5B, 2T, 3.5%, <0.1%, >1.5, 1,234.5, $1.2M, (0.5), 2.5|1.9 (first value is used),
    unicode minus. K/M/B/T are converted to real magnitudes so Actual and Forecast stay comparable.
    Returns None if the cell is empty or holds no number (e.g. 'Tentative', '-')."""
    if s is None:
        return None
    t = str(s).strip().replace('\u2212', '-').replace('\u2013', '-').replace('\u2014', '-').replace('\xa0', ' ')
    if not t:
        return None
    t = t.split('|')[0].strip()
    m = _NUM_RE.search(t)
    if not m:
        return None
    val = float(m.group(2).replace(',', ''))
    if m.group(3):
        val *= _SCALE[m.group(3).upper()]
    if m.group(1) == '-' or (t.startswith('(') and t.endswith(')')):
        val = -val
    return val


_DATE_FORMATS = ('%b %d, %Y', '%B %d, %Y', '%Y-%m-%d')


def _parse_date(txt):
    for fmt in _DATE_FORMATS:
        try:
            return datetime.strptime(txt.strip(), fmt).date()
        except Exception:
            pass
    return None


def parse_events(text, limit, require_surprise=True):
    rows = list(csv.reader(text.splitlines(), delimiter='\t'))
    if not rows: return []
    headers = [x.strip().lower() for x in rows[0]]
    if not all(k in headers for k in ('history', 'actual', 'forecast')):
        rows = [line.split() for line in text.splitlines() if line.strip()]
        headers = [x.strip().lower() for x in rows[0]]
    try: hi, ai, fi = (headers.index(k) for k in ('history', 'actual', 'forecast'))
    except ValueError: raise ValueError('History, Actual, and Forecast headers are required.')
    parsed = []
    not_released, unreadable = 0, []
    for n, row in enumerate(rows[1:], 2):
        if len(row) <= hi: continue
        d = _parse_date(row[hi])
        if d is None: continue

        # Candle modes only need the date
        if not require_surprise:
            parsed.append({'date': d, 'actual': 0, 'forecast': 0, 'surprise': 0})
            continue

        # Surprise modes need Actual vs Forecast
        raw_a = row[ai].strip() if len(row) > ai else ''
        raw_f = row[fi].strip() if len(row) > fi else ''
        a, f = parse_num(raw_a), parse_num(raw_f)
        if a is None:
            if raw_a: unreadable.append(f'{d} Actual="{raw_a}"')
            else: not_released += 1                  # upcoming news: nothing to trade yet
            continue
        if f is None:
            if raw_f: unreadable.append(f'{d} Forecast="{raw_f}"')
            f = a                                    # no forecast -> zero surprise (event is dropped)
        surprise = a - f
        if abs(surprise) <= 1e-9 * max(1.0, abs(a), abs(f)):
            surprise = 0.0                           # kill float noise (1.1K vs 1100)
        if surprise != 0:
            parsed.append({'date': d, 'actual': a, 'forecast': f, 'surprise': surprise})
    if require_surprise and (not_released or unreadable):
        msg = []
        if not_released: msg.append(f'{not_released} row(s) without Actual (not released yet) ignored')
        if unreadable: msg.append(f'{len(unreadable)} unreadable value(s) ignored, e.g. ' + '; '.join(unreadable[:3]))
        print('⚠️ ' + ' | '.join(msg))
    parsed.sort(key=lambda e: e['date'])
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


# ----------------------------------------------------------------------------------------------------------------------
# EXECUTION LAYER (new): limit-order fill + TP/SL grid from the fill
# ----------------------------------------------------------------------------------------------------------------------
def dollar_to_price_move(pair, ref, side, usd):
    """Adverse price move that costs `usd` dollars on LOT_UNITS units for a position of direction `side` opened at `ref`
    (same conversion the old script used for the SL distance)."""
    if pair.endswith('USD'):
        return usd / LOT_UNITS
    if side == 1:
        return usd * ref / (LOT_UNITS + usd)
    return usd * ref / (LOT_UNITS - usd)


def find_fill(pair, m, idx, end, side, offset_usd, expiry_bars):
    """Returns (fill_bar_index, fill_price) or None if the limit order is never filled.
    The order is placed at the OPEN of the entry candle (idx) at ref -/+ offset (BUY below, SELL above), and lives
    until the cutoff (bar `end`) or `expiry_bars` candles, whichever is first. The entry candle itself counts.
    BUY fills when low <= L, SELL when high >= L; if a candle opens already beyond L it fills at that open (gap)."""
    o_ = m['o']
    ref = o_[idx]
    if offset_usd <= 0:
        return idx, ref
    L = ref - side * dollar_to_price_move(pair, ref, side, offset_usd)
    last = end if expiry_bars is None else min(end, idx + expiry_bars)
    if last <= idx:
        return None
    hit = (m['l'][idx:last] <= L) if side == 1 else (m['h'][idx:last] >= L)
    if not hit.any():
        return None
    j = idx + int(hit.argmax())
    F = min(L, o_[j]) if side == 1 else max(L, o_[j])
    return j, float(F)


def position_cutoff_utc(fill_ts, order_cutoff):
    """A Friday fill stays open until the following Friday unless TP/SL hits."""
    fill_date = datetime.fromtimestamp(int(fill_ts) * 60, tz=EASTERN).date()
    if fill_date.weekday() != WEEKEND_CUTOFF_WEEKDAY:
        return order_cutoff
    next_cutoff = weekly_cutoff_local(fill_date + timedelta(weeks=1))
    return int(next_cutoff.timestamp()) // 60


def simulate_grid(pair, m, j, F, side, cutoff, check_fill_bar):
    """Simulate the whole TP x SL grid for one trade that is OPEN from candle j at price F.
    Returns (net_pnl[NT,NS], outcome_code[NT,NS]). Rules identical to the old simulate_event (SL first when both are hit
    in the same candle), except TP/SL are measured from the real fill price F.
    check_fill_bar: the candle where the position opened can also stop it out (SL only; TP is not credited inside the
    fill candle because the intra-candle order of the high and the fill is unknown)."""
    ts, o_, h_, l_, c_ = m['ts'], m['o'], m['h'], m['l'], m['c']
    entry = F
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
    nb = end - j - 1                                       # bars after the fill candle, before cutoff

    if end < len(ts) and ts[end] == cutoff:
        fcode, fexit = C_WC, o_[end]
    else:
        fcode = C_WCF if (ts[end - 1] + 60 >= cutoff or ts[-1] >= cutoff) else C_OPEN
        fexit = c_[end - 1]

    code = np.full((NT, NS), fcode, dtype=np.int8)
    exitp = np.full((NT, NS), fexit, dtype=float)
    held = np.full((NT, NS), float(max(nb, 0)))

    if nb > 0:
        sl_ = slice(j + 1, end)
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

    if check_fill_bar:
        fb = (l_[j] <= stp) if side == 1 else (h_[j] >= stp)       # shape (1, NS)
        fb = np.broadcast_to(fb, (NT, NS))
        if fb.any():
            code = np.where(fb, C_SL, code).astype(np.int8)
            exitp = np.where(fb, np.broadcast_to(stp, (NT, NS)), exitp)
            held = np.where(fb, 0.0, held)

    delta = side * (exitp - entry)
    gross = LOT_UNITS * delta if usd_quote else LOT_UNITS * delta / exitp
    swap_points = MAJOR_BROKER_SWAP_POINTS[pair]['long' if side == 1 else 'short']
    net = gross - COMMISSION_USD - swap_points * 0.01 * (held / 24.0)
    return net, code


def finish_R(pnl, code):
    """Adds the closed mask and prefix sums over events (window totals = one subtraction)."""
    P = pnl.shape[0]
    closed = (code >= 0) & (code != C_OPEN)
    pnl_c = np.where(closed, pnl, 0.0)
    cs_pnl = np.concatenate([np.zeros((P, 1, NT, NS)), np.cumsum(pnl_c, axis=1)], axis=1)
    cs_cnt = np.concatenate([np.zeros((P, 1, NT, NS), dtype=np.int32), np.cumsum(closed, axis=1, dtype=np.int32)], axis=1)
    return dict(pnl=pnl, code=code, closed=closed, cs_pnl=cs_pnl, cs_cnt=cs_cnt, pick_cache={})


def preprocess_all_events(market, events, entry_clock, strategy_mode, offsets, expiry_bars):
    """Returns {offset: R}; R holds pnl[P,E,NT,NS] and code[P,E,NT,NS] (-1 not tradable, -2 limit never filled)."""
    print(f'🔄 Pre-processing {len(events)} events x {len(offsets)} execution modes for all pairs...')
    sched = event_schedule(events, entry_clock)
    E, P = len(events), len(PAIRS)
    pnl = {off: np.zeros((P, E, NT, NS)) for off in offsets}
    code = {off: np.full((P, E, NT, NS), NOT_TRADABLE, dtype=np.int8) for off in offsets}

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

            end = int(np.searchsorted(ts, cutoff, 'left'))
            for off in offsets:
                fill = find_fill(pair, m, idx, end, side, off, expiry_bars)
                if fill is None:
                    code[off][p, e] = NOT_FILLED
                    continue
                j, F = fill
                chk = INSTANT_CHECKS_ENTRY_BAR if off == 0 else True
                exit_cutoff = position_cutoff_utc(ts[j], cutoff)
                pnl[off][p, e], code[off][p, e] = simulate_grid(pair, m, j, F, side, exit_cutoff, chk)

    print('✅ Pre-processing complete!')
    return {off: finish_R(pnl[off], code[off]) for off in offsets}


FAMILIES = {
    'surprise': {'label': 'SURPRISE', 'require_surprise': True,
                 'variants': [('normal', 'NORMAL'), ('inverse', 'INVERSE')]},
    'candle':   {'label': 'CANDLE COLOR', 'require_surprise': False,
                 'variants': [('candle_color', 'CANDLE COLOR'), ('candle_color_fade', 'CANDLE COLOR FADE')]},
}


# ----------------------------------------------------------------------------------------------------------------------
# SELECTION (same rules as before) + walk-forward
# ----------------------------------------------------------------------------------------------------------------------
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
    """Per pair stats on events [a, b): green % (cells with avg PnL > 0 out of NT*NS), total, grid.
    Only FILLED and closed trades count (missed limit orders are not in the averages)."""
    out = []
    for p in range(len(PAIRS)):
        cnt = R['cs_cnt'][p, b] - R['cs_cnt'][p, a]
        valid = cnt > 0
        if not valid.any():
            out.append(None)
            continue
        sums = np.round(R['cs_pnl'][p, b] - R['cs_pnl'][p, a], 9)
        grid = np.zeros((NT, NS))
        grid[valid] = sums[valid] / cnt[valid]
        out.append({'green': float((grid > 0).sum()) / (NT * NS) * 100.0, 'total': float(grid.sum()), 'grid': grid})
    return out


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


def choose(Rs, offs, a, b):
    """Picks (offset, pair, TP, SL) on events [a, b). With one offset this is exactly the old pick. With several
    (AUTO) the offset is chosen like the pair: highest train green % (tie -> higher cell avg; still tied -> the
    smaller offset, so instant wins ties). Returns None if nothing is tradable."""
    best = None
    for off in offs:
        R = Rs[off]
        ck = (a, b)
        if ck in R['pick_cache']:
            res = R['pick_cache'][ck]
        else:
            stats = analyze_window(R, a, b)
            res = None if all(s is None for s in stats) else pick_strategy(stats)
            R['pick_cache'][ck] = res
        if res is None: continue
        p, ti, si, cell_avg, green = res
        key = (green, cell_avg)
        if best is None or key > best[0]:
            best = (key, off, p, ti, si, green)
    return best


def walk_forward_one(Rs, events, w, offs, collect=False):
    """Walk-forward for ONE variant and ONE execution mode: train on events [i-w, i), trade event i."""
    E = len(events)
    total, trades, wins, missed, missed_inst = 0.0, 0, 0, 0, 0.0
    rows = []
    R0 = Rs[0.0]
    for i in range(w, E):
        ch = choose(Rs, offs, i - w, i)
        base = {'step': i - w + 1, 'test_event_num': i + 1, 'test_date': events[i]['date']}
        if ch is None:
            if collect: rows.append({**base, 'offset': None, 'pair': None, 'tp': None, 'sl': None,
                                      'train_green': None, 'outcome': None, 'pnl': None, 'instant_pnl': None})
            continue
        _, off, p, ti, si, green = ch
        R = Rs[off]
        c = int(R['code'][p, i, ti, si])
        pnl, inst_pnl = None, None
        if c == NOT_TRADABLE:
            outcome = 'NOT_TRADABLE'
        elif c == NOT_FILLED:
            outcome = 'NOT_FILLED'
            missed += 1
            if R0['closed'][p, i, ti, si]:
                inst_pnl = float(R0['pnl'][p, i, ti, si])
                missed_inst += inst_pnl
        else:
            outcome = OUTCOMES[c]
            if c != C_OPEN:
                pnl = float(R['pnl'][p, i, ti, si])
                total += pnl; trades += 1; wins += pnl > 0
        if collect:
            rows.append({**base, 'offset': off, 'pair': PAIRS[p], 'tp': TP_VALUES[ti], 'sl': SL_VALUES[si],
                         'train_green': green, 'outcome': outcome, 'pnl': pnl, 'instant_pnl': inst_pnl})
    return {'total_pnl': total, 'trades': trades, 'missed': missed, 'missed_inst_pnl': missed_inst,
            'win_rate': (wins / trades * 100) if trades else 0.0,
            'avg_pnl': (total / trades) if trades else 0.0, 'rows': rows}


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


SHORT = {'normal': 'NORMAL', 'inverse': 'INVERSE', 'candle_color': 'COLOR', 'candle_color_fade': 'FADE'}


def order_text(side_word, pair, off, entry_hour):
    if off == 0:
        return f'{side_word} {pair} at MARKET @ {entry_hour:02d}:00 ET'
    sign = '-' if side_word == 'BUY' else '+'
    return f'{side_word} LIMIT {pair} @ open of the {entry_hour:02d}:00 ET candle {sign} ${off:g} per {LOT_UNITS} units'


def next_trade(Rs, key, events, w, entry_hour, offs):
    """Trade for the NEXT news: train on the last w events -> (offset), pair -> TP/SL."""
    E = len(events)
    a = E - w
    ch = choose(Rs, offs, a, E)
    if ch is None:
        return None
    _, off, p, ti, si, green = ch
    pair = PAIRS[p]
    usd_quote = pair.endswith('USD')
    buy, sell = order_text('BUY', pair, off, entry_hour), order_text('SELL', pair, off, entry_hour)
    if key in ('normal', 'inverse'):
        pos_side = (-1 if usd_quote else 1) if key == 'normal' else (1 if usd_quote else -1)   # side if Actual > Forecast
        rules = [('Actual > Forecast', buy if pos_side == 1 else sell),
                 ('Actual < Forecast', sell if pos_side == 1 else buy)]
    else:
        green_side = 1 if key == 'candle_color' else -1
        rules = [(f'last closed 1H candle before {entry_hour:02d}:00 ET is GREEN', buy if green_side == 1 else sell),
                 (f'last closed 1H candle before {entry_hour:02d}:00 ET is RED', sell if green_side == 1 else buy)]
    return {'window': w, 'offset': off, 'pair': pair, 'tp': TP_VALUES[ti], 'sl': SL_VALUES[si], 'train_green': green,
            'train_from': events[a]['date'], 'train_to': events[E - 1]['date'], 'rules': rules}


def print_next_trade(var, mode, entry_hour, expiry_bars, tag=''):
    nt, best = mode['next_top'][0], mode['best']
    print('\n' + '=' * 70)
    z = mode['zone']
    ztxt = f', zone {z["zone"][0]}-{z["zone"][1]} avg ${z["avg"]:.2f}' if z else ', no stable zone'
    print(f'🎯 NEXT TRADE - {var["label"]} / {mode["mlabel"]}{tag} (best window {best["window"]}{ztxt}, PnL ${best["total_pnl"]:.2f})')
    if nt is None:
        print('   No valid strategy in the latest window.')
        return
    print(f'   Trained on last {nt["window"]} events: {nt["train_from"]} -> {nt["train_to"]}')
    off_txt = 'INSTANT' if nt['offset'] == 0 else f'LIMIT offset ${nt["offset"]:g}'
    print(f'   ✅ Execution: {off_txt}   Pair: {nt["pair"]}   TP: +${nt["tp"]}   SL: -${nt["sl"]}  (per {LOT_UNITS} units)   train green {nt["train_green"]:.1f}%')
    if nt['offset'] == 0:
        print(f'   Entry: {entry_hour:02d}:00 US/Eastern on the news day at market')
    else:
        exp = 'Friday 15:00 ET' if expiry_bars is None else f'{expiry_bars} candle(s) after {entry_hour:02d}:00 ET (or Friday 15:00 ET)'
        print(f'   Limit placed at {entry_hour:02d}:00 US/Eastern, cancelled at {exp} if not filled. TP/SL are measured from the FILL price.')
        print(f'   Distance: USD-quote pair = ${nt["offset"]:g}/{LOT_UNITS} = {nt["offset"] / LOT_UNITS:.4f} in price; USD-base pair ~ ${nt["offset"]:g} x price / {LOT_UNITS}')
    print('   If TP/SL is not hit: auto-close Friday 15:00 ET; Friday fills close the following Friday.')
    for cond, act in nt['rules']:
        print(f'   • If {cond}  ->  {act}')


# ----------------------------------------------------------------------------------------------------------------------
# SCAN + COMPARISON
# ----------------------------------------------------------------------------------------------------------------------
def pick_best_window(scan):
    """Best window = highest bar inside the best ZONE of 3 consecutive window sizes.
    Zone score = average PnL of its 3 bars; all 3 bars must be positive.
    Returns (best_row, zone_info_or_None, ranked_info). ranked_info[0] is the chosen window; the next entries are
    the top bars of the next best zones (distinct windows). If no all-positive zone exists it falls back to the
    highest single bar (zone_info None)."""
    cands = []
    for i in range(len(scan) - 2):
        tri = scan[i:i + 3]
        if all(r['total_pnl'] > 0 for r in tri):
            top = max(tri, key=lambda r: r['total_pnl'])
            cands.append({'window': top['window'], 'zone': (tri[0]['window'], tri[2]['window']),
                          'avg': sum(r['total_pnl'] for r in tri) / 3, 'total_pnl': top['total_pnl']})
    cands.sort(key=lambda c: -c['avg'])
    seen, info = set(), []
    for c in cands:
        if c['window'] not in seen:
            seen.add(c['window'])
            info.append(c)
    if info:
        return next(r for r in scan if r['window'] == info[0]['window']), info[0], info
    ranked = sorted(scan, key=lambda r: r['total_pnl'], reverse=True)
    info = [{'window': r['window'], 'zone': None, 'avg': None, 'total_pnl': r['total_pnl']} for r in ranked[:5]]
    return ranked[0], None, info


def mode_list(offsets):
    modes = [(off, [off], 'INSTANT' if off == 0 else f'LIMIT ${off:g}') for off in offsets]
    if len(offsets) > 1:
        modes.append(('AUTO', list(offsets), 'AUTO offset'))
    return modes


def summarize(var):
    """One row per execution mode: own best window, trades, missed, and robust comparisons against INSTANT."""
    inst = var['modes'][0]
    inst_by_w = {r['window']: r['total_pnl'] for r in inst['scan']}
    inst_mean = float(np.mean([r['total_pnl'] for r in inst['scan']]))
    rows = []
    for m in var['modes']:
        scan, b = m['scan'], m['best']
        mean_all = float(np.mean([r['total_pnl'] for r in scan]))
        beat = None if m is inst else float(np.mean([r['total_pnl'] > inst_by_w[r['window']] for r in scan])) * 100
        sig = b['trades'] + b['missed']
        rows.append({'mode': m['mlabel'], 'window': b['window'], 'pnl': b['total_pnl'], 'trades': b['trades'],
                     'missed': b['missed'], 'fill_rate': (b['trades'] / sig * 100) if sig else None,
                     'win_rate': b['win_rate'], 'avg_pnl': b['avg_pnl'], 'missed_inst': b['missed_inst_pnl'],
                     'mean_all': mean_all, 'beat_pct': beat,
                     'd_best': b['total_pnl'] - inst['best']['total_pnl'], 'd_mean': mean_all - inst_mean})
    return rows


def print_summary(var):
    rows = summarize(var)
    print('\n' + '-' * 118)
    print(f'📊 {var["label"]}: INSTANT vs LIMIT (each mode uses its own best window)')
    print(f'{"mode":<13}{"win":>4}{"PnL $":>10}{"trades":>7}{"missed":>7}{"fill%":>7}{"win%":>6}{"avg $":>8}'
          f'{"missed@inst $":>14}{"mean PnL all w":>15}{"beats inst %w":>14}{"Δbest $":>9}{"Δmean $":>9}')
    for r in rows:
        fr = f'{r["fill_rate"]:.0f}' if r['fill_rate'] is not None else '-'
        bt = f'{r["beat_pct"]:.0f}' if r['beat_pct'] is not None else '-'
        print(f'{r["mode"]:<13}{r["window"]:>4}{r["pnl"]:>10.1f}{r["trades"]:>7}{r["missed"]:>7}{fr:>7}{r["win_rate"]:>6.1f}'
              f'{r["avg_pnl"]:>8.3f}{r["missed_inst"]:>14.1f}{r["mean_all"]:>15.1f}{bt:>14}{r["d_best"]:>9.1f}{r["d_mean"]:>9.1f}')
    fixed = [r for r in rows if r['mode'] != 'AUTO offset']
    by_mean = max(fixed, key=lambda r: r['mean_all'])
    by_peak = max(fixed, key=lambda r: r['pnl'])
    print(f'   Most robust (highest mean PnL over all windows): {by_mean["mode"]}   |   highest single-best-window PnL: {by_peak["mode"]}')
    if by_mean['mode'] == 'INSTANT':
        print('   → INSTANT execution is at least as good as every limit offset across windows.')
    else:
        print(f'   → {by_mean["mode"]} beats INSTANT by ${by_mean["d_mean"]:.1f} on average across windows '
              f'(better in {by_mean["beat_pct"]:.0f}% of windows).')
    print('   "missed@inst $" = what the missed trades would have made with instant execution (negative = the limit order dodged losers).')
    return by_mean


def run_family(fam_key, market, paste_data, entry_clock, max_w, offsets, expiry_bars):
    """Runs every variant of the family separately, every execution mode separately. One result dict per variant."""
    fam = FAMILIES[fam_key]
    events = parse_events(paste_data, limit=999999, require_surprise=fam['require_surprise'])
    if len(events) < 2:
        raise ValueError(f'{fam["label"]}: not enough events.')
    print('\n' + '#' * 70 + f'\n### {fam["label"]}: {len(events)} events\n' + '#' * 70)
    modes_def = mode_list(offsets)
    out = []
    for key, label in fam['variants']:
        print(f'\n▶ {label}')
        Rs = preprocess_all_events(market, events, entry_clock, key, offsets, expiry_bars)
        top = min(max_w, len(events) - 1)
        if top < max_w:
            print(f'⚠️ Only {len(events)} events -> scanning 1..{top}')
        modes = []
        for mkey, offs, mlabel in modes_def:
            scan = []
            for w in range(1, top + 1):
                s = walk_forward_one(Rs, events, w, offs)
                scan.append({'window': w, **{k: s[k] for k in ('total_pnl', 'trades', 'missed', 'missed_inst_pnl', 'win_rate', 'avg_pnl')}})
            best, zone, rank_info = pick_best_window(scan)
            best_rows = walk_forward_one(Rs, events, best['window'], offs, collect=True)['rows']
            next_top = [next_trade(Rs, key, events, ri['window'], entry_clock.hour, offs) for ri in rank_info[:5]]
            zt = f'zone {zone["zone"][0]}-{zone["zone"][1]}' if zone else 'no stable zone'
            print(f'  [{label} | {mlabel:<11}] best window {best["window"]:>3} ({zt})  PnL ${best["total_pnl"]:>9.2f} | '
                  f'trades {best["trades"]:>4} | missed {best["missed"]:>4} | win {best["win_rate"]:.1f}%')
            modes.append({'mkey': mkey, 'mlabel': mlabel, 'offs': offs, 'scan': scan, 'best': best, 'zone': zone,
                          'rank_info': rank_info, 'best_rows': best_rows, 'next_top': next_top})
        out.append({'key': key, 'label': label, 'modes': modes})
    return out


# ----------------------------------------------------------------------------------------------------------------------
# REPORTS
# ----------------------------------------------------------------------------------------------------------------------
def save_report(variants, folder, entry_hour, expiry_bars):
    from openpyxl.chart import LineChart, Reference
    wb = Workbook()
    sws = wb.active
    sws.title = 'Summary'
    sws.append(['Strategy', 'Execution', 'Best Window', 'Total PnL ($)', 'Trades filled', 'Missed (never filled)', 'Fill rate %',
                'Win rate %', 'Avg PnL / trade ($)', 'PnL of missed trades if INSTANT ($)', 'Mean PnL over all windows ($)',
                '% windows beating INSTANT', 'Δ best-window PnL vs INSTANT ($)', 'Δ mean PnL vs INSTANT ($)'])
    for var in variants:
        for r in summarize(var):
            sws.append([var['label'], r['mode'], r['window'], r['pnl'], r['trades'], r['missed'], r['fill_rate'], r['win_rate'],
                        r['avg_pnl'], r['missed_inst'], r['mean_all'], r['beat_pct'], r['d_best'], r['d_mean']])
        sws.append([])
    exp = 'until Friday 15:00 ET' if expiry_bars is None else f'{expiry_bars} candle(s)'
    sws.append([f'Offsets are $ per {LOT_UNITS} units (same scale as TP/SL). Limit placed at {entry_hour:02d}:00 ET open, lives {exp}. '
                f'TP/SL measured from the fill price. Fill candle: SL can trigger, TP is not credited. '
                f'INSTANT_CHECKS_ENTRY_BAR={INSTANT_CHECKS_ENTRY_BAR}. Each execution mode uses its own best window (3-window zone rule).'])

    nws = wb.create_sheet('Next Trade')
    nws.append(['Strategy', 'Execution', 'Rank', 'Window', 'Window Total PnL', 'Zone (3 windows)', 'Zone Avg PnL', 'Trained From',
                'Trained To', 'Chosen Offset ($)', 'Pair', 'TP ($)', 'SL ($)', 'Train Green %', 'Rule 1', 'Action 1', 'Rule 2', 'Action 2'])
    for var in variants:
        for m in var['modes']:
            for rank, nt in enumerate(m['next_top'][:3], 1):
                if nt is None: continue
                tot = next(r['total_pnl'] for r in m['scan'] if r['window'] == nt['window'])
                ri = m['rank_info'][rank - 1]
                zt = f'{ri["zone"][0]}-{ri["zone"][1]}' if ri['zone'] else 'n/a'
                nws.append([var['label'], m['mlabel'], rank, nt['window'], tot, zt, ri['avg'], nt['train_from'], nt['train_to'],
                            nt['offset'], nt['pair'], nt['tp'], nt['sl'], nt['train_green'],
                            nt['rules'][0][0], nt['rules'][0][1], nt['rules'][1][0], nt['rules'][1][1]])
    nws.append([])
    nws.append([f'Rank 1 = chosen window of that execution mode. TP/SL in USD per {LOT_UNITS} units; '
                'auto-close Friday 15:00 ET, or the following Friday for positions filled on Friday.'])

    for var in variants:
        short, modes = SHORT[var['key']], var['modes']
        nm = len(modes)
        ws = wb.create_sheet(f'{short} Scan')
        ws.append(['Window Size'] + [f'{m["mlabel"]} PnL' for m in modes] + [f'{m["mlabel"]} trades' for m in modes]
                  + [f'{m["mlabel"]} missed' for m in modes] + [f'{m["mlabel"]} missed@inst $' for m in modes])
        for k in range(len(modes[0]['scan'])):
            ws.append([modes[0]['scan'][k]['window']] + [m['scan'][k]['total_pnl'] for m in modes]
                      + [m['scan'][k]['trades'] for m in modes] + [m['scan'][k]['missed'] for m in modes]
                      + [m['scan'][k]['missed_inst_pnl'] for m in modes])
        n = len(modes[0]['scan'])
        ch = LineChart()
        ch.title = f'{var["label"]}: total walk-forward PnL by window size'
        ch.x_axis.title = 'Window size (events)'
        ch.y_axis.title = 'Total PnL ($)'
        ch.add_data(Reference(ws, min_col=2, max_col=1 + nm, min_row=1, max_row=n + 1), titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=n + 1))
        ch.width, ch.height = 34, 15
        ws.add_chart(ch, f'{get_column_letter(4 * nm + 3)}2')

        ws2 = wb.create_sheet(f'{short} Steps')
        ws2.append(['Execution', 'Window', 'Step', 'Test Event #', 'Test Date', 'Offset used ($)', 'Pair', 'TP', 'SL',
                    'Train Green %', 'Outcome', 'Test PnL', 'Cumulative PnL', 'PnL if INSTANT (missed trades only)'])
        for m in modes:
            cum = 0.0
            for r in m['best_rows']:
                if r['pnl'] is not None: cum += r['pnl']
                ws2.append([m['mlabel'], m['best']['window'], r['step'], r['test_event_num'], r['test_date'], r['offset'],
                            r['pair'], r['tp'], r['sl'], r['train_green'], r['outcome'], r['pnl'],
                            cum if r['pnl'] is not None else None, r['instant_pnl']])
    for sh in wb.worksheets:
        sh.freeze_panes = 'A2'
        for cell in sh[1]:
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = PatternFill('solid', fgColor='1F4E78')
            cell.alignment = Alignment(horizontal='center', wrap_text=True)
        for i in range(1, sh.max_column + 1):
            sh.column_dimensions[get_column_letter(i)].width = 18
    out = os.path.join(folder, f'fx_limit_scan_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
    wb.save(out)
    return out


def plot_variant(var, folder):
    """Top: walk-forward PnL by window for every execution mode. Bottom: mean PnL over all windows per mode."""
    try:
        import matplotlib.pyplot as plt
    except ImportError:
        print('matplotlib not installed -> charts only in Excel (pip install matplotlib for PNG).')
        return None
    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(16, 10), gridspec_kw={'height_ratios': [3, 2]})
    cmap = plt.get_cmap('viridis')
    nlim = max(1, len(var['modes']) - 2)
    for i, m in enumerate(var['modes']):
        xs = [r['window'] for r in m['scan']]
        ys = [r['total_pnl'] for r in m['scan']]
        if m['mkey'] == 0.0:
            ax1.plot(xs, ys, color='black', lw=2.6, label=m['mlabel'])
        elif m['mkey'] == 'AUTO':
            ax1.plot(xs, ys, color='#d62728', lw=1.8, ls='--', label=m['mlabel'])
        else:
            ax1.plot(xs, ys, color=cmap((i - 1) / nlim * 0.85), lw=1.5, label=m['mlabel'])
    ax1.axhline(0, color='grey', lw=0.8)
    ax1.set_xlabel('Window size (events)')
    ax1.set_ylabel('Total walk-forward PnL ($)')
    ax1.set_title(f'{var["label"]}: INSTANT vs LIMIT-order offsets')
    ax1.legend(ncol=len(var['modes']))
    rows = summarize(var)
    labels = [r['mode'] for r in rows]
    means = [r['mean_all'] for r in rows]
    colors = ['black' if r['mode'] == 'INSTANT' else ('#d62728' if r['mode'] == 'AUTO offset' else '#2f6db5') for r in rows]
    bars = ax2.bar(labels, means, color=colors)
    best_i = max(range(len(means)), key=lambda k: means[k]) if means else None
    span = (max(means + [0]) - min(means + [0])) or 1.0
    for k, (b, v) in enumerate(zip(bars, means)):
        ax2.annotate(f'${v:,.2f}', xy=(b.get_x() + b.get_width() / 2, v),
                     xytext=(0, 4 if v >= 0 else -4), textcoords='offset points',
                     ha='center', va='bottom' if v >= 0 else 'top',
                     fontsize=11, fontweight='bold' if k == best_i else 'normal')
    if best_i is not None:
        bars[best_i].set_edgecolor('gold'); bars[best_i].set_linewidth(3)
    ax2.margins(y=0.15)
    ax2.axhline(0, color='grey', lw=0.8)
    ax2.set_ylabel('Mean PnL over all windows ($)')
    ax2.set_title('Robust comparison: average over every window size')
    fig.tight_layout()
    png = os.path.join(folder, f'fx_limit_{SHORT[var["key"]].lower()}_{datetime.now().strftime("%Y%m%d_%H%M%S")}.png')
    fig.savefig(png, dpi=150)
    return png


def parse_mode_choice(raw):
    keys = []
    for tok in raw.replace(' ', '').split(','):
        k = {'1': 'surprise', '2': 'candle'}.get(tok)
        if k is None:
            raise ValueError(f'Invalid mode "{tok}". Use 1, 2 or 1,2.')
        if k not in keys: keys.append(k)
    if not keys:
        raise ValueError('Choose at least one mode.')
    return keys


# ===== Default settings (change manually here) =====
MAX_WINDOW = 200            # scans window sizes 1..N
LIMIT_OFFSETS = [1, 2, 3]   # $ per 1000 units
EXPIRY_HOURS = None         # None = until Friday cutoff, or an int (hours)
MODES = ['surprise', 'candle']   # which families to run: 'surprise', 'candle', or both


def parse_offsets(raw):
    """'1,2,3' -> [0.0, 1.0, 2.0, 3.0]. Offset 0 (INSTANT) is always included and always first."""
    vals = []
    for tok in raw.replace(' ', '').split(','):
        if not tok: continue
        v = float(tok)
        if v < 0 or v >= LOT_UNITS / 2:
            raise ValueError(f'Invalid offset {tok}.')
        if v > 0 and v not in vals: vals.append(v)
    if not vals: vals = [1.0, 2.0, 3.0]
    return [0.0] + sorted(vals)


def main():
    folder = os.path.dirname(os.path.abspath(__file__))
    try:
        market = read_market(folder)

        # ---- Defaults: edit here if you want to change them ----
        max_w = MAX_WINDOW
        entry_hour = int(input('Entry hour in US/Eastern (e.g., 9 or 14): ').strip())
        entry_clock = time(hour=entry_hour, minute=0)
        offsets = parse_offsets(','.join(str(o) for o in LIMIT_OFFSETS))
        expiry_bars = EXPIRY_HOURS
        if max_w < 1:
            raise ValueError('Max window must be at least 1.')
        if expiry_bars is not None and expiry_bars < 1:
            raise ValueError('Expiry must be at least 1 hour.')
        print(f'Settings: max window={max_w}, entry hour={entry_hour} ET, offsets={LIMIT_OFFSETS}, '
              f'expiry={"until Friday cutoff" if expiry_bars is None else str(expiry_bars) + "h"}')

        fam_keys = list(MODES)
        print('Selected: ' + ' + '.join(FAMILIES[k]['label'] for k in fam_keys))
        print('Execution modes: ' + ', '.join(m[2] for m in mode_list(offsets)))

        paste_data = get_paste()

        variants = []
        for k in fam_keys:
            variants += run_family(k, market, paste_data, entry_clock, max_w, offsets, expiry_bars)

        for var in variants:
            recommended = print_summary(var)
            inst = var['modes'][0]
            print_next_trade(var, inst, entry_hour, expiry_bars)
            rec = next(m for m in var['modes'] if m['mlabel'] == recommended['mode'])
            if rec is not inst:
                print_next_trade(var, rec, entry_hour, expiry_bars, tag='  [most robust limit]')
        print('=' * 70)

        out = save_report(variants, folder, entry_hour, expiry_bars)
        print(f'Excel: {out}')
        for var in variants:
            png = plot_variant(var, folder)
            if png: print(f'Chart: {png}')
        try:
            import matplotlib.pyplot as plt
            plt.show()
        except Exception:
            pass

    except Exception as exc:
        print('Error:', exc, file=sys.stderr)
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == '__main__':
    main()
