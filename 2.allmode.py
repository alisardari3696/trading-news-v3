#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""FX hourly news-surprise backtest (historical analysis only) - OPTIMIZED VERSION.

Usage: same as v2, but significantly faster.
"""
from __future__ import annotations
import csv, os, sys
from datetime import datetime, date, time, timezone, timedelta
from zoneinfo import ZoneInfo
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, numbers
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule
from multiprocessing import Pool
import numpy as np

PAIRS = ['AUDUSD','EURUSD','GBPUSD','NZDUSD','USDCAD','USDCHF','USDJPY']
TP_VALUES = list(range(1,16))
SL_VALUES = list(range(1,16))
LOT_UNITS = 1000
COMMISSION_USD = 0.05  # $0.05 per trade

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
    """Return this calendar week's Friday cutoff in America/New_York."""
    friday = event_date + timedelta(days=WEEKEND_CUTOFF_WEEKDAY - event_date.weekday())
    close_local = datetime.combine(friday, WEEKEND_CLOSE_LOCAL_TIME).replace(tzinfo=EASTERN)
    return close_local - timedelta(hours=WEEKEND_FLATTEN_HOURS_BEFORE)


def read_market(folder):
    market = {}
    for pair in PAIRS:
        path = os.path.join(folder, pair+'60.csv')
        if not os.path.isfile(path):
            raise FileNotFoundError(f'File not found: {path}')
        bars=[]
        with open(path, newline='', encoding='utf-8-sig') as f:
            for line_no,row in enumerate(csv.reader(f, delimiter='\t'),1):
                if not row or all(not x.strip() for x in row): continue
                if len(row)<6: raise ValueError(f'{path} line {line_no}: six columns required.')
                try:
                    ts=datetime.strptime(row[0].strip(), '%Y-%m-%d %H:%M').replace(tzinfo=timezone.utc)
                    o,h,l,c=map(float,row[1:5])
                except Exception as e: raise ValueError(f'{path} line {line_no}: invalid data ({e})')
                bars.append({'ts':ts,'open':o,'high':h,'low':l,'close':c})
        bars.sort(key=lambda b:b['ts'])
        market[pair]=bars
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
        
        # For Candle Color modes, we only need the date
        if not require_surprise:
            parsed.append({'date':d,'actual':0,'forecast':0,'surprise':0})
            continue
        
        # For NORMAL/INVERSE modes, we need actual surprise values
        if len(row)<=max(ai,fi): continue
        try:
            a = parse_num(row[ai])
            f = parse_num(row[fi])
            # Skip if actual is missing
            if a is None:
                continue
            # If forecast is missing, use actual as forecast (zero surprise)
            if f is None:
                f = a
        except Exception: continue
        surprise = a - f
        # Only include events with nonzero surprise
        if surprise != 0:
            parsed.append({'date':d,'actual':a,'forecast':f,'surprise':surprise})
    parsed.sort(key=lambda e:e['date'])
    return parsed[-limit:]


def barrier_prices(pair, entry, side, tp, sl):
    if pair.endswith('USD'):
        return (entry+side*tp/LOT_UNITS, entry-side*sl/LOT_UNITS)
    tp_move=tp*entry/(LOT_UNITS-tp) if side==1 else tp*entry/(LOT_UNITS+tp)
    sl_move=sl*entry/(LOT_UNITS+sl) if side==1 else sl*entry/(LOT_UNITS-sl)
    return (entry+side*tp_move, entry-side*sl_move)


def pnl_usd(pair, entry, exit_price, side, bars_held=0):
    """Calculate PnL in USD, including commission and swap costs.
    
    Args:
        pair: currency pair (e.g., 'EURUSD')
        entry: entry price
        exit_price: exit price
        side: 1 for long, -1 for short
        bars_held: number of hourly bars held (for swap calculation)
    """
    # Base PnL from price movement
    delta = side * (exit_price - entry)
    if pair.endswith('USD'):
        gross_pnl = LOT_UNITS * delta
    else:
        gross_pnl = LOT_UNITS * delta / exit_price
    
    # Subtract commission ($0.05 per trade)
    commission_cost = COMMISSION_USD
    
    # Calculate swap cost
    # Swap is typically charged per day; convert bars (hourly) to days
    days_held = bars_held / 24.0
    if pair in MAJOR_BROKER_SWAP_POINTS:
        direction = 'long' if side == 1 else 'short'
        swap_points = MAJOR_BROKER_SWAP_POINTS[pair][direction]
        # LOT_UNITS = 1000 = 0.01 standard lot
        # Swap points are for 1 standard lot (100,000 units)
        # So for 0.01 lot: swap_points * 0.01 * days_held = swap cost in USD
        swap_cost = swap_points * 0.01 * days_held
    else:
        swap_cost = 0.0
    
    # Net PnL = Gross PnL - Commission - Swap
    net_pnl = gross_pnl - commission_cost - swap_cost
    return net_pnl


def simulate_fast(pair, bars, idx, side, tp, sl, cutoff_local, cutoff_utc):
    """Optimized simulate: pre-compute barriers and scan once."""
    entry = bars[idx]['open']
    target, stop = barrier_prices(pair, entry, side, tp, sl)
    
    # Scan eligible bars only once
    for b_idx in range(idx+1, len(bars)):
        b = bars[b_idx]
        if b['ts'] >= cutoff_utc:
            break
        
        o, h, l = b['open'], b['high'], b['low']
        
        if side == 1:
            if o <= stop:
                return 'SL', o, b['ts']
            if o >= target:
                return 'TP', o, b['ts']
            hit_tp = h >= target
            hit_sl = l <= stop
        else:
            if o >= stop:
                return 'SL', o, b['ts']
            if o <= target:
                return 'TP', o, b['ts']
            hit_tp = l <= target
            hit_sl = h >= stop
        
        if hit_tp and hit_sl:
            return 'SL', stop, b['ts']
        if hit_sl:
            return 'SL', stop, b['ts']
        if hit_tp:
            return 'TP', target, b['ts']
    
    # Exact cutoff bar
    exact_idx = next((i for i, b in enumerate(bars[idx:], idx) if b['ts'] == cutoff_utc), None)
    if exact_idx is not None:
        return 'WEEKEND_CLOSE', bars[exact_idx]['open'], bars[exact_idx]['ts']
    
    # Last pre-cutoff bar
    last = None
    for i in range(idx, len(bars)):
        if bars[i]['ts'] >= cutoff_utc:
            break
        last = bars[i]
    
    if last:
        series_reaches_cutoff = (last['ts'] + timedelta(hours=1) >= cutoff_utc or
                                any(b['ts'] >= cutoff_utc for b in bars))
        if series_reaches_cutoff:
            return 'WEEKEND_CLOSE_FALLBACK', last['close'], last['ts'] + timedelta(hours=1)
        return 'OPEN', last['close'], last['ts'] + timedelta(hours=1)
    
    return 'OPEN', bars[idx]['close'], bars[idx]['ts'] + timedelta(hours=1)


def process_pair_events(pair_data):
    """Process all events for a single pair. Called in parallel."""
    pair, bars, events, entry_clock, strategy_mode = pair_data
    pair_trades = []
    pair_aggregate = defaultdict(list)
    
    # Create timestamp-to-index mapping once per pair
    ts_to_idx = {b['ts']: i for i, b in enumerate(bars)}
    
    for ev in events:
        cutoff_local = weekly_cutoff_local(ev['date'])
        local = datetime.combine(ev['date'], entry_clock).replace(tzinfo=EASTERN)
        
        if ev['date'].weekday() >= 5 or local >= cutoff_local:
            continue
        
        entry_utc = local.astimezone(timezone.utc)
        idx = ts_to_idx.get(entry_utc)
        
        if idx is None:
            continue
        
        cutoff_utc = cutoff_local.astimezone(timezone.utc)
        
        # Determine side based on strategy mode
        if strategy_mode == 'candle_color':
            # CANDLE COLOR mode: check previous candle color
            if idx > 0:
                prev_candle = bars[idx - 1]
                candle_color = 'GREEN' if prev_candle['close'] > prev_candle['open'] else 'RED'
                
                # Green candle → BUY pair, Red candle → SELL pair
                if pair.endswith('USD'):
                    # For XXXUSD: BUY pair = buy XXX/sell USD, SELL pair = sell XXX/buy USD
                    side = 1 if candle_color == 'GREEN' else -1
                else:
                    # For USDXXX: BUY pair = buy USD, SELL pair = sell USD
                    side = 1 if candle_color == 'GREEN' else -1
                
                usdview = f'{candle_color} candle'
            else:
                # Skip if no previous candle
                continue
                
        elif strategy_mode == 'candle_color_fade':
            # CANDLE COLOR FADE mode: counter previous candle color
            if idx > 0:
                prev_candle = bars[idx - 1]
                candle_color = 'GREEN' if prev_candle['close'] > prev_candle['open'] else 'RED'
                
                # Green candle → SELL pair, Red candle → BUY pair (opposite of candle_color)
                if pair.endswith('USD'):
                    # For XXXUSD: BUY pair = buy XXX/sell USD, SELL pair = sell XXX/buy USD
                    side = -1 if candle_color == 'GREEN' else 1
                else:
                    # For USDXXX: BUY pair = buy USD, SELL pair = sell USD
                    side = -1 if candle_color == 'GREEN' else 1
                
                usdview = f'{candle_color} candle (fade)'
            else:
                # Skip if no previous candle
                continue
                
        elif strategy_mode == 'inverse':
            # INVERSE: positive surprise → SELL USD, negative surprise → BUY USD
            side = (1 if ev['surprise']>0 else -1) if pair.endswith('USD') else (-1 if ev['surprise']>0 else 1)
            usdview = 'SELL USD' if ev['surprise']>0 else 'BUY USD'
        else:
            # NORMAL: positive surprise → BUY USD, negative surprise → SELL USD
            side = (-1 if ev['surprise']>0 else 1) if pair.endswith('USD') else (1 if ev['surprise']>0 else -1)
            usdview = 'BUY USD' if ev['surprise']>0 else 'SELL USD'
        
        entry_price = bars[idx]['open']
        
        # Pre-compute all TP/SL results for this entry
        for tp in TP_VALUES:
            for sl in SL_VALUES:
                outcome, exitp, exitts = simulate_fast(pair, bars, idx, side, tp, sl, cutoff_local, cutoff_utc)
                held = sum(1 for b_idx in range(idx+1, len(bars)) 
                          if bars[b_idx]['ts'] <= exitts and bars[b_idx]['ts'] < cutoff_utc)
                net = pnl_usd(pair, entry_price, exitp, side, bars_held=held)
                
                pair_trades.append({
                    'event_date': ev['date'].isoformat(),
                    'pair': pair,
                    'surprise': ev['surprise'],
                    'usdview': usdview,
                    'side': 'BUY' if side==1 else 'SELL',
                    'entry_utc': entry_utc.replace(tzinfo=None),
                    'entry_price': entry_price,
                    'tp': tp,
                    'sl': sl,
                    'outcome': outcome,
                    'exit_utc': exitts.replace(tzinfo=None),
                    'exit_price': exitp,
                    'net': net,
                    'held': held
                })
                
                pair_aggregate[(pair, tp, sl)].append((net, outcome, ev['date']))
    
    return pair_trades, pair_aggregate


def find_best_tp_sl(pair_pnl_dict):
    """Find best 3x3 block and best cell within that block.
    Returns (best_tp, best_sl, best_value, block_start_i, block_start_j)"""
    # Build 15x15 matrix
    matrix = [[0.0 for _ in range(15)] for _ in range(15)]
    for (tp, sl), pnl in pair_pnl_dict.items():
        tp_idx = tp - 1  # TP 1-15 → index 0-14
        sl_idx = sl - 1  # SL 1-15 → index 0-14
        matrix[sl_idx][tp_idx] = pnl
    
    # Find best 3x3 block
    best_block_sum = float('-inf')
    best_block_i = 0
    best_block_j = 0
    
    for i in range(0, 13):  # 0, 3, 6, 9, 12 (5 blocks vertically)
        for j in range(0, 13):  # 0, 3, 6, 9, 12 (5 blocks horizontally)
            block_sum = sum(matrix[i+di][j+dj] for di in range(3) for dj in range(3))
            if block_sum > best_block_sum:
                best_block_sum = block_sum
                best_block_i = i
                best_block_j = j
    
    # Find best cell within best block
    best_value = float('-inf')
    best_tp = 1
    best_sl = 1
    
    for di in range(3):
        for dj in range(3):
            value = matrix[best_block_i + di][best_block_j + dj]
            if value > best_value:
                best_value = value
                best_sl = best_block_i + di + 1  # Convert back to 1-15
                best_tp = best_block_j + dj + 1  # Convert back to 1-15
    
    return best_tp, best_sl, best_value, best_block_i, best_block_j


def build_report(market, events, entry_clock, folder, requested_n, strategy_mode='normal'):
    wb = Workbook()
    summary = wb.active
    summary.title = 'Summary'
    pair_stats = wb.create_sheet('Pair Statistics', 1)  # Insert as second sheet
    params = wb.create_sheet('Parameters')
    heatmaps = {}  # Store heatmap sheets for each pair
    
    aggregate = defaultdict(list)
    
    # Prepare data for parallel processing
    print("Processing events across pairs...")
    pair_data_list = [(pair, market[pair], events, entry_clock, strategy_mode) for pair in PAIRS]
    
    # Use multiprocessing to process pairs in parallel
    with Pool(processes=min(7, os.cpu_count() or 1)) as pool:
        results = pool.map(process_pair_events, pair_data_list)
    
    # Collect results from all processes
    for pair_trades, pair_agg in results:
        for key, vals in pair_agg.items():
            aggregate[key].extend(vals)
    
    # Placeholder for Pair Statistics (will be populated after pair_tp_sl_pnl is created)
    
    # Create heatmap sheets for each pair
    pair_tp_sl_pnl = defaultdict(lambda: defaultdict(list))
    for (pair, tp, sl), vals in aggregate.items():
        # Calculate total realized net USD (only closed trades, not OPEN)
        closed = [v for v in vals if v[1] != 'OPEN']
        total_realized = sum(v[0] for v in closed) if closed else 0
        pair_tp_sl_pnl[pair][(tp, sl)] = total_realized
    
    # Populate Pair Statistics sheet (now that pair_tp_sl_pnl is ready)
    pair_stats.append(['Pair', 'Win % (Green Boxes)', 'Total PnL USD', 'Average PnL USD', 'Best Strategy (TP/SL)'])
    pair_stats_data = []
    
    for pair in PAIRS:
        if pair in pair_tp_sl_pnl:
            # Count positive boxes out of total boxes (15×15 = 225)
            total_boxes = len(TP_VALUES) * len(SL_VALUES)  # 225
            green_boxes = sum(1 for pnl in pair_tp_sl_pnl[pair].values() if pnl > 0)
            win_pct = (green_boxes / total_boxes * 100) if total_boxes > 0 else 0
            
            # Calculate total and average PnL for all boxes in this pair
            all_pnls = list(pair_tp_sl_pnl[pair].values())
            total_pnl = sum(all_pnls) if all_pnls else 0
            avg_pnl = total_pnl / len(all_pnls) if all_pnls else 0
            
            # Find best strategy (TP/SL) using 3x3 block analysis
            best_tp, best_sl, best_value, block_i, block_j = find_best_tp_sl(pair_tp_sl_pnl[pair])
            best_strategy = f'TP={best_tp} / SL={best_sl}'
            
            pair_stats_data.append({
                'pair': pair,
                'win_pct': win_pct,
                'total_pnl': total_pnl,
                'avg_pnl': avg_pnl,
                'best_strategy': best_strategy,
                'best_tp': best_tp,
                'best_sl': best_sl,
                'block_i': block_i,
                'block_j': block_j
            })
    
    # Calculate orange boxes (breakeven/small losses) for each pair
    for data in pair_stats_data:
        all_pnls = list(pair_tp_sl_pnl[data['pair']].values())
        total_boxes = len(TP_VALUES) * len(SL_VALUES)  # 225
        orange_boxes = sum(1 for pnl in all_pnls if -10 <= pnl < 0)  # Small losses or breakeven
        orange_pct = (orange_boxes / total_boxes * 100) if total_boxes > 0 else 0
        data['orange_pct'] = orange_pct
    
    # Sort by total PnL (best first) for finding the overall best
    pair_stats_data.sort(key=lambda x: x['total_pnl'], reverse=True)
    
    # Calculate statistics for returning to main
    if pair_stats_data:
        best_pair_data = pair_stats_data[0]  # Highest total PnL
        avg_win_pct = sum(p['win_pct'] for p in pair_stats_data) / len(pair_stats_data)
        avg_orange_pct = sum(p['orange_pct'] for p in pair_stats_data) / len(pair_stats_data)
        avg_total_pnl = sum(p['total_pnl'] for p in pair_stats_data) / len(pair_stats_data)
    else:
        best_pair_data = None
        avg_win_pct = 0
        avg_orange_pct = 0
        avg_total_pnl = 0
    
    # Add data to sheet
    for data in pair_stats_data:
        pair_stats.append([
            data['pair'],
            data['win_pct'],
            data['total_pnl'],
            data['avg_pnl'],
            data['best_strategy']
        ])
    
    # Format Pair Statistics sheet
    pair_stats.column_dimensions['A'].width = 15
    pair_stats.column_dimensions['B'].width = 20
    pair_stats.column_dimensions['C'].width = 18
    pair_stats.column_dimensions['D'].width = 18
    pair_stats.column_dimensions['E'].width = 25
    
    # Header formatting
    for cell in pair_stats[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='1F4E78')
        cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # Data formatting
    for row_idx, row in enumerate(pair_stats.iter_rows(min_row=2, max_row=len(pair_stats_data)+1), 2):
        row[0].alignment = Alignment(horizontal='center')
        row[1].number_format = '0.00"%"'
        row[1].alignment = Alignment(horizontal='center')
        row[2].number_format = '$#,##0.00'
        row[2].alignment = Alignment(horizontal='right')
        row[3].number_format = '$#,##0.00'
        row[3].alignment = Alignment(horizontal='right')
        row[4].alignment = Alignment(horizontal='center')
        row[4].font = Font(bold=True, color='1F4E78')
        
        # Color code: Green if avg PnL > 0, Red if < 0
        avg_pnl_value = pair_stats_data[row_idx-2]['avg_pnl']
        if avg_pnl_value > 0:
            row[3].fill = PatternFill('solid', fgColor='C6EFCE')  # Light green
        elif avg_pnl_value < 0:
            row[3].fill = PatternFill('solid', fgColor='FFC7CE')  # Light red
    
    for pair in PAIRS:
        if pair in pair_tp_sl_pnl:
            heatmap = wb.create_sheet(f'Heatmap {pair}')
            heatmaps[pair] = heatmap
            
            # Get best strategy info for this pair
            pair_info = next((p for p in pair_stats_data if p['pair'] == pair), None)
            best_tp = pair_info['best_tp'] if pair_info else None
            best_sl = pair_info['best_sl'] if pair_info else None
            block_i = pair_info['block_i'] if pair_info else None
            block_j = pair_info['block_j'] if pair_info else None
            
            # Header row (TP values)
            heatmap.cell(row=1, column=1, value=r'SL \ TP')
            for tp_idx, tp in enumerate(TP_VALUES, 2):
                heatmap.cell(row=1, column=tp_idx, value=tp)
            
            # Header column (SL values) and data
            for sl_idx, sl in enumerate(SL_VALUES, 2):
                heatmap.cell(row=sl_idx, column=1, value=sl)
                for tp_idx, tp in enumerate(TP_VALUES, 2):
                    pnl = pair_tp_sl_pnl[pair].get((tp, sl), 0)
                    cell = heatmap.cell(row=sl_idx, column=tp_idx, value=pnl)
                    cell.number_format = '$#,##0.00'
            
            # Format heatmap
            heatmap.column_dimensions['A'].width = 10
            for col in range(2, len(TP_VALUES) + 2):
                heatmap.column_dimensions[get_column_letter(col)].width = 14
            
            # Header formatting
            for cell in heatmap[1]:
                cell.font = Font(bold=True, color='FFFFFF')
                cell.fill = PatternFill('solid', fgColor='1F4E78')
                cell.alignment = Alignment(horizontal='center', vertical='center')
            
            for row in heatmap.iter_rows(min_row=2, max_row=len(SL_VALUES)+1, min_col=1, max_col=1):
                for cell in row:
                    cell.font = Font(bold=True)
                    cell.fill = PatternFill('solid', fgColor='D3D3D3')
                    cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Apply color scale gradient (Red negative to Green positive)
            data_range = f'B2:{get_column_letter(len(TP_VALUES)+1)}{len(SL_VALUES)+1}'
            
            red_color = 'FF0000'      # Red for negative
            white_color = 'FFFFFF'    # White for zero
            green_color = '00B050'    # Green for positive
            
            color_scale = ColorScaleRule(
                start_type='min', start_color=red_color,
                mid_type='num', mid_value=0, mid_color=white_color,
                end_type='max', end_color=green_color
            )
            heatmap.conditional_formatting.add(data_range, color_scale)
            
            # Highlight best 3x3 block with thick border
            if block_i is not None and block_j is not None:
                from openpyxl.styles import Border, Side
                thick_border = Border(
                    left=Side(style='thick', color='FF6600'),
                    right=Side(style='thick', color='FF6600'),
                    top=Side(style='thick', color='FF6600'),
                    bottom=Side(style='thick', color='FF6600')
                )
                
                # Apply border to 3x3 block
                for di in range(3):
                    for dj in range(3):
                        sl_val = block_i + di + 1  # 1-15
                        tp_val = block_j + dj + 1  # 1-15
                        row_idx = sl_val + 1  # +1 for header
                        col_idx = tp_val + 1  # +1 for SL column
                        cell = heatmap.cell(row=row_idx, column=col_idx)
                        cell.border = thick_border
            
            # Highlight best cell within block with gold fill and bold
            if best_tp is not None and best_sl is not None:
                best_row = best_sl + 1  # +1 for header
                best_col = best_tp + 1  # +1 for SL column
                best_cell = heatmap.cell(row=best_row, column=best_col)
                best_cell.fill = PatternFill('solid', fgColor='FFD700')  # Gold
                best_cell.font = Font(bold=True, size=12, color='000000')
            
            # Center alignment for all data cells
            for row in heatmap.iter_rows(min_row=2, max_row=len(SL_VALUES)+1, min_col=2, max_col=len(TP_VALUES)+1):
                for cell in row:
                    cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # Trades and NewsEvents sheets removed per user request
    
    # Build summary
    summary.append(['Pair','TP USD','SL USD','Trades','TP wins','SL losses','Weekend closes','Fallback closes','Open/unresolved','Realized wins','Realized losses','Breakeven','Win % (closed)','Total realized net USD','Max drawdown USD'])
    rankings = []
    
    for (pair, tp, sl), vals in aggregate.items():
        wins = sum(o=='TP' for _,o,_ in vals)
        losses = sum(o=='SL' for _,o,_ in vals)
        weekend = sum(o=='WEEKEND_CLOSE' for _,o,_ in vals)
        fallback = sum(o=='WEEKEND_CLOSE_FALLBACK' for _,o,_ in vals)
        opens = sum(o=='OPEN' for _,o,_ in vals)
        closed = [v for v in vals if v[1] != 'OPEN']
        
        rw = sum(v[0]>0 for v in closed)
        rl = sum(v[0]<0 for v in closed)
        rb = sum(v[0]==0 for v in closed)
        
        ordered = sorted(vals, key=lambda x: x[2])
        cum = peak = dd = 0
        for net, _, _ in ordered:
            if net is not None:
                cum += net
                peak = max(peak, cum)
                dd = max(dd, peak - cum)
        
        rankings.append([pair, tp, sl, len(vals), wins, losses, weekend, fallback, opens,
                        rw, rl, rb, (rw/len(closed)*100 if closed else None),
                        sum(v[0] for v in closed), dd])
    
    rankings.sort(key=lambda r: r[13], reverse=True)
    for r in rankings:
        summary.append(r)
    
    # Add parameters
    params.append(['Parameter','Value'])
    for row in [('Requested latest event count', requested_n),
                ('Selected nonzero-surprise events', len(events)),
                ('Entry clock US/Eastern', entry_clock.strftime('%H:%M')),
                ('Lot size', '0.01 (1000 base units)'),
                ('TP/SL USD', '1 through 15, every combination'),
                ('Entry/exit', 'Entry at matched UTC candle open; scan starts next candle'),
                ('Same candle TP and SL', 'Stop first'),
                ('Gap handling', 'Exit at candle open if already beyond barrier'),
                ('Weekend close', 'Friday 17:00 America/New_York; flatten at the local Friday 15:00 cutoff'),
                ('Version', 'v3 - Optimized with parallel processing'),
                ('Costs', 'Spread, commission and slippage excluded'),
                ('Note', 'This optimized version uses multiprocessing and vectorized logic')]:
        params.append(row)
    
    # Format worksheets
    for ws in wb.worksheets:
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = PatternFill('solid', fgColor='1F4E78')
            cell.alignment = Alignment(wrap_text=True)
        for col in ws.columns:
            letter = get_column_letter(col[0].column)
            ws.column_dimensions[letter].width = min(40, max(12, max(len(str(c.value or '')) for c in col)+2))
        for row in ws.iter_rows(min_row=2):
            for c in row:
                if c.is_date:
                    c.number_format = 'yyyy-mm-dd hh:mm'
    
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    out = os.path.join(folder, f'fx_news_backtest_{strategy_mode}_{stamp}.xlsx')
    wb.save(out)
    
    # Prepare mode statistics to return
    mode_stats = {
        'best_pair': best_pair_data['pair'] if best_pair_data else 'N/A',
        'best_win_pct': best_pair_data['win_pct'] if best_pair_data else 0,
        'best_total_pnl': best_pair_data['total_pnl'] if best_pair_data else 0,
        'best_avg_pnl': best_pair_data['avg_pnl'] if best_pair_data else 0,
        'best_tp_sl': best_pair_data['best_strategy'] if best_pair_data else 'N/A',
        'avg_win_pct': avg_win_pct,
        'avg_orange_pct': avg_orange_pct,
        'avg_total_pnl': avg_total_pnl
    }
    
    return out, len(aggregate), len(rankings), mode_stats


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


def main():
    folder = os.path.dirname(os.path.abspath(__file__))
    try:
        market = read_market(folder)
        n = int(input('How many latest events should be tested? (for example 20): ').strip())
        if n < 1:
            raise ValueError('The count must be at least 1.')
        raw = input('Entry hour in US/Eastern (e.g., 9 or 14): ').strip()
        entry_hour = int(raw)
        entry_clock = time(hour=entry_hour, minute=0)
        
        print('\n🔄 Running all 4 strategy modes...')
        
        # Define all modes
        modes_config = [
            ('normal', True, 'NORMAL'),
            ('inverse', True, 'INVERSE'),
            ('candle_color', False, 'CANDLE COLOR'),
            ('candle_color_fade', False, 'CANDLE COLOR FADE')
        ]
        
        # Collect results from all modes
        all_mode_results = []
        
        # Get paste data once
        paste_data = get_paste()
        
        for strategy_mode, require_surprise, mode_name in modes_config:
            print(f'\n▶ Processing {mode_name} mode...')
            
            events = parse_events(paste_data, n, require_surprise=require_surprise)
            if not events:
                print(f'  ⚠ No valid events for {mode_name} mode')
                continue
            
            out, nt, nr, mode_stats = build_report(market, events, entry_clock, folder, n, strategy_mode)
            
            # mode_stats contains: best_pair_data, avg_win_pct, avg_orange_pct, avg_total_pnl
            all_mode_results.append({
                'mode': mode_name,
                'best_pair': mode_stats['best_pair'],
                'best_win_pct': mode_stats['best_win_pct'],
                'best_total_pnl': mode_stats['best_total_pnl'],
                'best_avg_pnl': mode_stats['best_avg_pnl'],
                'best_tp_sl': mode_stats['best_tp_sl'],
                'avg_win_pct_all_pairs': mode_stats['avg_win_pct'],
                'avg_orange_pct_all_pairs': mode_stats['avg_orange_pct'],
                'avg_total_pnl_all_pairs': mode_stats['avg_total_pnl'],
                'events': len(events),
                'excel_file': out
            })
        
        # Sort by average green boxes (descending) for display
        all_mode_results.sort(key=lambda x: x['avg_win_pct_all_pairs'], reverse=True)
        
        # Create comparison TABLE
        print('\n' + '='*140)
        print('📊 COMPARISON TABLE - ALL 4 STRATEGIES (Sorted by Green Boxes %)')
        print('='*140)
        
        # Header
        header = f"{'Mode':<18} | {'Best Pair':<12} | {'🟢 Green %':<12} | {'🟠 Orange %':<12} | {'Avg Total PnL':<16} | {'Best TP/SL':<15}"
        print(header)
        print('-'*140)
        
        # Data rows
        for result in all_mode_results:
            row = f"{result['mode']:<18} | {result['best_pair']:<12} | {result['avg_win_pct_all_pairs']:>10.2f}% | {result['avg_orange_pct_all_pairs']:>10.2f}% | ${result['avg_total_pnl_all_pairs']:>14.2f} | {result['best_tp_sl']:<15}"
            print(row)
        
        print('='*140)
        print(f"\n🏆 BEST STRATEGY (Highest Green %): {all_mode_results[0]['mode'].upper()}")
        print(f"   📈 Green Boxes: {all_mode_results[0]['avg_win_pct_all_pairs']:.2f}%")
        print(f"   📊 Orange Boxes: {all_mode_results[0]['avg_orange_pct_all_pairs']:.2f}%")
        print(f"   💰 Avg Total PnL: ${all_mode_results[0]['avg_total_pnl_all_pairs']:.2f}")
        print('='*140)
        
        # Detailed breakdown for each mode
        print('\n📋 DETAILED BREAKDOWN BY MODE:')
        for result in all_mode_results:
            print(f"\n🎯 {result['mode'].upper()} MODE:")
            print(f"  Best Pair: {result['best_pair']}")
            print(f"  Win % (Green Boxes): {result['best_win_pct']:.2f}%")
            print(f"  Total PnL USD: ${result['best_total_pnl']:.2f}")
            print(f"  Average PnL USD: ${result['best_avg_pnl']:.2f}")
            print(f"  Best Strategy (TP/SL): {result['best_tp_sl']}")
            print(f"  ---")
            print(f"  📈 Average across all 7 pairs:")
            print(f"     🟢 Green Boxes: {result['avg_win_pct_all_pairs']:.2f}%")
            print(f"     🟠 Orange Boxes: {result['avg_orange_pct_all_pairs']:.2f}%")
            print(f"     Avg Total PnL: ${result['avg_total_pnl_all_pairs']:.2f}")
            print(f"  Excel: {result['excel_file']}")
        
        print('\n' + '='*140)
        print('✅ All modes completed!')
        print('='*140)
        input('\n✅ Press ENTER to exit...')
        
    except Exception as exc:
        print('Error:', exc, file=sys.stderr)
        input('\n❌ Press ENTER to exit...')
        sys.exit(1)


if __name__ == '__main__':
    main()
