"""
NBA_INJURY_PREDICTION (patched)

WHAT CHANGED vs. the original (all fixes were verified against the real workbooks):
  DATA
   * Workbooks are read ONCE (the original re-read all 30 sheets on every helper call and never finished).
   * 'Pos.' column is now read (the script looked for 'Pos', so everybody was a guard). Players with no
     position on their own rows are looked up from every row of the workbook + the injury report.
   * Only games with >= MIN_MINUTES are used for rates / minutes / std / opponent stats (DNP rows no longer
     drag baselines to zero).
   * The data has no home/away info (no '@' anywhere): location split and jet lag are switched off
     automatically instead of silently treating every game as a home game.
   * Names are matched after stripping accents and Jr./II/III suffixes.
  PROJECTION
   * Minutes: the original blowout rule (-12.7 min for a starter at a 16.5 spread) and the back-to-back cut (-1.8 min) did
     not survive a check against the data (1.6 min lost at 16.5; second-night players played MORE); replaced by a fitted
     curve (BLOWOUT_*) and B2B_MINUTES = 0.
   * Back-to-back / fatigue now look at the TEAM schedule relative to the game date
     (the original looked at the player's last two logged games). The fatigue PENALTY is off by default
     (FATIGUE_STRENGTH = 0): a backtest showed it fired on ~half of all games without any measurable effect.
   * Removed the hidden x0.90 haircut on REB/AST (STAT_SCALE below, 1.0 = off).
   * Location is blended once (it was blended three times, ~44% weight on a tiny split).
   * 'Shot Contest' direction fixed (it BOOSTED players against strong defenses).
   * 'Pace Adj' was average minutes, not pace. It now uses the Vegas game total if daily_bets.csv has a
     'total' column, otherwise 1.00x.
   * Opponent adjustments are per-minute, exclude the player's own games and are shrunk while samples are small.
   * Injury boost: no USG% column exists, so the old code gave every missing teammate a fixed +22-24%.
     It now redistributes the missing teammate's actual production (INJURY_ABSORB / INJURY_CAP), and does not
     double count players who already missed the last games.
   * Usage volatility widens/narrows the distribution (std) instead of moving the mean.
   * Probabilities include projection error (PROJ_ERR_FRAC) and are clipped; integer lines handle pushes;
     verdict thresholds are relative to the -110 break-even (52.4%).
   * Calibration no longer peeks at the game it predicts (actual minutes / future location rates).
  INPUT SAFETY
   * Props for players listed OUT / DOUBTFUL / out-for-season are skipped (and listed on the 'Warnings' sheet).
   * Slate validation: a team can have only one opponent, opponents must mirror each other.
     Conflicting rows are skipped unless --allow-conflicts is passed.
   * No more interactive prompts unless --interactive is passed.
  POSSESSIONS (switch: --ratings possession|legacy, default possession)
   * Team possessions = FGA + 0.44*FTA - OREB + TO. Offense/defense are rated per 100 possessions (ORtg/DRtg) instead of
     points per minute, so a fast team's defense no longer looks worse than it is.
   * Pace = expected possessions per 48 minutes for tonight (both teams) vs. the games the player's rates come from.
   * Position defense is made pace-neutral; the shot-contest factor (same information as DRtg) is merged into DRtg.
   * OREB is pulled by the new puller; without it OREB is estimated as 26% of REB (flagged in the report).
   * Every logged prediction records the ratings mode, so --evaluate can compare the two modes on real results.
  TURNOVERS
   * Stat 'TO' (aliases TOV / TURNOVERS) is a supported prop: own per-minute rate, position-cohort turnovers vs. the
     opponent, opponent turnover-forcing rank (turnovers committed per minute against them), pace, injuries.
     Last season's workbook needs a TO column for the prior blend (rebuild it with the new puller: --season 2025-26).
  GAMES (total + winner)
   * Every game found in daily_bets.csv (or games.csv: home, away, spread, total, date) gets a predicted score, total, margin,
     winner and win probability: pace x (own offense + opponent defense - league) per 100 possessions, home court,
     missing players. Compared with the market spread/total if you supply them (spread = HOME team's, negative = favourite).
     Sheet 'Games' in the report; games_log.csv + --evaluate; NBA_BACKTEST.py --games measures accuracy.
  GAME DATE
   * Default game date is the US Eastern date (NBA schedule day), not your local date; results are matched to the
     player's game against the logged opponent within 2 days, so a late/early run still finds its result.
  PHONE APP
   * --export-json [PATH] writes slate.json (props with their probability distribution, games, graded results, warnings)
     for the app in the 'app' folder; NBA_DAILY.py runs the whole chain once a day.
  TRACKING
   * Every run appends to predictions_log.csv; `python NBA_INJURY_PREDICTION_patched.py --evaluate`
     fills in actual results and prints hit rate and calibration.

USAGE
    python NBA_INJURY_PREDICTION_patched.py [--date YYYY-MM-DD] [--interactive] [--allow-conflicts]
    python NBA_INJURY_PREDICTION_patched.py --evaluate
Optional extra columns in daily_bets.csv: date (YYYY-MM-DD), total (Vegas game total).
"""
import argparse
import contextlib
import difflib
import io
import json
import os
import re
import unicodedata
import warnings

import numpy as np
import pandas as pd
import openpyxl
import openpyxl.worksheet.properties
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import DataBarRule, ColorScaleRule
from scipy.optimize import minimize
from scipy.stats import nbinom

warnings.filterwarnings('ignore')

# ==========================================
# FILES
# ==========================================
CURRENT_FILE = 'nba_2026_27_all_teams.xlsx'
PRIOR_FILE = 'nba_2025_26_all_teams.xlsx'
BETS_FILE = 'daily_bets.csv'
INJURY_FILE = 'nba-injury-report.csv'
EPM_FILE = 'player_epm.csv'
OUTPUT_FILE = 'nba_predictions_today.xlsx'
LOG_FILE = 'predictions_log.csv'
GAMES_LOG = 'games_log.csv'

# ==========================================
# TUNABLE ASSUMPTIONS - not fitted to data. Replace with values found by backtesting predictions_log.csv.
# ==========================================
MIN_MINUTES = 10.0            # games below this are ignored for rates, minutes, std, opponent stats
PRIOR_K = 8.0                 # last season counts as up to PRIOR_K games' worth of minutes (proportionally less if the
                              # player played less); this season's weight = its minutes / (its minutes + that)
LOC_SHRINK_K = 4.0            # home/away split is shrunk toward the overall rate (only used if data has location)
INJURY_ABSORB = 0.35          # share of a missing teammate's production absorbed by the remaining healthy players
INJURY_CAP = 1.15             # max injury multiplier
POS_SHRINK_K = 100.0          # position-defense shrinkage: weight = n/(n+K) with n = player-games vs that opponent
                              # (early season n is ~15, so the factor is mostly ignored until the sample grows)
H2H_MAX_WEIGHT = 0.15         # head-to-head weight = min(0.05 * games, this)
STAT_SCALE = {'PTS': 1.0, 'REB': 1.0, 'AST': 1.0, 'PRA': 1.0, 'TO': 1.0}   # the original had 0.90 for REB/AST
SUPPORTED_STATS = {'PTS', 'REB', 'AST', 'PRA', 'TO'}
STAT_ALIASES = {'POINTS': 'PTS', 'REBOUNDS': 'REB', 'ASSISTS': 'AST', 'TOV': 'TO', 'TURNOVERS': 'TO', 'TURNOVER': 'TO'}
UNIFIED_WEIGHTS = {'def': 1.0, 'pace': 1.0, 'opp': 1.0, 'jet': 0.85, 'fatigue': 0.85, 'contest': 0.5}
RATINGS_MODE = 'possession'   # 'possession': ORtg/DRtg per 100 possessions + pace  |  'legacy': points per minute (--ratings)
PACE_ELASTICITY = 0.6         # share of a pace difference that shows up in a player's counting stats
OREB_SHARE_FALLBACK = 0.26    # if the workbook has no OREB column, OREB is estimated as this share of REB
FATIGUE_STRENGTH = 0.0        # 0 = flag 3-in-4 / 4-in-6 but apply no penalty; 1 = full penalty (x0.94 / x0.97).
                              # NBA_BACKTEST found no measurable fatigue effect (49% of early games were flagged, yet they
                              # produced as much as the base projection). Raise it only if your own results show an effect.
HOME_ADV_POINTS = 2.5         # home-court advantage (points of margin); split half/half between the two teams
HOME_ADV_PRIOR_GAMES = 150    # the data-driven home advantage (needs home/away in the logs) counts this many 'prior' games of 2.5
MARGIN_SD = 12.0              # std of a game's margin around the prediction (points)  - calibrate with NBA_BACKTEST --games
TOTAL_SD = 17.5               # std of a game's total around the prediction (points)
MARGIN_SD_EARLY = 19.0        # extra uncertainty from noisy early-season ratings: sd = sqrt(MARGIN_SD^2 + MARGIN_SD_EARLY^2 / games)
TOTAL_SD_EARLY = 27.0         # same for totals (both fitted on a 59-game backtest - re-fit with NBA_BACKTEST --games)
GAME_RATING_K = 12.0          # team ratings / pace are shrunk toward the league: weight = games / (games + K)
GAME_INJURY_LOSS = 0.15       # team points lost per point of missing PPG (conservative assumption, not validated)
B2B_MINUTES = 0.0             # minutes removed on the second night of a back-to-back. Original script: 1.8. Data check
                              # (1,060 rotation player-games): second-night players played +1.5 min (std err 0.4) -> off.
BLOWOUT_START = 5.0           # spread points before starters start losing minutes
BLOWOUT_FRAC_PER_POINT = 0.004  # share of minutes lost per spread point beyond BLOWOUT_START. Fitted: a 34-min starter loses
                              # 1.6 min at a 16.5 spread (original rule: 12.7 min, i.e. 8x too much). Re-fit as data grows.
PROJ_ERR_FRAC = 0.10          # std of projection error as a fraction of the projection (added to the variance)
PROB_CLIP = (5.0, 95.0)       # over-probability is clipped to this range (%)
BREAKEVEN = 52.4              # break-even win rate at -110 (%)
LEAN_MARGIN = 4.0             # verdict LEAN needs this many points above break-even
STRONG_MARGIN = 12.0          # verdict STRONG needs this many points above break-even

# ==========================================
# RUNTIME STATE (filled in main)
# ==========================================
HAS_LOCATION = False          # does the data carry home/away ('@' in Opponent)?
POSITION_MAP = {}             # normalized player name -> 'G' / 'F' / 'C'
PLAYER_INDEX = {}             # normalized player name -> (official name, current team sheet)
RUN_WARNINGS = []             # (type, subject, detail) - printed and written to the 'Warnings' sheet


def warn(kind, subject, detail):
    RUN_WARNINGS.append((kind, subject, detail))
    print(f"  [WARNING:{kind}] {subject}: {detail}")



# ==========================================
# TEAM DATA + HELPERS (unchanged from the original)
# ==========================================
TEAM_TIMEZONES = {
    'BOS': -5, 'BKN': -5, 'NYK': -5, 'PHI': -5, 'TOR': -5,
    'CLE': -5, 'DET': -5, 'IND': -5, 'MIA': -5, 'ORL': -5,
    'ATL': -5, 'CHA': -5, 'CHI': -6, 'WAS': -5, 'MIL': -6,
    'MIN': -6, 'NOP': -6, 'OKC': -6, 'MEM': -6, 'HOU': -6, 
    'SAS': -6, 'DAL': -6, 'DEN': -7, 'UTA': -7, 'PHX': -7,
    'LAL': -8, 'LAC': -8, 'GSW': -8, 'SAC': -8, 'POR': -8
}

TEAM_NAME_TO_CODE = {
    'atlanta hawks': 'ATL', 'atl': 'ATL',
    'boston celtics': 'BOS', 'bos': 'BOS',
    'brooklyn nets': 'BKN', 'bkn': 'BKN', 'brk': 'BKN', 'nets': 'BKN',
    'charlotte hornets': 'CHA', 'cha': 'CHA', 'cho': 'CHA', 'hornets': 'CHA',
    'chicago bulls': 'CHI', 'chi': 'CHI', 'bulls': 'CHI',
    'cleveland cavaliers': 'CLE', 'cle': 'CLE', 'cavaliers': 'CLE', 'cavs': 'CLE',
    'dallas mavericks': 'DAL', 'dal': 'DAL', 'mavericks': 'DAL', 'mavs': 'DAL',
    'denver nuggets': 'DEN', 'den': 'DEN', 'nuggets': 'DEN',
    'detroit pistons': 'DET', 'det': 'DET', 'pistons': 'DET',
    'golden state warriors': 'GSW', 'gsw': 'GSW', 'warriors': 'GSW',
    'houston rockets': 'HOU', 'hou': 'HOU', 'rockets': 'HOU',
    'indiana pacers': 'IND', 'ind': 'IND', 'pacers': 'IND',
    'los angeles clippers': 'LAC', 'lac': 'LAC', 'clippers': 'LAC', 'la clippers': 'LAC',
    'los angeles lakers': 'LAL', 'lal': 'LAL', 'lakers': 'LAL', 'la lakers': 'LAL',
    'memphis grizzlies': 'MEM', 'mem': 'MEM', 'grizzlies': 'MEM',
    'miami heat': 'MIA', 'mia': 'MIA', 'heat': 'MIA',
    'milwaukee bucks': 'MIL', 'mil': 'MIL', 'bucks': 'MIL',
    'minnesota timberwolves': 'MIN', 'min': 'MIN', 'timberwolves': 'MIN', 'wolves': 'MIN',
    'new orleans pelicans': 'NOP', 'nop': 'NOP', 'nor': 'NOP', 'pelicans': 'NOP',
    'new york knicks': 'NYK', 'nyk': 'NYK', 'ny': 'NYK', 'knicks': 'NYK',
    'oklahoma city thunder': 'OKC', 'okc': 'OKC', 'thunder': 'OKC',
    'orlando magic': 'ORL', 'orl': 'ORL', 'magic': 'ORL',
    'philadelphia 76ers': 'PHI', 'phi': 'PHI', '76ers': 'PHI', 'sixers': 'PHI',
    'phoenix suns': 'PHX', 'phx': 'PHX', 'suns': 'PHX',
    'portland trail blazers': 'POR', 'por': 'POR', 'blazers': 'POR', 'trail blazers': 'POR',
    'sacramento kings': 'SAC', 'sac': 'SAC', 'kings': 'SAC',
    'san antonio spurs': 'SAS', 'sas': 'SAS', 'spurs': 'SAS',
    'toronto raptors': 'TOR', 'tor': 'TOR', 'raptors': 'TOR',
    'utah jazz': 'UTA', 'uta': 'UTA', 'jazz': 'UTA',
    'washington wizards': 'WAS', 'was': 'WAS', 'wizards': 'WAS'
}

def standardize_team_code(name_or_code):
    if pd.isna(name_or_code):
        return ""
    clean = str(name_or_code).replace('@', '').replace('_', ' ').strip().lower()
    if clean in TEAM_NAME_TO_CODE:
        return TEAM_NAME_TO_CODE[clean]
    if len(clean) == 3:
        return clean.upper()
    for key, code in TEAM_NAME_TO_CODE.items():
        if key in clean or clean in key:
            return code
    return clean[:3].upper()

def parse_minutes(val):
    if pd.isna(val):
        return 0.0
    val_str = str(val).strip()
    if ':' in val_str:
        parts = val_str.split('-') if '-' in val_str else val_str.split(':')
        try:
            return float(parts[0]) + float(parts[1]) / 60.0
        except ValueError:
            return 0.0
    try:
        return float(val_str)
    except ValueError:
        return 0.0

def get_stat_column_name(df, stat_choice):
    cols = [str(c).strip().upper() for c in df.columns]
    sc = stat_choice.upper()
    if sc == 'REB':
        for candidate in ['REB', 'RBS', 'TRB']:
            if candidate in cols:
                return df.columns[cols.index(candidate)]
    elif sc == 'AST':
        for candidate in ['AST', 'ASSISTS']:
            if candidate in cols:
                return df.columns[cols.index(candidate)]
    elif sc == 'PTS':
        for candidate in ['PTS', 'POINTS']:
            if candidate in cols:
                return df.columns[cols.index(candidate)]
    if sc in cols:
        return df.columns[cols.index(sc)]
    return None

# ==========================================
# 1. MODUŁY ZAAWANSOWANEJ ANALITYKI BOISKOWEJ
# ==========================================



# ==========================================
# NAME NORMALIZATION + DATA LAYER (each workbook is read once)
# ==========================================
_SUFFIXES = {'jr', 'sr', 'ii', 'iii', 'iv', 'v'}
_BOOKS = {}
_ALL = {}


def norm_text(s):
    s = unicodedata.normalize('NFKD', str(s))
    s = ''.join(c for c in s if not unicodedata.combining(c))
    return s.replace('_', ' ').replace('@', '').strip().lower()


def norm_name(s):
    t = norm_text(s).replace('.', '').replace(',', '').replace("'", '')
    parts = [p for p in t.split() if p]
    while len(parts) > 1 and parts[-1] in _SUFFIXES:
        parts.pop()
    return ' '.join(parts)


def prepare_sheet(df):
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    if 'Pos.' in df.columns and 'Pos' not in df.columns:
        df = df.rename(columns={'Pos.': 'Pos'})
    if 'Player' in df.columns:
        df['_nk'] = df['Player'].astype(str).map(norm_name)
    df['MIN_NUM'] = df['MIN'].map(parse_minutes) if 'MIN' in df.columns else 0.0
    if 'Date' in df.columns:
        df['Date_Parsed'] = pd.to_datetime(df['Date'], errors='coerce')
    if 'Opponent' in df.columns:
        df['_opp'] = df['Opponent'].astype(str).map(norm_text)
    return df


def load_book(path):
    """{sheet name: prepared DataFrame}; read from disk only once per file."""
    if path not in _BOOKS:
        if not os.path.exists(path):
            _BOOKS[path] = {}
        else:
            _BOOKS[path] = {n: prepare_sheet(d) for n, d in pd.read_excel(path, sheet_name=None).items()}
    return _BOOKS[path]


def get_all_games(path):
    """All sheets concatenated; '_team' = sheet name."""
    if path not in _ALL:
        need = {'Player', 'Opponent', 'MIN', 'PTS'}
        frames = [d.assign(_team=n) for n, d in load_book(path).items() if need <= set(d.columns)]
        _ALL[path] = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
    return _ALL[path]


def stat_values(df, stat_col):
    """Series of the requested stat (PTS / REB / AST / PRA), or None if the column is missing."""
    pts, reb, ast = (get_stat_column_name(df, s) for s in ('PTS', 'REB', 'AST'))
    if stat_col == 'PRA':
        if None in (pts, reb, ast):
            return None
        return (pd.to_numeric(df[pts], errors='coerce') + pd.to_numeric(df[reb], errors='coerce')
                + pd.to_numeric(df[ast], errors='coerce'))
    col = {'PTS': pts, 'REB': reb, 'AST': ast}.get(stat_col)
    if col is None and stat_col not in ('PTS', 'REB', 'AST'):
        col = get_stat_column_name(df, stat_col)          # e.g. 'TO'
    return pd.to_numeric(df[col], errors='coerce') if col is not None else None


def build_player_index(path):
    """normalized name -> (official name, team sheet where the player played most recently)."""
    best = {}
    for team, df in load_book(path).items():
        if '_nk' not in df.columns:
            continue
        last = df.groupby('_nk')['Date_Parsed'].max()
        names = df.groupby('_nk')['Player'].first()
        for nk, d in last.items():
            if nk not in best or (pd.notna(d) and (pd.isna(best[nk][2]) or d > best[nk][2])):
                best[nk] = (names[nk], team, d)
    return {nk: (v[0], v[1]) for nk, v in best.items()}


def find_player_team(file_path, player_name):
    hit = PLAYER_INDEX.get(norm_name(player_name))
    return hit[1] if hit else None


def build_position_map(file_path, injury_file=INJURY_FILE):
    """Position (G/F/C) per player. The workbook only fills 'Pos.' on some rows, so use every row we have."""
    pos = {}
    for df in load_book(file_path).values():
        if 'Pos' in df.columns and '_nk' in df.columns:
            sub = df.dropna(subset=['Pos'])
            for nk, p in zip(sub['_nk'], sub['Pos'].astype(str)):
                pos.setdefault(nk, p.strip().upper())
    if os.path.exists(injury_file):
        try:
            d = pd.read_csv(injury_file)
            d.columns = [str(c).strip().lower() for c in d.columns]
            if 'player' in d.columns and 'pos' in d.columns:
                for n, p in zip(d['player'].astype(str), d['pos'].astype(str)):
                    pos.setdefault(norm_name(n), p.strip().upper())
        except Exception:
            pass
    return pos


def resolve_team(name, teams):
    """Map a team name / abbreviation from daily_bets.csv to a sheet name of the current workbook."""
    code = standardize_team_code(name)
    for t in teams:
        if standardize_team_code(t) == code:
            return t
    close = difflib.get_close_matches(norm_text(name), [norm_text(t) for t in teams], n=1, cutoff=0.75)
    if close:
        for t in teams:
            if norm_text(t) == close[0]:
                return t
    return None


def team_game_dates(file_path, team_name):
    sheet = load_book(file_path).get(team_name)
    if sheet is None or 'Date_Parsed' not in sheet.columns:
        return []
    return [pd.Timestamp(d) for d in sorted(sheet['Date_Parsed'].dropna().dt.normalize().unique())]


# ==========================================
# EPM
# ==========================================
def load_epm_database(csv_file=EPM_FILE):
    epm = {}
    if not os.path.exists(csv_file):
        warn('EPM', csv_file, 'file not found -> EPM factor is 1.000 for everyone')
        return epm
    df = pd.read_csv(csv_file)
    df.columns = [str(c).strip().lower() for c in df.columns]
    p_col = next((c for c in df.columns if 'player' in c), None)
    e_col = next((c for c in df.columns if 'epm' in c), None)
    if not (p_col and e_col):
        warn('EPM', csv_file, f"needs a column containing 'player' and one containing 'epm'; found {list(df.columns)}")
        return epm
    for n, v in zip(df[p_col].astype(str), pd.to_numeric(df[e_col], errors='coerce')):
        if pd.notna(v):
            epm[norm_name(n)] = float(v)
    return epm


def get_player_epm_factor(player_name, epm_dict):
    val = epm_dict.get(norm_name(player_name))
    if val is None:
        return 1.0
    return float(np.clip(1.0 + val * 0.01, 0.90, 1.12))


# ==========================================
# ADJUSTMENTS
# ==========================================
def compute_unified_adjustment(def_adj, pace_adj, opp_twoway_adj, jet_lag_adj, fatigue_adj, contest_adj):
    w = UNIFIED_WEIGHTS
    d_def, d_pace, d_opp = (def_adj - 1.0) * w['def'], (pace_adj - 1.0) * w['pace'], (opp_twoway_adj - 1.0) * w['opp']
    d_jet, d_fat, d_con = (jet_lag_adj - 1.0) * w['jet'], (fatigue_adj - 1.0) * w['fatigue'], (contest_adj - 1.0) * w['contest']
    deltas = [d_def, d_pace, d_opp, d_jet, d_fat, d_con]
    negatives = [d for d in deltas if d < 0]
    dampened = len(negatives) > 3
    total = sum(deltas)
    if dampened:
        total *= 0.75
    return float(np.clip(1.0 + total, 0.78, 1.28)), dampened


def detect_back_to_back(team_dates, game_date):
    """Is the game on `game_date` the second night of a back-to-back for the team?"""
    prev = [d for d in team_dates if d < game_date]
    return bool(prev) and (game_date - prev[-1]).days == 1


def calculate_cumulative_fatigue(team_dates, game_date):
    prev = [d for d in team_dates if d < game_date]
    if len(prev) < 3:
        return "NORMAL", 1.0
    in3 = sum(1 for d in prev if (game_date - d).days <= 3)   # tonight is the 3rd game in 4 nights
    in5 = sum(1 for d in prev if (game_date - d).days <= 5)   # tonight is the 4th game in 6 nights
    note = '' if FATIGUE_STRENGTH > 0 else ' [flag only, no penalty]'
    if in3 >= 2:
        return "HIGH FATIGUE (3-in-4)" + note, 1.0 + (0.94 - 1.0) * FATIGUE_STRENGTH
    if in5 >= 3:
        return "MODERATE FATIGUE (4-in-6)" + note, 1.0 + (0.97 - 1.0) * FATIGUE_STRENGTH
    return "NORMAL", 1.0


def calculate_jet_lag_factor(team_name, target_opp, player_df, is_home, game_date):
    """Needs home/away info in the game logs. Without it the factor is neutral."""
    if not HAS_LOCATION:
        return "N/A (no home/away data)", 1.0
    if player_df.empty or 'Opponent' not in player_df.columns:
        return "NONE", 1.0
    last = player_df.sort_values('Date_Parsed').iloc[-1]
    if pd.isna(last['Date_Parsed']) or (game_date - last['Date_Parsed']).days > 2:
        return "NONE (Rested)", 1.0
    prev_opp = str(last['Opponent'])
    is_prev_home = '@' not in prev_opp
    prev_loc = team_name if is_prev_home else prev_opp.replace('@', '').strip()
    cur_loc = team_name if is_home else target_opp
    h_tz = TEAM_TIMEZONES.get(standardize_team_code(cur_loc))
    v_tz = TEAM_TIMEZONES.get(standardize_team_code(prev_loc))
    if h_tz is None or v_tz is None or h_tz == v_tz:
        return "NONE (Same TZ)", 1.0
    zones = h_tz - v_tz
    if zones > 0:
        return f"EAST ({abs(zones)} TZ)", 1.0 - 0.020 * abs(zones)
    return f"WEST ({abs(zones)} TZ)", 1.0 - 0.008 * abs(zones)


def get_shot_contest_adjustment(file_path, target_opp, shrink):
    """Points per minute the opponent allows vs. the league. Allowing LESS than average -> factor < 1.
    (The original divided the other way round, so strong defenses boosted the projection.)"""
    g = get_all_games(file_path)
    if g.empty:
        return 1.0
    g = g[g['MIN_NUM'] >= MIN_MINUTES]
    opp = g[g['_opp'] == norm_text(target_opp)]
    if opp.empty or g['MIN_NUM'].sum() == 0:
        return 1.0
    ratio = (opp['PTS'].sum() / opp['MIN_NUM'].sum()) / (g['PTS'].sum() / g['MIN_NUM'].sum())
    adj = 1.0 + (ratio - 1.0) * 0.355 * shrink
    return float(np.clip(adj, 0.92, 1.08))


def calculate_usage_volatility(played_df):
    """Minutes-volatility factor (0.88 - 1.20). Used to scale the distribution width, NOT the mean."""
    if len(played_df) < 3:
        return 1.0
    mins = played_df['MIN_NUM']
    cv = mins.std() / mins.mean() if mins.mean() > 0 else 0
    return float(np.clip(1.0 + (cv - 0.2) * 0.4, 0.88, 1.20))


def get_pace_adjustment(total, league_total):
    if total is None or not league_total or pd.isna(total):
        return 1.0
    return float(np.clip(1.0 + 0.5 * (total / league_total - 1.0), 0.94, 1.06))


def build_team_game_table(file_path):
    """One row per team-game with possessions, pace and the opponent's numbers.
    possessions = FGA + 0.44*FTA - OREB + TO (OREB estimated from REB if the workbook has no OREB column).
    Returns (table, oreb_estimated) or (None, False) if the workbook lacks the columns."""
    g = get_all_games(file_path)
    if g.empty or not {'FGA', 'FTA', 'TO'} <= set(g.columns):
        return None, False
    num = lambda c: pd.to_numeric(g[c], errors='coerce').fillna(0.0)
    oreb_estimated = False
    if 'OREB' in g.columns and pd.to_numeric(g.loc[g['MIN_NUM'] > 0, 'OREB'], errors='coerce').notna().mean() >= 0.95:
        oreb = num('OREB')
    elif 'REB' in g.columns:
        oreb, oreb_estimated = OREB_SHARE_FALLBACK * num('REB'), True
    else:
        return None, False
    d = pd.DataFrame({'t': g['_team'].map(norm_text), 'opp': g['_opp'], 'date': g['Date_Parsed'].dt.normalize(),
                      'pts': num('PTS'), 'fga': num('FGA'), 'fta': num('FTA'), 'to': num('TO'), 'oreb': oreb,
                      'mins': g['MIN_NUM'], 'away': g['Opponent'].astype(str).str.startswith('@')})
    tg = d.groupby(['t', 'date'], as_index=False).agg(
        opp=('opp', 'first'), pts=('pts', 'sum'), fga=('fga', 'sum'), fta=('fta', 'sum'), to=('to', 'sum'),
        oreb=('oreb', 'sum'), mins=('mins', 'sum'), away=('away', 'first'))
    tg['poss'] = tg['fga'] + 0.44 * tg['fta'] - tg['oreb'] + tg['to']
    o = tg[['t', 'date', 'pts', 'poss', 'to']].rename(columns={'t': 'o_t', 'pts': 'o_pts', 'poss': 'o_poss', 'to': 'o_to'})
    m = tg.merge(o, left_on=['opp', 'date'], right_on=['o_t', 'date'], how='inner')
    m = m[(m['poss'] > 0) & (m['o_poss'] > 0)].copy()
    game_min = (m['mins'] / 5.0).where((m['mins'] / 5.0) >= 40, 48.0)       # 5 players on the floor; OT-aware
    m['pace'] = (m['poss'] + m['o_poss']) / 2.0 * 48.0 / game_min
    return m, oreb_estimated


def build_league_context(file_path, mode=None):
    """League-wide context: ranks, pace, early-season shrink. mode 'possession' or 'legacy'."""
    mode = mode or RATINGS_MODE
    ctx = {'mode': 'legacy', 'def_ranks': {}, 'off_ranks': {}, 'to_ranks': {}, 'league_total': None, 'shrink': 0.5,
           'pace_team': {}, 'league_pace': None, 'pace_by_team_date': {}, 'ratings': {}, 'oreb_estimated': False}
    g_all = get_all_games(file_path)
    if g_all.empty:
        return ctx
    played = g_all[g_all['MIN_NUM'] >= MIN_MINUTES]
    # ---- legacy (points / minute) ----
    sums = played.groupby('_opp')[['PTS', 'MIN_NUM']].sum()
    ppm = sums['PTS'] / sums['MIN_NUM']
    ctx['def_ranks'] = ppm.rank(ascending=True, method='min').astype(int).to_dict()   # 1 = allows the fewest
    if 'TO' in played.columns:
        tos = played.assign(_to=pd.to_numeric(played['TO'], errors='coerce')).dropna(subset=['_to'])
        if not tos.empty:
            s_to = tos.groupby('_opp')[['_to', 'MIN_NUM']].sum()
            ctx['to_ranks'] = (s_to['_to'] / s_to['MIN_NUM']).rank(ascending=True, method='min').astype(int).to_dict()
    team_ppg = g_all.groupby(['_team', 'Date_Parsed'])['PTS'].sum().groupby(level=0).mean()
    ctx['off_ranks'] = {norm_text(t): int(r) for t, r in team_ppg.rank(ascending=False, method='min').items()}
    ctx['league_total'] = float(2 * team_ppg.mean())
    games_per_team = g_all.groupby('_team')['Date_Parsed'].nunique()
    ctx['shrink'] = float(np.clip(games_per_team.median() / 20.0, 0.25, 1.0))
    if mode != 'possession':
        return ctx
    # ---- possession based ----
    tg, oreb_est = build_team_game_table(file_path)
    if tg is None or tg.empty:
        warn('RATINGS', file_path, "needs FGA, FTA, TO (and OREB or REB) columns -> falling back to 'legacy' ratings")
        return ctx
    agg = tg.groupby('t').agg(pts=('pts', 'sum'), poss=('poss', 'sum'), o_pts=('o_pts', 'sum'), o_poss=('o_poss', 'sum'),
                              o_to=('o_to', 'sum'), pace=('pace', 'mean'))
    ortg, drtg = 100.0 * agg['pts'] / agg['poss'], 100.0 * agg['o_pts'] / agg['o_poss']
    forced = 100.0 * agg['o_to'] / agg['o_poss']
    ctx['def_ranks'] = drtg.rank(ascending=True, method='min').astype(int).to_dict()    # 1 = best defense, 30 = worst
    ctx['off_ranks'] = ortg.rank(ascending=False, method='min').astype(int).to_dict()   # 1 = best offense
    ctx['to_ranks'] = forced.rank(ascending=True, method='min').astype(int).to_dict()   # 30 = forces the most TOs
    ctx['pace_team'] = agg['pace'].to_dict()
    ctx['league_pace'] = float(tg['pace'].mean())
    ctx['pace_by_team_date'] = {(r.t, r.date): r.pace for r in tg.itertuples()}
    ctx['ratings'] = {t: (float(drtg[t]), float(ortg[t])) for t in agg.index}
    ctx['oreb_estimated'] = oreb_est
    ctx['mode'] = 'possession'
    # pace factor of every game row (used to make per-minute opponent stats pace-neutral)
    keys = list(zip(g_all['_team'].map(norm_text), g_all['Date_Parsed'].dt.normalize()))
    g_all['_pf'] = [ctx['pace_by_team_date'].get(k, np.nan) / ctx['league_pace'] for k in keys]
    if oreb_est:
        warn('DATA', 'OREB', f'no (complete) OREB column: offensive rebounds estimated as {OREB_SHARE_FALLBACK:.0%} of REB. '
                             'Run the new puller (it backfills OREB/DREB) for exact possessions.')
    print(f">> Possession ratings: league pace {ctx['league_pace']:.1f}, "
          f"ORtg {ortg.min():.1f}-{ortg.max():.1f}, DRtg {drtg.min():.1f}-{drtg.max():.1f}")
    return ctx


def get_possession_pace_adjustment(team_name, opp_name, played, league, shrink, total=None, league_total=None):
    """Tonight's expected pace (average of both teams) vs. the pace of the games this player's rates come from."""
    t, o = norm_text(team_name), norm_text(opp_name)
    pt, po, lp = league['pace_team'].get(t), league['pace_team'].get(o), league['league_pace']
    if pt is None or po is None or not lp:
        return get_pace_adjustment(total, league_total), None, None
    exp_pace = (pt + po) / 2.0
    paces = [league['pace_by_team_date'].get((t, d.normalize())) for d in played['Date_Parsed'].dropna()]
    paces = [x for x in paces if x is not None and not np.isnan(x)]
    own = float(np.mean(paces)) if paces else lp
    adj = float(np.clip(1.0 + (exp_pace / own - 1.0) * PACE_ELASTICITY * shrink, 0.94, 1.06))
    if total is not None:                                           # market information: average both views
        adj = (adj + get_pace_adjustment(total, league_total)) / 2.0
    return adj, exp_pace, own


def get_opponent_two_way_adjustment(opp_name, def_ranks, off_ranks, shrink):
    k = norm_text(opp_name)
    if k not in def_ranks:
        warn('RANK', opp_name, 'opponent not found in the rankings, using rank 15')
    def_rank, off_rank = def_ranks.get(k, 15), off_ranks.get(k, 15)
    mult = 1.0 + (def_rank - 15.5) * 0.0075 + (16 - off_rank) * 0.0025
    return def_rank, float(np.clip(1.0 + (mult - 1.0) * shrink, 0.90, 1.10))


def get_turnover_forcing_adjustment(opp_name, to_ranks, shrink):
    """For TO props: does the opponent force more turnovers (per minute) than the league? 30 = forces the most."""
    k = norm_text(opp_name)
    if k not in to_ranks:
        warn('RANK', opp_name, 'opponent not found in the turnover rankings, using rank 15')
    rank = to_ranks.get(k, 15)
    mult = 1.0 + (rank - 15.5) * 0.0075
    return rank, float(np.clip(1.0 + (mult - 1.0) * shrink, 0.90, 1.10))


def get_position_specific_opponent_context(file_path, target_opp, stat_col, player_position, player_name='', pace_neutral=False):
    """Per-minute production of players at this position vs. this opponent, relative to the league.
    Excludes the player's own games and is shrunk toward 1.0 for small samples."""
    g = get_all_games(file_path)
    if g.empty:
        return 1.0
    vals = stat_values(g, stat_col)
    if vals is None:
        return 1.0
    g = g.assign(_v=vals.values)
    if pace_neutral and '_pf' in g.columns:                    # remove the opponent's pace effect (pace is adjusted separately)
        g['_v'] = g['_v'] / g['_pf'].fillna(1.0).clip(0.85, 1.15)
    g = g[(g['MIN_NUM'] >= MIN_MINUTES) & (g['_nk'] != norm_name(player_name)) & g['_v'].notna()]
    pos = str(player_position).upper()
    broad = 'G' if 'G' in pos else ('C' if 'C' in pos else 'F')
    g = g.assign(_pos=g['_nk'].map(POSITION_MAP).fillna('').str.upper())
    pos_df = g[g['_pos'].str.contains(broad, na=False)]
    if len(pos_df) < 60:
        pos_df = g
    opp_df = pos_df[pos_df['_opp'] == norm_text(target_opp)]
    if opp_df.empty or pos_df['MIN_NUM'].sum() == 0:
        return 1.0
    raw = (opp_df['_v'].sum() / opp_df['MIN_NUM'].sum()) / (pos_df['_v'].sum() / pos_df['MIN_NUM'].sum())
    n = len(opp_df)
    return float(np.clip(1.0 + (raw - 1.0) * n / (n + POS_SHRINK_K), 0.88, 1.15))


def get_prior_season_baseline(player_name, stat_col):
    """Last season's per-minute rate (all teams the player played for, games >= MIN_MINUTES)."""
    g = get_all_games(PRIOR_FILE)
    if g.empty:
        return None, 0.0, 0
    p = g[(g['_nk'] == norm_name(player_name)) & (g['MIN_NUM'] >= MIN_MINUTES)]
    if len(p) < 3 or p['MIN_NUM'].sum() <= 0:
        return None, 0.0, 0
    vals = stat_values(p, stat_col)
    if vals is None:
        return None, 0.0, 0
    return float(vals.sum() / p['MIN_NUM'].sum()), float(p['MIN_NUM'].sum()), len(p)


# ==========================================
# INJURIES
# ==========================================
def load_injury_report(file_path, bets_file=BETS_FILE, injury_file=INJURY_FILE, interactive=False):
    """Returns (out_set, status_map). out_set = normalized names treated as NOT playing (OUT, out-for-season,
    DOUBTFUL). status_map = {normalized name: (label, injury)} for OUT / DOUBTFUL / QUESTIONABLE players."""
    out_set, status_map = set(), {}
    if not os.path.exists(injury_file):
        warn('INJURY', injury_file, 'file not found -> no injuries applied')
        return out_set, status_map
    relevant = set()
    if os.path.exists(bets_file):
        b = pd.read_csv(bets_file)
        b.columns = [c.strip().lower() for c in b.columns]
        for p in b.get('player', pd.Series(dtype=str)).dropna().astype(str):
            t = find_player_team(file_path, p)
            if t:
                relevant.add(standardize_team_code(t))
        for o in b.get('opponent', pd.Series(dtype=str)).dropna().astype(str):
            relevant.add(standardize_team_code(o))
    d = pd.read_csv(injury_file)
    d.columns = [str(c).strip().lower() for c in d.columns]
    p_col = next((c for c in d.columns if 'player' in c), None)
    t_col = next((c for c in d.columns if 'team' in c), None)
    s_col = next((c for c in d.columns if 'status' in c), None)
    i_col = next((c for c in d.columns if 'injury' in c), None)
    if not (p_col and s_col):
        warn('INJURY', injury_file, f'could not find player/status columns in {list(d.columns)}')
        return out_set, status_map
    print("\n--- INJURY REPORT ---")
    for _, r in d.iterrows():
        status = str(r[s_col]).strip().lower()
        t_code = standardize_team_code(str(r[t_col])) if t_col else None
        if relevant and t_code and t_code not in relevant:
            continue
        if 'probable' in status:
            continue
        if 'out for' in status or status.startswith('out') or 'suspend' in status or 'dnp' in status:
            label = 'OUT'
        elif 'doubtful' in status:
            label = 'DOUBTFUL'
        elif 'questionable' in status:
            label = 'QUESTIONABLE'
        else:
            continue
        raw_name = str(r[p_col]).strip()
        nk = norm_name(raw_name)
        if nk not in PLAYER_INDEX:
            close = difflib.get_close_matches(nk, list(PLAYER_INDEX), n=1, cutoff=0.85)
            if not close:
                warn('INJURY', raw_name, f'{label} but not found in the current-season workbook (ignored)')
                continue
            warn('INJURY', raw_name, f'fuzzy-matched to {PLAYER_INDEX[close[0]][0]}')
            nk = close[0]
        desc = str(r[i_col]) if i_col else ''
        treat_out = label in ('OUT', 'DOUBTFUL')
        if interactive and label in ('DOUBTFUL', 'QUESTIONABLE'):
            ans = input(f"  {PLAYER_INDEX[nk][0]} ({t_code}) is {label} ({desc}). Treat as OUT? [y/N]: ").strip().lower()
            treat_out = ans == 'y'
        status_map[nk] = (label, desc)
        if treat_out:
            out_set.add(nk)
        print(f"  {PLAYER_INDEX[nk][0]} ({t_code}): {label} ({desc}) -> {'OUT' if treat_out else 'plays'}")
    return out_set, status_map


def compute_injury_boost(team_name, player_name, stat_col, file_path, out_set, game_date):
    """Redistribute the production of missing teammates (>= 15 min, >= 3 games) over the healthy players.
    Games the teammate already missed recently are already in the rates, so they are not counted twice."""
    sheet = load_book(file_path).get(team_name)
    if sheet is None or not out_set:
        return 1.0, []
    played = sheet[(sheet['MIN_NUM'] >= MIN_MINUTES) & (sheet['Date_Parsed'] < game_date)]
    vals = stat_values(played, stat_col)
    if played.empty or vals is None:
        return 1.0, []
    played = played.assign(_v=vals.values).dropna(subset=['_v'])
    agg = played.groupby('_nk').agg(v=('_v', 'mean'), n=('_v', 'size'), m=('MIN_NUM', 'mean'))
    me = norm_name(player_name)
    recent = set(d for d in team_game_dates(file_path, team_name) if d < game_date)
    recent = set(sorted(recent)[-5:])
    vacated, counted = 0.0, []
    for nk in out_set:
        if nk == me or nk not in agg.index:
            continue
        row = agg.loc[nk]
        if row['n'] < 3 or row['m'] < 15.0:
            continue
        pl = played[played['_nk'] == nk]
        played_recent = pl['Date_Parsed'].dt.normalize().isin(recent).sum()
        missed_share = 1.0 - played_recent / max(len(recent), 1)
        eff = row['v'] * (1.0 - missed_share)
        if eff > 0:
            vacated += eff
            counted.append(PLAYER_INDEX.get(nk, (nk,))[0])
    if vacated <= 0:
        return 1.0, []
    healthy = agg[(~agg.index.isin(out_set)) & (agg['n'] >= 3)]
    total = healthy['v'].sum()
    if total <= 0:
        return 1.0, counted
    return float(np.clip(1.0 + INJURY_ABSORB * vacated / total, 1.0, INJURY_CAP)), counted


# ==========================================
# CALIBRATION (no look-ahead)
# ==========================================
def get_target_players_from_csv(csv_file=BETS_FILE):
    if not os.path.exists(csv_file):
        return set()
    b = pd.read_csv(csv_file)
    b.columns = [c.strip().lower() for c in b.columns]
    return {norm_name(p) for p in b.get('player', pd.Series(dtype=str)).dropna().astype(str)}


def compute_loss(params, dataset, stat_choice, use_location):
    w_ewma = float(np.clip(params[0], 0, 1))
    w_loc = float(np.clip(params[1], 0, 1)) if use_location else 0.0
    errors = []
    for _, g in dataset.groupby('_nk'):
        if len(g) < 6:
            continue
        g = g.sort_values('Date_Parsed')
        stat = stat_values(g, stat_choice)
        if stat is None:
            continue
        valid = stat.notna().values
        g, stat = g[valid], stat[valid]
        if len(g) < 6:
            continue
        stat, mins = stat.values.astype(float), g['MIN_NUM'].values.astype(float)
        rates = pd.Series(stat / mins)
        ewma = rates.ewm(span=5).mean().shift(1)                      # only games BEFORE the one predicted
        cum = rates.expanding().mean().shift(1)
        min_ewma = pd.Series(mins).ewm(span=5).mean().shift(1)         # projected, not actual, minutes
        home = pd.Series(~g['Opponent'].astype(str).str.contains('@').values)
        h_rate = rates.where(home).expanding().mean().shift(1)
        a_rate = rates.where(~home).expanding().mean().shift(1)
        for i in range(5, len(g)):
            pe, pc, pm = ewma.iloc[i], cum.iloc[i], min_ewma.iloc[i]
            if pd.isna(pe) or pd.isna(pc) or pd.isna(pm) or np.isnan(stat[i]):
                continue
            base = w_ewma * pe + (1 - w_ewma) * pc
            loc = h_rate.iloc[i] if home.iloc[i] else a_rate.iloc[i]
            loc = pc if pd.isna(loc) else loc
            pred = pm * (base * (1 - w_loc) + loc * w_loc)
            errors.append((pred - stat[i]) ** 2)
    return float(np.sqrt(np.mean(errors))) if errors else 9999.0


def run_dynamic_calibration(target_players):
    print(">> Calibrating w_ewma / w_loc (leak-free)...")
    default_loc = 0.25 if HAS_LOCATION else 0.0
    defaults = {s: {'w_ewma': 0.75, 'w_loc': default_loc} for s in ('PTS', 'REB', 'AST', 'PRA', 'TO')}
    frames = []
    for fp in (PRIOR_FILE, CURRENT_FILE):
        g = get_all_games(fp)
        if not g.empty:
            frames.append(g[g['_nk'].isin(target_players) & (g['MIN_NUM'] >= MIN_MINUTES)])
    if not frames:
        return defaults
    data = pd.concat(frames, ignore_index=True)
    if data.empty:
        return defaults
    result = {}
    for stat in ('PTS', 'REB', 'AST', 'PRA', 'TO'):
        result[stat] = dict(defaults[stat])
        try:
            if HAS_LOCATION:
                res = minimize(lambda p: compute_loss(p, data, stat, True), [0.75, 0.25], method='L-BFGS-B',
                               bounds=[(0.0, 0.95), (0.0, 0.5)])
                if res.success:
                    result[stat] = {'w_ewma': float(res.x[0]), 'w_loc': float(res.x[1])}
            else:
                res = minimize(lambda p: compute_loss([p[0], 0.0], data, stat, False), [0.75], method='L-BFGS-B',
                               bounds=[(0.0, 0.95)])
                if res.success:
                    result[stat] = {'w_ewma': float(res.x[0]), 'w_loc': 0.0}
        except Exception as e:
            warn('CALIBRATION', stat, f'failed ({e}); using defaults')
    print("   " + "; ".join(f"{s}: w_ewma={v['w_ewma']:.2f}, w_loc={v['w_loc']:.2f}" for s, v in result.items()))
    return result



# minutes model (unchanged)
def calculate_blowout_decay_minutes(base_min, is_b2b, vegas_spread):
    """Projected minutes. Both adjustments are fitted on the workbook (see the constants at the top):
    the original rule cut a 34-minute starter to 21 minutes at a 16.5-point spread (data: about 1.6 minutes lost)
    and took 1.8 minutes off for a back-to-back (data: no reduction)."""
    adjusted_min = base_min
    if is_b2b:
        adjusted_min -= B2B_MINUTES
    if vegas_spread is not None:
        adjusted_min *= 1.0 - BLOWOUT_FRAC_PER_POINT * max(abs(vegas_spread) - BLOWOUT_START, 0.0)
    return max(float(adjusted_min), 5.0)


# ==========================================
# SLATE VALIDATION
# ==========================================
def validate_slate(items):
    """A team plays one game per day: opponents must mirror each other, one side HOME, spreads of opposite sign."""
    reasons = {i: [] for i in range(len(items))}
    key = lambda it: (norm_text(it['team']), norm_text(it['opponent']))
    teams, opps = {}, {}
    for it in items:
        t, o = key(it)
        teams.setdefault(t, set()).add(o)
        opps.setdefault(o, set()).add(t)
    for i, it in enumerate(items):
        t, o = key(it)
        if t == o:
            reasons[i].append(f"team equals opponent ({it['team']})")
        if len(teams[t]) > 1:
            reasons[i].append(f"{it['team']} has several opponents in the file: {sorted(teams[t])}")
        if len(opps[o]) > 1:
            reasons[i].append(f"{it['opponent']} is the opponent of several teams: {sorted(opps[o])}")
        if o in teams and t not in teams[o]:
            reasons[i].append(f"{it['team']} vs {it['opponent']}, but {it['opponent']} is listed against {sorted(teams[o])}")
        for j, jt in enumerate(items):
            if j == i:
                continue
            t2, o2 = key(jt)
            if t2 == o and o2 == t:
                if jt['is_home'] == it['is_home']:
                    reasons[i].append(f"{it['team']} and {it['opponent']} are both listed as {'HOME' if it['is_home'] else 'AWAY'}")
                s1, s2 = it['spread'], jt['spread']
                if s1 not in (None, 0) and s2 not in (None, 0) and (s1 > 0) == (s2 > 0):
                    reasons[i].append(f"spreads {s1} / {s2} for {it['team']} / {it['opponent']} have the same sign")
    return {i: sorted(set(r)) for i, r in reasons.items() if r}


# ==========================================
# PROJECTION
# ==========================================
def classify(over_prob):
    under_prob = 100.0 - over_prob
    if over_prob >= BREAKEVEN + STRONG_MARGIN:
        return "STRONG OVER"
    if over_prob >= BREAKEVEN + LEAN_MARGIN:
        return "LEAN OVER"
    if under_prob >= BREAKEVEN + STRONG_MARGIN:
        return "STRONG UNDER"
    if under_prob >= BREAKEVEN + LEAN_MARGIN:
        return "LEAN UNDER"
    return "NEUTRAL"


def project_prop(item, ctx):
    team_name, player_name, stat_col = item['team'], item['player'], item['stat']
    line, opp, is_home, spread = item['line'], item['opponent'], item['is_home'], item['spread']
    game_date, tg = item['game_date'], ctx['toggles']
    params = ctx['params'].get(stat_col, {'w_ewma': 0.75, 'w_loc': 0.25 if HAS_LOCATION else 0.0})
    w_ewma = params['w_ewma']
    w_loc = params['w_loc'] if HAS_LOCATION else 0.0

    sheet = load_book(CURRENT_FILE)[team_name]
    pdf = sheet[(sheet['_nk'] == norm_name(player_name)) & (sheet['Date_Parsed'] < game_date)].sort_values('Date_Parsed')
    played = pdf[pdf['MIN_NUM'] >= MIN_MINUTES].copy()
    if played.empty:
        all_rows = sheet[sheet['_nk'] == norm_name(player_name)]
        n_all, n_before = len(all_rows), len(pdf)
        first = all_rows['Date_Parsed'].min()
        if n_all == 0:
            why = f"the player has no rows on the '{team_name}' sheet"
        elif n_before == 0:
            why = (f"all {n_all} of the player's games are ON or AFTER the game date {game_date.date()} "
                   f"(first game: {first.date() if pd.notna(first) else 'unknown'}) - check --date / the date column")
        else:
            why = f"{n_before} games before {game_date.date()}, but none with >= {MIN_MINUTES:.0f} minutes"
        return None, why
    vals = stat_values(played, stat_col)
    if vals is None:
        return None, f'stat column for {stat_col} not found'
    played['STAT_VAL'] = vals.values
    played = played.dropna(subset=['STAT_VAL'])
    if played.empty:
        return None, 'no valid stat values'
    played['RATE'] = played['STAT_VAL'] / played['MIN_NUM']
    n_games = len(played)

    # ---- schedule context (team schedule vs. game date) ----
    team_dates = team_game_dates(CURRENT_FILE, team_name)
    is_b2b = detect_back_to_back(team_dates, game_date)

    # ---- baseline per-minute rate ----
    ewma_rate = played['RATE'].ewm(span=5).mean().iloc[-1]
    season_rate = played['RATE'].mean()
    base_rate = w_ewma * ewma_rate + (1.0 - w_ewma) * season_rate
    prior, prior_min, prior_games = get_prior_season_baseline(player_name, stat_col)
    prior_w = 0.0
    if prior is not None:
        # Evidence in MINUTES: this season's minutes vs. last season's minutes, capped at PRIOR_K games' worth.
        # With a full prior season this equals n/(n+PRIOR_K); with a thin one (injuries) last season still counts,
        # proportionally, instead of being thrown away below 15 games.
        e_cur = float(played['MIN_NUM'].sum())
        e_pri = min(prior_min, PRIOR_K * float(played['MIN_NUM'].mean()))
        prior_w = e_pri / (e_cur + e_pri)
        base_rate = (1.0 - prior_w) * base_rate + prior_w * prior
    inj_mult, inj_names = compute_injury_boost(team_name, player_name, stat_col, CURRENT_FILE, ctx['out_set'], game_date)
    base_rate *= inj_mult

    # ---- minutes ----
    projected_minutes = calculate_blowout_decay_minutes(played['MIN_NUM'].ewm(span=5).mean().iloc[-1], is_b2b, spread)

    # ---- location (only if the data has it) ----
    if HAS_LOCATION and w_loc > 0:
        home_mask = ~played['Opponent'].astype(str).str.contains('@')
        sel = played[home_mask == is_home]
        n_loc = len(sel)
        loc_rate = (n_loc * sel['RATE'].mean() + LOC_SHRINK_K * base_rate) / (n_loc + LOC_SHRINK_K) if n_loc else base_rate
        final_rate = base_rate * (1.0 - w_loc) + loc_rate * w_loc
    else:
        final_rate = base_rate
    expected = projected_minutes * final_rate

    # ---- head to head (small weight, needs games) ----
    h2h = played[played['_opp'] == norm_text(opp)]
    if len(h2h) > 0:
        w_h2h = min(0.05 * len(h2h), H2H_MAX_WEIGHT)
        expected = expected * (1.0 - w_h2h) + h2h['STAT_VAL'].mean() * w_h2h
    expected_raw = expected * STAT_SCALE.get(stat_col, 1.0)

    # ---- opponent / situation adjustments ----
    pos = POSITION_MAP.get(norm_name(player_name), 'G')
    league = ctx['league']
    poss_mode = league['mode'] == 'possession'
    if stat_col == 'TO':
        rank_basis = 'turnovers forced / 100 poss' if poss_mode else 'turnovers forced / min'
        opp_rank, opp_twoway_adj = get_turnover_forcing_adjustment(opp, ctx['to_ranks'], ctx['opp_shrink'])
        contest_adj = 1.0                                   # shot contest is a scoring factor
    else:
        rank_basis = 'DRtg (pts / 100 poss)' if poss_mode else 'points allowed / min'
        opp_rank, opp_twoway_adj = get_opponent_two_way_adjustment(opp, ctx['def_ranks'], ctx['off_ranks'], ctx['opp_shrink'])
        if poss_mode:
            contest_adj = 1.0                               # same information as DRtg - merged to avoid double counting
        else:
            contest_adj = get_shot_contest_adjustment(CURRENT_FILE, opp, ctx['opp_shrink']) if tg['shot_contest'] else 1.0
    def_adj = get_position_specific_opponent_context(CURRENT_FILE, opp, stat_col, pos, player_name, pace_neutral=poss_mode)
    if poss_mode:
        pace_adj, exp_pace, own_pace = get_possession_pace_adjustment(team_name, opp, played, league, ctx['opp_shrink'],
                                                                      item.get('total'), ctx['league_total'])
    else:
        pace_adj, exp_pace, own_pace = get_pace_adjustment(item.get('total'), ctx['league_total']), None, None
    opp_drtg, opp_ortg = league['ratings'].get(norm_text(opp), (None, None))
    jet_dir, jet_adj = calculate_jet_lag_factor(team_name, opp, played, is_home, game_date) if tg['jet_lag'] else ("OFF", 1.0)
    fat_status, fat_adj = calculate_cumulative_fatigue(team_dates, game_date) if tg['fatigue'] else ("OFF", 1.0)
    volatility = calculate_usage_volatility(played) if tg['volatility'] else 1.0
    epm_factor = get_player_epm_factor(player_name, ctx['epm']) if tg['epm'] else 1.0
    unified_adj, dampened = compute_unified_adjustment(def_adj, pace_adj, opp_twoway_adj, jet_adj, fat_adj, contest_adj)
    final = expected_raw * unified_adj * epm_factor

    # ---- probability (negative binomial; width includes projection error) ----
    stat_std = played['STAT_VAL'].std()
    if pd.isna(stat_std) or n_games < 3:
        stat_std = 0.35 * max(final, 1.0)
    stat_std *= volatility
    mu = max(float(final), 0.1)
    variance = max(stat_std ** 2, mu * 1.1) + (PROJ_ERR_FRAC * mu) ** 2
    p_nb = float(np.clip(mu / variance, 0.01, 0.99))
    n_nb = mu * p_nb / (1.0 - p_nb)
    if float(line).is_integer():
        p_push = nbinom.pmf(int(line), n_nb, p_nb)
        p_over = (1.0 - nbinom.cdf(int(line), n_nb, p_nb)) / max(1.0 - p_push, 1e-9)
    else:
        p_over = 1.0 - nbinom.cdf(int(np.floor(line)), n_nb, p_nb)
    over_prob = float(np.clip(p_over * 100.0, PROB_CLIP[0], PROB_CLIP[1]))
    verdict = classify(over_prob)

    status_label, status_desc = ctx['status_map'].get(norm_name(player_name), ('ACTIVE', ''))
    metrics = {
        'Opponent': opp, 'Location': 'HOME' if is_home else 'AWAY', 'Stat / Line': f"{stat_col} @ {line}",
        'B2B Status': 'YES' if is_b2b else 'NO', 'Vegas Spread': spread if spread is not None else 'N/A',
        'Proj MIN': round(projected_minutes, 1),
        'Injury Status': f"{status_label} ({status_desc})" if status_desc else status_label,
        'Slate Check': item.get('slate_check', 'OK'),
        'Games Used': n_games,
        'Prior Season (games / weight)': f"{prior_games} g / {prior_w:.0%}" if prior is not None else 'none',
        'Ratings Mode': league['mode'] + (' (OREB estimated)' if poss_mode and league['oreb_estimated'] else ''),
        'Opp Def Rank (1-30)': opp_rank, 'Opp Rank Basis': rank_basis,
        'Opp DRtg / ORtg': f"{opp_drtg:.1f} / {opp_ortg:.1f}" if opp_drtg is not None else 'n/a',
        'Pace: tonight est. / own games': f"{exp_pace:.1f} / {own_pace:.1f}" if exp_pace is not None else 'n/a',
        'Opp Two-Way Adj': f"{opp_twoway_adj:.3f}x", 'Pos Defense Adj': f"{def_adj:.3f}x",
        'Shot Contest Adj': f"{contest_adj:.3f}x", 'Pace Adj': f"{pace_adj:.3f}x",
        'Jet Lag Direction': jet_dir, 'Jet Lag Multiplier': f"{jet_adj:.3f}x",
        'Fatigue Status': fat_status, 'Fatigue Adj': f"{fat_adj:.3f}x",
        'Injury Multiplier': f"{inj_mult:.3f}x",
        'Teammates Out': ', '.join(inj_names[:4]) if inj_names else 'none counted',
        'Usage Volatility': f"{volatility:.3f}x (width)", 'Player EPM Factor': f"{epm_factor:.3f}x",
        'Filter Dampening': 'ACTIVE (x0.75)' if dampened else 'None',
        'Proj Stat (Base)': round(expected_raw, 1),
        'Proj Stat (Unified Adj)': f"{unified_adj:.3f}x",
        'Proj Stat (Final)': round(final, 1),
        'Diff vs Line': round(final - line, 1),
        'Over Prob (%)': f"{over_prob:.1f}%",
        'Verdict': verdict,
    }
    context_keys = ['Games Used', 'Prior Season (games / weight)', 'Ratings Mode', 'Opp Def Rank (1-30)', 'Opp Rank Basis',
                    'Opp DRtg / ORtg', 'Pace: tonight est. / own games', 'Jet Lag Direction', 'Fatigue Status', 'Teammates Out']
    mult_keys = ['Opp Two-Way Adj', 'Pos Defense Adj', 'Shot Contest Adj', 'Pace Adj', 'Jet Lag Multiplier', 'Fatigue Adj', 'Player EPM Factor']
    other_keys = ['Injury Multiplier', 'Usage Volatility', 'Filter Dampening']
    sh = ctx['opp_shrink']
    notes = {
        'Games Used': "this season's games with >= 10 minutes behind the player's rate",
        'Prior Season (games / weight)': "last season's games, and the weight its per-minute rate got in the base rate (by minutes of evidence)",
        'Ratings Mode': "possession = ORtg/DRtg per 100 possessions; legacy = points per minute",
        'Opp Def Rank (1-30)': f"30 = weakest defense / forces the most turnovers; input of 'Opp Two-Way Adj'",
        'Opp Rank Basis': "what the rank is measured in",
        'Opp DRtg / ORtg': "opponent points allowed / scored per 100 possessions (information, input of the rank)",
        'Pace: tonight est. / own games': "possessions per 48 min: tonight (both teams) vs. the player's own games; input of 'Pace Adj'",
        'Jet Lag Direction': "travel since the previous game; input of 'Jet Lag Multiplier'",
        'Fatigue Status': "3-in-4 / 4-in-6 flag; input of 'Fatigue Adj'",
        'Teammates Out': "missing teammates whose production was redistributed; input of 'Injury Multiplier'",
        'Opp Two-Way Adj': f"from the opponent's defense/offense ranks, scaled by the early-season shrink ({sh:.2f})",
        'Pos Defense Adj': f"how {pos}-position players produce per minute vs. this opponent (pace-neutral), shrunk for small samples",
        'Shot Contest Adj': "merged into the defense rank in possession mode (so 1.000x)" if poss_mode else "points per minute the opponent allows vs. the league",
        'Pace Adj': f"1 + (tonight pace / own-games pace - 1) x {PACE_ELASTICITY} x shrink {sh:.2f}",
        'Jet Lag Multiplier': "needs home/away info in the game logs (1.000x without it)",
        'Fatigue Adj': f"penalty strength {FATIGUE_STRENGTH:g} (0 = flag only, no penalty)",
        'Player EPM Factor': "1 + 0.01 x EPM, clipped 0.90-1.12 (1.000x without an EPM file)",
        'Injury Multiplier': f"NOT in the product above: teammates' production redistributed (absorb {INJURY_ABSORB:.0%}, cap {INJURY_CAP}); already inside 'Proj Stat (Base)'",
        'Usage Volatility': "NOT a projection multiplier: minutes variability widens/narrows the probability distribution only",
        'Filter Dampening': "x0.75 on the combined multiplier when 4+ negative factors would stack",
        'Proj Stat (Base)': "minutes x per-minute rate (this season + last season + injuries), before the multipliers",
        'Proj Stat (Unified Adj)': "product of the weighted multipliers above, clipped 0.78 - 1.28",
        'Proj Stat (Final)': "Base x Unified x EPM",
        'Over Prob (%)': "negative-binomial distribution around the final projection (width includes projection error)",
    }
    log = {'game_date': game_date.date().isoformat(), 'player': player_name, 'team': team_name, 'opponent': opp,
           'stat': stat_col, 'line': line, 'proj_final': round(final, 2), 'proj_base': round(expected_raw, 2),
           'unified_adj': round(unified_adj, 4), 'proj_min': round(projected_minutes, 1),
           'over_prob': round(over_prob, 1), 'verdict': verdict, 'injury_mult': round(inj_mult, 3),
           'b2b': int(is_b2b), 'games_used': n_games, 'ratings_mode': league['mode'],
           'dist_mu': round(mu, 3), 'dist_var': round(variance, 3)}
    return {'Player': player_name, 'Team': team_name, 'metrics': metrics, 'context_keys': context_keys, 'mult_keys': mult_keys,
            'other_keys': other_keys, 'notes': notes, 'log': log}, None


# ==========================================
# GAME MODEL: predicted score, total and winner
# ==========================================
def build_game_model(file_path):
    """Team ratings (points per 100 possessions), pace and home advantage from the games BEFORE the game date."""
    tg, oreb_est = build_team_game_table(file_path)
    if tg is None or tg.empty:
        return None
    agg = tg.groupby('t').agg(pts=('pts', 'sum'), poss=('poss', 'sum'), o_pts=('o_pts', 'sum'), o_poss=('o_poss', 'sum'),
                              pace=('pace', 'mean'), n=('pace', 'size'))
    ortg, drtg = 100.0 * agg['pts'] / agg['poss'], 100.0 * agg['o_pts'] / agg['o_poss']
    hca = HOME_ADV_POINTS
    if HAS_LOCATION and (~tg['away']).sum() >= 20:
        home = tg[~tg['away']]
        data_hca = float((home['pts'] - home['o_pts']).mean())
        hca = (len(home) * data_hca + HOME_ADV_PRIOR_GAMES * HOME_ADV_POINTS) / (len(home) + HOME_ADV_PRIOR_GAMES)
    return {'teams': {t: {'ortg': float(ortg[t]), 'drtg': float(drtg[t]), 'pace': float(agg['pace'][t]), 'n': int(agg['n'][t])} for t in agg.index},
            'league_rating': float(100.0 * tg['pts'].sum() / tg['poss'].sum()), 'league_pace': float(tg['pace'].mean()),
            'hca': float(hca), 'oreb_estimated': oreb_est, 'n_games': int(len(tg) // 2)}


def team_vacated_points(file_path, team_name, out_set, game_date):
    """Points per game of the team's missing players (>= 15 min, >= 3 games), not counting games already missed recently."""
    sheet = load_book(file_path).get(team_name)
    if sheet is None or not out_set:
        return 0.0, []
    played = sheet[(sheet['MIN_NUM'] >= MIN_MINUTES) & (sheet['Date_Parsed'] < game_date)]
    vals = stat_values(played, 'PTS')
    if played.empty or vals is None:
        return 0.0, []
    played = played.assign(_v=vals.values).dropna(subset=['_v'])
    agg = played.groupby('_nk').agg(v=('_v', 'mean'), n=('_v', 'size'), m=('MIN_NUM', 'mean'))
    recent = set(sorted(d for d in team_game_dates(file_path, team_name) if d < game_date)[-5:])
    total, names = 0.0, []
    for nk in out_set:
        if nk not in agg.index or agg.loc[nk, 'n'] < 3 or agg.loc[nk, 'm'] < 15.0:
            continue
        pl = played[played['_nk'] == nk]
        missed = 1.0 - pl['Date_Parsed'].dt.normalize().isin(recent).sum() / max(len(recent), 1)
        eff = float(agg.loc[nk, 'v']) * (1.0 - missed)
        if eff > 0:
            total += eff
            names.append(PLAYER_INDEX.get(nk, (nk,))[0])
    return total, names


def predict_game(home_team, away_team, gm, game_date, out_set=None, market_spread=None, market_total=None, file_path=None):
    """home_team / away_team are sheet names. market_spread is the HOME team's spread (negative = home favoured)."""
    from scipy.stats import norm
    file_path = file_path or CURRENT_FILE
    th, ta = gm['teams'].get(norm_text(home_team)), gm['teams'].get(norm_text(away_team))
    if th is None or ta is None:
        return None
    L, Lp, K = gm['league_rating'], gm['league_pace'], GAME_RATING_K
    sh = lambda x, n, base: base + (x - base) * n / (n + K)
    h_off, h_def = sh(th['ortg'], th['n'], L), sh(th['drtg'], th['n'], L)
    a_off, a_def = sh(ta['ortg'], ta['n'], L), sh(ta['drtg'], ta['n'], L)
    pace = (sh(th['pace'], th['n'], Lp) + sh(ta['pace'], ta['n'], Lp)) / 2.0
    out_set = out_set or set()
    inj_h, names_h = team_vacated_points(file_path, home_team, out_set, game_date)
    inj_a, names_a = team_vacated_points(file_path, away_team, out_set, game_date)
    loss_h, loss_a = GAME_INJURY_LOSS * inj_h, GAME_INJURY_LOSS * inj_a
    pts_h = pace / 100.0 * (h_off + a_def - L) + gm['hca'] / 2.0 - loss_h
    pts_a = pace / 100.0 * (a_off + h_def - L) - gm['hca'] / 2.0 - loss_a
    total, margin = pts_h + pts_a, pts_h - pts_a
    mg = max(min(th['n'], ta['n']), 1)
    margin_sd = float(np.sqrt(MARGIN_SD ** 2 + MARGIN_SD_EARLY ** 2 / mg))
    total_sd = float(np.sqrt(TOTAL_SD ** 2 + TOTAL_SD_EARLY ** 2 / mg))
    out = {'home': home_team, 'away': away_team, 'pts_home': pts_h, 'pts_away': pts_a, 'total': total, 'margin': margin,
           'p_home': float(norm.cdf(margin / margin_sd)), 'margin_sd': margin_sd, 'total_sd': total_sd, 'pace': pace, 'hca': gm['hca'], 'loss_home': loss_h, 'loss_away': loss_a,
           'out_home': ', '.join(names_h), 'out_away': ', '.join(names_a), 'min_games': min(th['n'], ta['n']),
           'mkt_spread': market_spread, 'mkt_total': market_total, 'p_over': None, 'p_cover_home': None}
    out['winner'] = home_team if margin >= 0 else away_team
    out['win_prob'] = max(out['p_home'], 1 - out['p_home'])
    if market_total is not None:
        out['p_over'] = float(1.0 - norm.cdf((market_total - total) / total_sd))
    if market_spread is not None:
        out['p_cover_home'] = float(norm.cdf((margin + market_spread) / margin_sd))
    return out


def derive_games(items, skip_idx):
    """One game per pair of teams found in daily_bets.csv (or games.csv if it exists). Spread is the HOME team's."""
    games = {}
    if os.path.exists('games.csv'):
        g = pd.read_csv('games.csv')
        g.columns = [c.strip().lower() for c in g.columns]
        teams = list(load_book(CURRENT_FILE))
        for _, r in g.iterrows():
            h, a = resolve_team(str(r.get('home')), teams), resolve_team(str(r.get('away')), teams)
            if h is None or a is None:
                warn('GAMES', f"{r.get('home')} vs {r.get('away')}", 'team not recognised in games.csv (skipped)')
                continue
            sp, tt = pd.to_numeric(r.get('spread'), errors='coerce'), pd.to_numeric(r.get('total'), errors='coerce')
            gd = parse_game_date(r.get('date')) if 'date' in g.columns else pd.NaT
            games[frozenset((norm_text(h), norm_text(a)))] = {'home': h, 'away': a, 'spreads': [] if pd.isna(sp) else [float(sp)],
                                                            'totals': [] if pd.isna(tt) else [float(tt)], 'date': None if pd.isna(gd) else gd.normalize()}
        return list(games.values())
    for i, it in enumerate(items):
        if i in skip_idx:
            continue
        t, o = it['team'], it['opponent']
        g = games.setdefault(frozenset((norm_text(t), norm_text(o))),
                             {'home': t if it['is_home'] else o, 'away': o if it['is_home'] else t, 'spreads': [], 'totals': [], 'date': it['game_date']})
        if it['spread'] is not None:
            g['spreads'].append(it['spread'] if it['is_home'] else -it['spread'])
        if it['total'] is not None:
            g['totals'].append(it['total'])
    return list(games.values())


def predict_slate_games(items, skip_idx, gm, default_date, out_set):
    res = []
    for g in derive_games(items, skip_idx):
        sp = float(np.median(g['spreads'])) if g['spreads'] else None
        tt = float(np.median(g['totals'])) if g['totals'] else None
        gd = g['date'] if g.get('date') is not None else default_date
        r = predict_game(g['home'], g['away'], gm, gd, out_set, sp, tt)
        if r is None:
            warn('GAMES', f"{g['home']} vs {g['away']}", 'a team has no data in the workbook (skipped)')
            continue
        r['game_date'] = gd
        res.append(r)
    return res


def append_games_log(games):
    if not games:
        return
    rows = pd.DataFrame([{'game_date': g['game_date'].date().isoformat(), 'home': g['home'], 'away': g['away'],
                          'pred_home': round(g['pts_home'], 2), 'pred_away': round(g['pts_away'], 2), 'pred_total': round(g['total'], 2),
                          'pred_margin': round(g['margin'], 2), 'p_home': round(g['p_home'], 4), 'mkt_spread': g['mkt_spread'],
                          'mkt_total': g['mkt_total'], 'p_over': g['p_over'], 'p_cover_home': g['p_cover_home'], 'hca': round(g['hca'], 2),
                          'min_games': g['min_games'], 'margin_sd': round(g['margin_sd'], 2), 'total_sd': round(g['total_sd'], 2)} for g in games])
    if os.path.exists(GAMES_LOG):
        old = pd.read_csv(GAMES_LOG)
        keys = set(zip(rows['game_date'], rows['home'], rows['away']))
        old = old[[k not in keys for k in zip(old['game_date'].astype(str), old['home'], old['away'])]]
        rows = pd.concat([old, rows], ignore_index=True)
    rows.to_csv(GAMES_LOG, index=False)
    print(f">> Logged {len(games)} game predictions to '{GAMES_LOG}'.")


def team_game_points(file_path):
    g = get_all_games(file_path)
    if g.empty:
        return pd.DataFrame()
    t = g.assign(_t=g['_team'].map(norm_text), _d=g['Date_Parsed'].dt.normalize()).groupby(['_t', '_d'], as_index=False).agg(
        opp=('_opp', 'first'), pts=('PTS', lambda s: pd.to_numeric(s, errors='coerce').sum()))
    return t


def evaluate_games():
    from scipy.stats import norm
    if not os.path.exists(GAMES_LOG):
        return
    log = pd.read_csv(GAMES_LOG)
    pts = team_game_points(CURRENT_FILE)
    if pts.empty:
        return
    rows = []
    for _, r in log.iterrows():
        gd = pd.Timestamp(r['game_date'])
        h, a = norm_text(r['home']), norm_text(r['away'])
        ph = pts[(pts['_t'] == h) & (pts['opp'] == a) & ((pts['_d'] - gd).abs() <= pd.Timedelta(days=2))]
        pa = pts[(pts['_t'] == a) & (pts['opp'] == h) & ((pts['_d'] - gd).abs() <= pd.Timedelta(days=2))]
        if ph.empty or pa.empty:
            continue
        rows.append({**r.to_dict(), 'act_home': float(ph['pts'].iloc[0]), 'act_away': float(pa['pts'].iloc[0])})
    if not rows:
        print(f"\nGames: {len(log)} logged, none played yet (or not in the workbook).")
        return
    d = pd.DataFrame(rows)
    d['act_total'], d['act_margin'] = d['act_home'] + d['act_away'], d['act_home'] - d['act_away']
    d.to_csv('games_log_evaluated.csv', index=False)
    print(f"\nGames: {len(log)} logged, {len(d)} with a final score")
    print(f"  total: MAE {(d['pred_total'] - d['act_total']).abs().mean():.1f}, bias {(d['pred_total'] - d['act_total']).mean():+.1f}  |  "
          f"margin: MAE {(d['pred_margin'] - d['act_margin']).abs().mean():.1f}")
    dec = d[d['act_margin'] != 0]
    print(f"  winner picked correctly: {((dec['pred_margin'] > 0) == (dec['act_margin'] > 0)).mean():.1%} of {len(dec)} games; "
          f"Brier of the win probability {((dec['p_home'] - (dec['act_margin'] > 0).astype(float)) ** 2).mean():.3f} (0.25 = coin flip)")
    mt = d.dropna(subset=['mkt_total'])
    mt = mt[mt['act_total'] != mt['mkt_total']]
    if len(mt):
        side_over = mt['pred_total'] > mt['mkt_total']
        print(f"  vs market total: model OVER/UNDER side right {(side_over == (mt['act_total'] > mt['mkt_total'])).mean():.1%} of {len(mt)} (break-even {BREAKEVEN:.1f}%)")
    ms = d.dropna(subset=['mkt_spread'])
    ms = ms[(ms['act_margin'] + ms['mkt_spread']) != 0]
    if len(ms):
        side_home = (ms['pred_margin'] + ms['mkt_spread']) > 0
        print(f"  vs market spread: model side covers {(side_home == ((ms['act_margin'] + ms['mkt_spread']) > 0)).mean():.1%} of {len(ms)} (break-even {BREAKEVEN:.1f}%)")


# ==========================================
# RESULTS LOG + EVALUATION
# ==========================================
def append_prediction_log(results):
    rows = pd.DataFrame([r['log'] for r in results])
    if rows.empty:
        return
    if os.path.exists(LOG_FILE):
        old = pd.read_csv(LOG_FILE)
        keys = set(zip(rows['game_date'], rows['player'], rows['stat']))
        old = old[[k not in keys for k in zip(old['game_date'].astype(str), old['player'], old['stat'])]]
        rows = pd.concat([old, rows], ignore_index=True)
    rows.to_csv(LOG_FILE, index=False)
    print(f">> Logged {len(results)} predictions to '{LOG_FILE}'.")


def evaluate_log():
    if not os.path.exists(LOG_FILE):
        print(f"No '{LOG_FILE}' yet - run the predictions first.")
        return
    log = pd.read_csv(LOG_FILE)
    games = get_all_games(CURRENT_FILE)
    if games.empty:
        print("Current-season workbook not found.")
        return
    actual, actual_dates = [], []
    gdates = games['Date_Parsed'].dt.normalize()
    for _, r in log.iterrows():
        gd = pd.Timestamp(r['game_date'])
        pl = games[(games['_nk'] == norm_name(r['player'])) & (games['MIN_NUM'] >= MIN_MINUTES)]
        g = pl[gdates.loc[pl.index] == gd]
        if g.empty:
            # the logged date can differ from the US game date (e.g. the predictor was run after midnight in Europe):
            # take the game against the same opponent within 2 days
            near = pl[(pl['_opp'] == norm_text(r['opponent'])) & ((gdates.loc[pl.index] - gd).abs() <= pd.Timedelta(days=2))]
            if not near.empty:
                g = near.iloc[[int((gdates.loc[near.index] - gd).abs().values.argmin())]]
        v = stat_values(g, r['stat']) if not g.empty else None
        ok = v is not None and len(v) and pd.notna(v.iloc[0])
        actual.append(float(v.iloc[0]) if ok else np.nan)
        actual_dates.append(gdates.loc[g.index[0]].date().isoformat() if ok else '')
    log['actual'] = actual
    log['actual_date'] = actual_dates
    done = log.dropna(subset=['actual']).copy()
    done['outcome'] = np.where(done['actual'] > done['line'], 'OVER', np.where(done['actual'] < done['line'], 'UNDER', 'PUSH'))
    done.to_csv('predictions_log_evaluated.csv', index=False)
    print(f"Predictions logged: {len(log)}; with a result (player played >= {MIN_MINUTES:.0f} min): {len(done)}")
    if done.empty:
        return
    print(f"Mean error (projection - actual): {(done['proj_final'] - done['actual']).mean():+.2f}; "
          f"MAE: {(done['proj_final'] - done['actual']).abs().mean():.2f}")
    if 'ratings_mode' in done.columns and done['ratings_mode'].nunique() > 1:
        done['_err'] = (done['proj_final'] - done['actual']).abs()
        print("\nBy ratings mode (MAE of the projection):")
        print(done.groupby('ratings_mode')['_err'].agg(['size', 'mean']).round(2).to_string())
    lean = done[(done['verdict'] != 'NEUTRAL') & (done['outcome'] != 'PUSH')].copy()
    if len(lean):
        side = np.where(lean['verdict'].str.contains('OVER'), 'OVER', 'UNDER')
        print(f"Hit rate of non-neutral verdicts: {(side == lean['outcome']).mean():.1%} on {len(lean)} bets "
              f"(break-even at -110 is {BREAKEVEN:.1f}%)")
    nz = done[done['outcome'] != 'PUSH'].copy()
    if len(nz) >= 10:
        nz['bin'] = pd.cut(nz['over_prob'], [0, 35, 45, 55, 65, 100])
        cal = nz.groupby('bin', observed=True).agg(n=('over_prob', 'size'), predicted=('over_prob', 'mean'),
                                                   actual_over=('outcome', lambda s: (s == 'OVER').mean() * 100))
        print("\nCalibration (predicted vs actual over rate, %):")
        print(cal.round(1).to_string())


# ==========================================
# REPORT
# ==========================================
def lean_strength(p_pct):
    m = p_pct - BREAKEVEN
    return 'STRONG' if m >= STRONG_MARGIN else ('LEAN' if m >= LEAN_MARGIN else 'no edge')


def write_games_sheet(wb, games):
    ws = wb.create_sheet('Games', 1)
    fh = PatternFill(start_color="1F4E78", fill_type="solid")
    fb = Font(name="Arial", size=9, bold=True, color="FFFFFF")
    fr = Font(name="Arial", size=9)
    thin = Side(style='thin', color='D3D3D3')
    cols = ['Date', 'Away', 'Home', 'Pred away', 'Pred home', 'Pred total', 'Market total', 'Total edge', 'Total lean', 'P(over) %',
            'Pred margin (home)', 'Market spread (home)', 'Spread edge', 'Spread lean', 'P(home covers) %', 'Winner', 'Win prob %',
            'Pace', 'Missing: home / away']
    ws['A1'] = f"Game predictions ({len(games)} games)"
    ws['A1'].font = Font(name="Arial", size=13, bold=True, color="1F4E78")
    ws['A2'] = (f"Score = pace x (own offense + opponent defense - league) per 100 possessions, home court {games[0]['hca']:+.1f} pts, "
                f"missing players cost {GAME_INJURY_LOSS:.0%} of their PPG; ratings shrunk toward the league early in the season. "
                f"Uncertainty: margin sd = sqrt({MARGIN_SD:g}^2 + {MARGIN_SD_EARLY:g}^2/games), total sd = sqrt({TOTAL_SD:g}^2 + {TOTAL_SD_EARLY:g}^2/games) (assumptions). Edges are vs the market numbers you gave; "
                f"break-even at -110 is {BREAKEVEN}%.  ⚠ = the model differs from the market by 6+ points of spread or 8+ of total: "
                f"on a thin early-season sample that is more likely model error than market error.") if games else ''
    ws['A2'].font = Font(name="Arial", size=8, italic=True, color="595959")
    for j, c in enumerate(cols, start=1):
        cell = ws.cell(row=4, column=j, value=c)
        cell.fill, cell.font = fh, fb
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, g in enumerate(sorted(games, key=lambda x: (x['game_date'], -x['win_prob'])), start=5):
        tl = ''
        if g['p_over'] is not None:
            side = 'OVER' if g['p_over'] >= 0.5 else 'UNDER'
            tl = f"{side} ({lean_strength(100 * max(g['p_over'], 1 - g['p_over']))})" + (' ⚠ large gap' if abs(g['total'] - g['mkt_total']) >= 8 else '')
        sl = ''
        if g['p_cover_home'] is not None:
            side = g['home'] if g['p_cover_home'] >= 0.5 else g['away']
            sl = f"{side} ({lean_strength(100 * max(g['p_cover_home'], 1 - g['p_cover_home']))})" + (' ⚠ large gap' if abs(g['margin'] + g['mkt_spread']) >= 6 else '')
        vals = [g['game_date'].date().isoformat(), g['away'], g['home'], g['pts_away'], g['pts_home'], g['total'], g['mkt_total'],
                None if g['mkt_total'] is None else g['total'] - g['mkt_total'], tl,
                None if g['p_over'] is None else 100 * g['p_over'], g['margin'], g['mkt_spread'],
                None if g['mkt_spread'] is None else g['margin'] + g['mkt_spread'], sl,
                None if g['p_cover_home'] is None else 100 * g['p_cover_home'], g['winner'], 100 * g['win_prob'], g['pace'],
                f"{g['out_home'] or '-'} / {g['out_away'] or '-'}"]
        for j, v in enumerate(vals, start=1):
            cell = ws.cell(row=i, column=j, value=(round(float(v), 1) if isinstance(v, (float, np.floating)) else v))
            cell.font = fr
            cell.alignment = Alignment(horizontal='left' if j in (2, 3, 9, 14, 16, 19) else 'center')
            cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)
    last = 4 + len(games)
    if games:
        ws.conditional_formatting.add(f'Q5:Q{last}', DataBarRule(start_type='num', start_value=50, end_type='num', end_value=100, color='5B9BD5', showValue=True))
        ws.conditional_formatting.add(f'H5:H{last}', ColorScaleRule(start_type='min', start_color='F8696B', mid_type='num', mid_value=0, mid_color='FFFFFF', end_type='max', end_color='63BE7B'))
        ws.conditional_formatting.add(f'M5:M{last}', ColorScaleRule(start_type='min', start_color='F8696B', mid_type='num', mid_value=0, mid_color='FFFFFF', end_type='max', end_color='63BE7B'))
    for col, w in zip('ABCDEFGHIJKLMNOPQRS', (11, 24, 24, 10, 10, 10, 10, 9, 24, 9, 11, 11, 9, 34, 11, 24, 10, 8, 40)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'D5'


def write_report(results, warnings_list, games=None):
    output_excel = OUTPUT_FILE
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Unified Report"

    fill_header = PatternFill(start_color="1F4E78", fill_type="solid")
    fill_sec_1 = PatternFill(start_color="D9E1F2", fill_type="solid")
    fill_sec_2 = PatternFill(start_color="E2EFDA", fill_type="solid")
    fill_sec_3 = PatternFill(start_color="FFF2CC", fill_type="solid")
    fill_ctx = PatternFill(start_color="EDEDED", fill_type="solid")
    fill_other = PatternFill(start_color="FCE4D6", fill_type="solid")
    font_note = Font(name="Arial", size=8, italic=True, color="595959")
    fill_verdict = PatternFill(start_color="276A3C", fill_type="solid")
    
    font_bold_white = Font(name="Arial", size=9, bold=True, color="FFFFFF")
    font_section_header = Font(name="Arial", size=8.5, bold=True, color="1F4E78")
    font_regular = Font(name="Arial", size=9)
    font_bold = Font(name="Arial", size=9, bold=True)
    
    thin_gray, med_border = Side(style='thin', color='D3D3D3'), Side(style='medium', color='1F4E78')
    fill_over, fill_under, fill_neutral = PatternFill(start_color="D4EDDA", fill_type="solid"), PatternFill(start_color="F8D7DA", fill_type="solid"), PatternFill(start_color="FFF3CD", fill_type="solid")

    current_row = 1
    for res in results:
        header_row_idx = current_row
        ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=3)
        top_cell = ws.cell(row=current_row, column=1, value=f"{res['Player']} ({res['Team']})")
        top_cell.font, top_cell.fill, top_cell.alignment = Font(name="Arial", size=10, bold=True, color="FFFFFF"), fill_header, Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[current_row].height = 22
        current_row += 1

        sections = [
            ("--- MATCHUP & SITUATIONAL ---", fill_sec_1, ['Opponent', 'Location', 'Stat / Line', 'B2B Status', 'Vegas Spread', 'Proj MIN', 'Injury Status', 'Slate Check']),
            ("--- INPUTS & CONTEXT (information - not multipliers) ---", fill_ctx, res['context_keys']),
            ("--- MULTIPLIERS (Final = Base x these) ---", fill_sec_2, res['mult_keys']),
            ("--- OTHER MODEL EFFECTS (not part of that product) ---", fill_other, res['other_keys']),
            ("--- MODEL PROJECTION & BETTING ---", fill_sec_3, ['Proj Stat (Base)', 'Proj Stat (Unified Adj)', 'Proj Stat (Final)', 'Diff vs Line', 'Over Prob (%)', 'Verdict'])
        ]

        for sec_title, sec_fill, keys in sections:
            ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=3)
            sec_cell = ws.cell(row=current_row, column=1, value=sec_title)
            sec_cell.font, sec_cell.fill, sec_cell.alignment = font_section_header, sec_fill, Alignment(horizontal="left", vertical="center", indent=1)
            ws.row_dimensions[current_row].height = 16
            current_row += 1

            for m_key in keys:
                if m_key in res['metrics']:
                    m_val = res['metrics'][m_key]
                    c1, c2 = ws.cell(row=current_row, column=1, value=m_key), ws.cell(row=current_row, column=2, value=m_val)
                    c1.font, c2.font = font_bold, font_regular
                    c1.alignment, c2.alignment = Alignment(horizontal="left", vertical="center"), Alignment(horizontal="center", vertical="center")
                    c1.fill = sec_fill
                    c3 = ws.cell(row=current_row, column=3, value=res['notes'].get(m_key, ''))
                    c3.font, c3.alignment = font_note, Alignment(horizontal="left", vertical="center")

                    if m_key == 'Verdict':
                        c1.fill, c1.font, c2.font = fill_verdict, font_bold_white, font_bold
                        c2.fill = fill_over if "OVER" in str(m_val) else (fill_under if "UNDER" in str(m_val) else fill_neutral)

                    ws.row_dimensions[current_row].height = 18
                    current_row += 1

        for r in range(header_row_idx, current_row - 1):
            for c in range(1, 4):
                ws.cell(row=r, column=c).border = Border(top=med_border if r == header_row_idx else thin_gray, bottom=med_border if r == current_row - 2 else thin_gray, left=med_border if c == 1 else thin_gray, right=med_border if c == 3 else thin_gray)
        current_row += 2

    ws.column_dimensions['A'].width = 36
    ws.column_dimensions['B'].width = 24
    ws.column_dimensions['C'].width = 92
    ws.page_setup.orientation = 'landscape'                  # print / PDF friendly: all three columns on one page width
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    if games:
        write_games_sheet(wb, games)
    if warnings_list:
        wsw = wb.create_sheet('Warnings')
        wsw.append(['Type', 'Subject', 'Detail'])
        for row in warnings_list:
            wsw.append(list(row))
        for col, wd in zip('ABC', (14, 38, 130)):
            wsw.column_dimensions[col].width = wd
        for c in wsw[1]:
            c.font = Font(bold=True)
    wb.save(output_excel)
    print(f">> Sukces! Raport zapisany w pliku '{output_excel}'.")



# ==========================================
# MAIN
# ==========================================
def parse_game_date(value):
    """Date from daily_bets.csv. ISO (2026-11-10) as is; dd.mm.yyyy (European, as Excel writes it) is read day-first.
    Slash dates like 10/11/2026 are ambiguous - they are read month-first and flagged when they fall outside the data."""
    if value is None or (isinstance(value, float) and np.isnan(value)) or str(value).strip() in ('', 'nan', 'NaT'):
        return pd.NaT
    t = str(value).strip()
    if re.match(r'^\d{1,2}\.\d{1,2}\.\d{4}', t):
        return pd.to_datetime(t, dayfirst=True, errors='coerce')
    return pd.to_datetime(t, errors='coerce')


APP_DETAIL_KEYS = ['Games Used', 'Prior Season (games / weight)', 'Ratings Mode', 'Opp Def Rank (1-30)', 'Opp DRtg / ORtg',
                   'Pace: tonight est. / own games', 'Opp Two-Way Adj', 'Pos Defense Adj', 'Shot Contest Adj', 'Pace Adj',
                   'Jet Lag Multiplier', 'Fatigue Adj', 'Player EPM Factor', 'Injury Multiplier', 'Teammates Out', 'Usage Volatility',
                   'Filter Dampening', 'Proj Stat (Base)', 'Proj Stat (Unified Adj)', 'Proj Stat (Final)']


def _json_clean(o):
    if isinstance(o, dict):
        return {str(k): _json_clean(v) for k, v in o.items()}
    if isinstance(o, (list, tuple)):
        return [_json_clean(v) for v in o]
    if isinstance(o, pd.Timestamp):
        return o.date().isoformat()
    if isinstance(o, (np.floating, float)):
        return None if (np.isnan(o) or np.isinf(o)) else round(float(o), 4)
    if isinstance(o, (np.integer,)):
        return int(o)
    if isinstance(o, (np.bool_,)):
        return bool(o)
    return o


def export_app_json(results, games, warnings_list, league, game_date, data_through, path):
    """One JSON file for the phone app: props (with their probability distribution so the app can price any line),
    games, recent graded results and warnings."""
    props = []
    for r in results:
        lg, m = r['log'], r['metrics']
        props.append({'player': r['Player'], 'team': r['Team'], 'opponent': lg['opponent'], 'location': m.get('Location'),
                      'stat': lg['stat'], 'line': lg['line'], 'proj': lg['proj_final'], 'base': lg['proj_base'], 'unified': lg['unified_adj'],
                      'over_prob': lg['over_prob'], 'verdict': lg['verdict'], 'status': m.get('Injury Status'), 'proj_min': lg['proj_min'],
                      'games_used': lg['games_used'], 'mu': lg['dist_mu'], 'var': lg['dist_var'], 'injury_mult': lg['injury_mult'],
                      'b2b': lg['b2b'], 'd': {k: m[k] for k in APP_DETAIL_KEYS if k in m}})
    gl = []
    for g in games:
        gl.append({'game_date': pd.Timestamp(g['game_date']).date().isoformat(), 'home': g['home'], 'away': g['away'], 'pts_home': g['pts_home'], 'pts_away': g['pts_away'],
                   'total': g['total'], 'margin': g['margin'], 'p_home': g['p_home'], 'margin_sd': g['margin_sd'], 'total_sd': g['total_sd'],
                   'mkt_spread': g['mkt_spread'], 'mkt_total': g['mkt_total'], 'hca': g['hca'], 'pace': g['pace'],
                   'out_home': g['out_home'], 'out_away': g['out_away'], 'min_games': g['min_games']})
    hist, ghist = [], []
    if os.path.exists('predictions_log_evaluated.csv'):
        ev = pd.read_csv('predictions_log_evaluated.csv')
        ev = ev[ev['actual'].notna()].tail(400)
        for r in ev.itertuples():
            side = 'OVER' if 'OVER' in str(r.verdict) else ('UNDER' if 'UNDER' in str(r.verdict) else '')
            res = 'NO PICK' if side == '' else ('PUSH' if r.outcome == 'PUSH' else ('WIN' if r.outcome == side else 'LOSS'))
            hist.append({'date': r.game_date, 'player': r.player, 'stat': r.stat, 'line': r.line, 'proj': r.proj_final, 'actual': r.actual,
                         'over_prob': r.over_prob, 'verdict': r.verdict, 'result': res})
    if os.path.exists('games_log_evaluated.csv'):
        ge = pd.read_csv('games_log_evaluated.csv').tail(150)
        for r in ge.itertuples():
            ghist.append({'date': r.game_date, 'home': r.home, 'away': r.away, 'pred_total': r.pred_total, 'act_total': r.act_total,
                          'pred_margin': r.pred_margin, 'act_margin': r.act_margin, 'p_home': r.p_home})
    dates = [r['log']['game_date'] for r in results] or [g['game_date'].date().isoformat() for g in games]
    slate_date = max(set(dates), key=dates.count) if dates else pd.Timestamp(game_date).date().isoformat()
    doc = {'schema': 1, 'generated_at': pd.Timestamp.now().tz_localize(None).isoformat(timespec='minutes'),
           'game_date': slate_date,
           'data_through': None if data_through is None or pd.isna(data_through) else pd.Timestamp(data_through).date().isoformat(),
           'ratings_mode': league.get('mode') if league else None,
           'config': {'breakeven': BREAKEVEN, 'lean_margin': LEAN_MARGIN, 'strong_margin': STRONG_MARGIN, 'prob_clip': list(PROB_CLIP)},
           'props': props, 'games': gl, 'history': hist, 'games_history': ghist,
           'warnings': [list(w) for w in warnings_list[:150]]}
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(_json_clean(doc), f, ensure_ascii=False, allow_nan=False, separators=(',', ':'))
    print(f">> App data written to '{path}': {len(props)} props, {len(gl)} games, {len(hist)} graded picks.")


def default_game_date():
    """NBA games belong to the US (Eastern) calendar day: a run at 02:00 in Europe is still 'yesterday's' slate."""
    try:
        from zoneinfo import ZoneInfo
        return pd.Timestamp.now(tz=ZoneInfo('America/New_York')).tz_localize(None).normalize()
    except Exception:  # noqa: BLE001  (e.g. Windows without the tzdata package)
        return pd.Timestamp.today().normalize()


def main():
    global HAS_LOCATION, POSITION_MAP, PLAYER_INDEX
    ap = argparse.ArgumentParser()
    ap.add_argument('--date', help='game date YYYY-MM-DD (default: today in US Eastern time; a "date" column in daily_bets.csv wins)')
    ap.add_argument('--interactive', action='store_true', help='ask for feature toggles / uncertain injuries')
    ap.add_argument('--allow-conflicts', action='store_true', help='project rows even if the slate is inconsistent')
    ap.add_argument('--ratings', choices=['possession', 'legacy'], default=RATINGS_MODE,
                    help='possession = ORtg/DRtg per 100 possessions + pace (default); legacy = points per minute')
    ap.add_argument('--export-json', nargs='?', const='slate.json', default=None, metavar='PATH',
                    help='also write the data file for the phone app (default slate.json)')
    ap.add_argument('--no-games', action='store_true', help='skip the game total / winner predictions')
    ap.add_argument('--evaluate', action='store_true', help='fill actual results into predictions_log.csv and report accuracy')
    args = ap.parse_args()

    if not os.path.exists(CURRENT_FILE):
        print(f"Missing '{CURRENT_FILE}'.")
        return
    PLAYER_INDEX = build_player_index(CURRENT_FILE)
    if args.evaluate:
        evaluate_log()
        evaluate_games()
        return

    print("=" * 66)
    print("NBA PLAYER PROP MODEL (patched)")
    print("=" * 66)
    toggles = {'jet_lag': True, 'fatigue': True, 'shot_contest': True, 'volatility': True, 'epm': os.path.exists(EPM_FILE)}
    if args.interactive:
        for k, label in [('jet_lag', 'Jet lag'), ('fatigue', 'Fatigue (3-in-4 / 4-in-6)'), ('shot_contest', 'Shot contest'),
                         ('volatility', 'Usage volatility'), ('epm', 'EPM factor')]:
            toggles[k] = input(f"Enable {label}? [Y/n]: ").strip().lower() != 'n'
    default_date = pd.Timestamp(args.date) if args.date else default_game_date()
    print(f">> Game date: {default_date.date()} ({'from --date' if args.date else 'US Eastern date; override with --date YYYY-MM-DD'})")

    all_games = get_all_games(CURRENT_FILE)
    HAS_LOCATION = bool(not all_games.empty and all_games['Opponent'].astype(str).str.contains('@').any())
    if not HAS_LOCATION:
        print(">> The game logs contain no home/away info ('@'): location split and jet lag are OFF.")
        toggles['jet_lag'] = False
    if not all_games.empty:
        d_min, d_max = all_games['Date_Parsed'].min(), all_games['Date_Parsed'].max()
        if default_date < d_min:
            warn('GAME DATE', str(default_date.date()), f"is BEFORE the workbook's first game ({d_min.date()}) - check --date "
                 "(a day-first date such as 10.11.2026 must be written 2026-11-10)")
        elif default_date > d_max + pd.Timedelta(days=3):
            warn('STALE DATA', str(default_date.date()), f"the workbook ends {d_max.date()}: projections only use games up to then. "
                 "Run the puller first to include the games since.")
    POSITION_MAP = build_position_map(CURRENT_FILE)
    print(f">> Positions known for {len(POSITION_MAP)} players; players in workbook: {len(PLAYER_INDEX)}")

    params = run_dynamic_calibration(get_target_players_from_csv())
    league = build_league_context(CURRENT_FILE, args.ratings)
    def_ranks, off_ranks, to_ranks = league['def_ranks'], league['off_ranks'], league['to_ranks']
    league_total, opp_shrink = league['league_total'], league['shrink']
    print(f">> Ratings mode: {league['mode']}")
    print(f">> Early-season shrink on opponent adjustments: {opp_shrink:.2f}")
    out_set, status_map = load_injury_report(CURRENT_FILE, interactive=args.interactive)
    epm = load_epm_database() if toggles['epm'] else {}
    if toggles['epm'] and not epm:
        toggles['epm'] = False

    if not os.path.exists(BETS_FILE):
        print(f"Missing '{BETS_FILE}'.")
        return
    bets = pd.read_csv(BETS_FILE)
    bets.columns = [c.strip().lower() for c in bets.columns]
    teams = list(load_book(CURRENT_FILE))

    # ---- build + validate the slate ----
    items = []
    for _, r in bets.iterrows():
        name, stat = str(r.get('player', '')).strip(), str(r.get('stat', '')).strip().upper()
        stat = STAT_ALIASES.get(stat, stat)
        tag = f"{name} {stat}"
        if stat not in SUPPORTED_STATS:
            warn('SKIPPED', tag, f"stat '{stat}' is not modelled (supported: {sorted(SUPPORTED_STATS)})")
            continue
        nk = norm_name(name)
        if nk not in PLAYER_INDEX:
            close = difflib.get_close_matches(nk, list(PLAYER_INDEX), n=1, cutoff=0.85)
            if not close:
                warn('SKIPPED', tag, 'player not found in the current-season workbook')
                continue
            warn('MATCH', name, f'fuzzy-matched to {PLAYER_INDEX[close[0]][0]}')
            nk = close[0]
        official, team = PLAYER_INDEX[nk]
        opp = resolve_team(str(r.get('opponent', '')), teams)
        if opp is None:
            warn('SKIPPED', tag, f"opponent '{r.get('opponent')}' not recognised")
            continue
        try:
            line = float(r['line'])
        except Exception:
            warn('SKIPPED', tag, 'invalid line')
            continue
        spread = pd.to_numeric(r.get('spread'), errors='coerce')
        total = pd.to_numeric(r.get('total'), errors='coerce')
        gd = parse_game_date(r.get('date')) if 'date' in bets.columns else pd.NaT
        items.append({'player': official, 'team': team, 'stat': stat, 'line': line, 'opponent': opp,
                      'is_home': str(r.get('location', 'H')).strip().upper() in ['H', 'HOME', '1'],
                      'spread': None if pd.isna(spread) else float(spread), 'total': None if pd.isna(total) else float(total),
                      'game_date': default_date if pd.isna(gd) else gd.normalize()})
    if items and not all_games.empty:
        bad = [it for it in items if it['game_date'] < all_games['Date_Parsed'].min()]
        if bad:
            bd = sorted({str(it['game_date'].date()) for it in bad})
            warn('GAME DATE', ', '.join(bd), f"{len(bad)} rows have a date BEFORE the workbook's first game "
                 f"({all_games['Date_Parsed'].min().date()}); dates must be YYYY-MM-DD (or dd.mm.yyyy) - they will be skipped")
    conflicts = validate_slate(items)
    if conflicts:
        print(f"\n!! SLATE CONFLICTS in {BETS_FILE}: {len(conflicts)} of {len(items)} rows are inconsistent !!")
        by_reason = {}
        for i, rs in conflicts.items():
            for reason in rs:
                by_reason.setdefault(reason, []).append(items[i]['player'])
        for reason, pls in by_reason.items():
            warn('SLATE', ', '.join(sorted(set(pls))), reason)

    # ---- project ----
    ctx = {'params': params, 'league': league, 'def_ranks': def_ranks, 'off_ranks': off_ranks, 'to_ranks': to_ranks, 'league_total': league_total,
           'opp_shrink': opp_shrink, 'toggles': toggles, 'epm': epm, 'out_set': out_set, 'status_map': status_map}
    results = []
    print("\n>> Projecting...")
    for i, it in enumerate(items):
        tag = f"{it['player']} {it['stat']}"
        nk = norm_name(it['player'])
        if nk in out_set:
            warn('SKIPPED', tag, f"player is listed {status_map[nk][0]} ({status_map[nk][1]})")
            continue
        if i in conflicts and not args.allow_conflicts:
            warn('SKIPPED', tag, 'slate conflict (see SLATE warnings; use --allow-conflicts to override)')
            continue
        it['slate_check'] = 'CONFLICT' if i in conflicts else 'OK'
        res, reason = project_prop(it, ctx)
        if res is None:
            warn('SKIPPED', tag, reason)
            continue
        results.append(res)

    games = []
    if not args.no_games:
        gm = build_game_model(CURRENT_FILE)
        if gm is None:
            warn('GAMES', '-', 'game predictions need FGA, FTA, TO (and OREB or REB) columns in the workbook')
        else:
            games = predict_slate_games(items, set(conflicts) if not args.allow_conflicts else set(), gm, default_date, out_set)
            print(f">> {len(games)} games predicted (home advantage {gm['hca']:+.1f} pts, league pace {gm['league_pace']:.1f}, "
                  f"{gm['n_games']} games of history)")
    write_report(results, RUN_WARNINGS, games)
    append_prediction_log(results)
    append_games_log(games)
    if args.export_json:
        with contextlib.redirect_stdout(io.StringIO()):          # refresh graded results first so the app can show them
            try:
                evaluate_log()
                evaluate_games()
            except Exception:  # noqa: BLE001
                pass
        through = all_games['Date_Parsed'].max() if not all_games.empty else None
        export_app_json(results, games, RUN_WARNINGS, league, default_date, through, args.export_json)
    skipped = len(items) - len(results)
    print(f">> {len(results)} projected, {skipped} skipped, {len(bets) - len(items)} unreadable rows. "
          f"See the 'Warnings' sheet for details.")


if __name__ == "__main__":
    main()
