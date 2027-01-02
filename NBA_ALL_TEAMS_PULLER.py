import os
import re
import time
import random
import requests
import pandas as pd
from nba_api.stats.static import teams
from nba_api.stats.endpoints import leaguegamefinder, boxscoretraditionalv3

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

def clean_sheet_name(name):
    cleaned = re.sub(r'[\\/?*:\n\[\]]', '', name)
    return cleaned[:31]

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

def fetch_boxscore_with_retry(game_id, retries=3, delay=2):
    for attempt in range(1, retries + 1):
        try:
            boxscore = boxscoretraditionalv3.BoxScoreTraditionalV3(game_id=game_id)
            dfs = boxscore.get_data_frames()
            return dfs
        except (requests.exceptions.Timeout, requests.exceptions.ConnectionError, ConnectionResetError) as e:
            print(f"[Attempt {attempt}/{retries}] Connection issue for game ID {game_id}: {e}. Retrying in {delay}s...")
            time.sleep(delay)
            delay *= 2
        except Exception as e:
            break
    return None

def update_all_nba_teams_stats():
    file_name = 'nba_2026_27_all_teams.xlsx'
    print("--- Stable Update of All NBA Team Stats (2026-27 Season) ---")
    
    nba_teams = teams.get_teams()
    season_start_date = pd.to_datetime('2026-10-20').normalize()

    print("Fetching league schedule for the 2026-27 season...")
    gamefinder = leaguegamefinder.LeagueGameFinder(season_nullable='2026-27')
    all_games_df = gamefinder.get_data_frames()[0]
    
    if all_games_df.empty:
        print("No games found for the 2026-27 season.")
        return

    all_games_df['PARSED_DATE'] = pd.to_datetime(all_games_df['GAME_DATE']).dt.normalize()
    all_games_df = all_games_df[all_games_df['PARSED_DATE'] >= season_start_date]

    unique_game_ids = all_games_df['GAME_ID'].unique()
    print(f"Found {len(unique_game_ids)} games in the season since 2026-10-20.")

    # Naprawiono deprecation warning: pd.read_excel zamiast xl.parse
    existing_data_by_team = {}
    if os.path.exists(file_name):
        try:
            xl = pd.ExcelFile(file_name)
            for sheet in xl.sheet_names:
                df_sheet = pd.read_excel(file_name, sheet_name=sheet)
                existing_data_by_team[sheet] = df_sheet
            print(f"Loaded existing Excel file with sheets: {list(existing_data_by_team.keys())}")
        except Exception as e:
            print(f"Error loading existing file: {e}")

    existing_matches_per_team = {}
    for team_name, df in existing_data_by_team.items():
        match_set = set()
        if 'Date' in df.columns and 'Opponent' in df.columns:
            for _, row in df.iterrows():
                d_str = str(row['Date']).split(' ')[0]
                opp_str = str(row['Opponent']).strip()
                match_set.add((d_str, opp_str))
        existing_matches_per_team[team_name] = match_set

    team_id_to_name = {t['id']: t['full_name'] for t in nba_teams}
    new_data_by_team = {t['full_name']: [] for t in nba_teams}

    print("Checking for missing boxscores...")
    processed_count = 0
    skipped_count = 0
    
    for game_id in unique_game_ids:
        match_rows = all_games_df[all_games_df['GAME_ID'] == game_id]
        if match_rows.empty:
            continue
            
        target_date_str = match_rows.iloc[0]['PARSED_DATE'].strftime('%Y-%m-%d')
        
        # Weryfikujemy drużyny na podstawie terminarza, aby sprawdzić obecność przed strzałem do API
        team_ids_in_game = match_rows['TEAM_ID'].unique()
        if len(team_ids_in_game) >= 2:
            t1_name = team_id_to_name.get(team_ids_in_game[0], "Unknown")
            t2_name = team_id_to_name.get(team_ids_in_game[1], "Unknown")

            t1_already_has = (target_date_str, t2_name) in existing_matches_per_team.get(t1_name, set())
            t2_already_has = (target_date_str, t1_name) in existing_matches_per_team.get(t2_name, set())

            # Jeśli obie drużyny mają już ten mecz w bazie, pomijamy bez wywoływania API
            if t1_already_has and t2_already_has:
                skipped_count += 1
                continue

        # Pobieramy boxscore z API tylko dla meczów, których brakuje w Excelu
        dfs = fetch_boxscore_with_retry(game_id, retries=3, delay=3)
        if not dfs:
            continue
            
        player_stats = dfs[0]
        if player_stats.empty:
            continue
            
        game_team_ids = player_stats['teamId'].unique()
        if len(game_team_ids) < 2:
            continue

        team1_id, team2_id = game_team_ids[0], game_team_ids[1]
        team1_name = team_id_to_name.get(team1_id, "Unknown")
        team2_name = team_id_to_name.get(team2_id, "Unknown")

        processed_count += 1
        print(f"[{processed_count}] Fetched new game {target_date_str}: {team1_name} vs {team2_name}")

        for current_team_id, opp_team_name in [(team1_id, team2_name), (team2_id, team1_name)]:
            current_team_name = team_id_to_name.get(current_team_id, "Unknown")
            
            if (target_date_str, opp_team_name) in existing_matches_per_team.get(current_team_name, set()):
                continue

            team_box = player_stats[player_stats['teamId'] == current_team_id].copy()
            if team_box.empty:
                continue

            if 'firstName' in team_box.columns and 'familyName' in team_box.columns:
                team_box['PLAYER_NAME'] = team_box['firstName'] + ' ' + team_box['familyName']
            elif 'name' in team_box.columns:
                team_box['PLAYER_NAME'] = team_box['name']
            else:
                team_box['PLAYER_NAME'] = team_box.get('playerId', 'Unknown')

            team_box['GAME_DATE'] = target_date_str
            team_box['OPPONENT'] = opp_team_name

            desired_cols = [
                'GAME_DATE', 'OPPONENT', 'PLAYER_NAME', 'position', 'minutes', 
                'points', 'reboundsTotal', 'assists', 'steals', 
                'blocks', 'turnovers', 
                'fieldGoalsMade', 'fieldGoalsAttempted', 'fieldGoalsPercentage', 
                'threePointersMade', 'threePointersAttempted', 'threePointersPercentage', 
                'freeThrowsMade', 'freeThrowsAttempted', 'freeThrowsPercentage', 
                'plusMinusPoints'
            ]
            available_cols = [c for c in desired_cols if c in team_box.columns]

            final_df = team_box[available_cols].rename(columns={
                'GAME_DATE': 'Date',
                'OPPONENT': 'Opponent',
                'PLAYER_NAME': 'Player',
                'position': 'Pos.',
                'minutes': 'MIN',
                'points': 'PTS',
                'reboundsTotal': 'REB',
                'assists': 'AST',
                'steals': 'STL',
                'blocks': 'BLK',
                'turnovers': 'TO',
                'fieldGoalsMade': 'FGM',
                'fieldGoalsAttempted': 'FGA',
                'fieldGoalsPercentage': 'FG%',
                'threePointersMade': '3PM',
                'threePointersAttempted': '3PA',
                'threePointersPercentage': '3P%',
                'freeThrowsMade': 'FTM',
                'freeThrowsAttempted': 'FTA',
                'freeThrowsPercentage': 'FT%',
                'plusMinusPoints': '+/-',
            })

            new_data_by_team[current_team_name].append(final_df)

        time.sleep(random.uniform(0.6, 1.4))

    print(f"Summary: Skipped {skipped_count} existing games. Fetched {processed_count} new games.")

    if processed_count == 0:
        print("Database is completely up to date. No new games were fetched or saved.")
        return

    combined_data_by_team = {}
    for t in nba_teams:
        t_name = t['full_name']
        frames = []
        if t_name in existing_data_by_team and not existing_data_by_team[t_name].empty:
            frames.append(existing_data_by_team[t_name])
        if t_name in new_data_by_team and len(new_data_by_team[t_name]) > 0:
            frames.extend(new_data_by_team[t_name])
            
        if frames:
            combined_df = pd.concat(frames, ignore_index=True)
            if 'Temp_Date' in combined_df.columns:
                combined_df = combined_df.drop(columns=['Temp_Date'])
            combined_df['Sort_Date'] = pd.to_datetime(combined_df['Date'], errors='coerce')
            combined_df = combined_df.sort_values(by='Sort_Date', ascending=True).drop(columns=['Sort_Date'])
            combined_data_by_team[t_name] = combined_df

    print(f"Saving comprehensive Excel file: {file_name}...")
    wb = openpyxl.Workbook()
    default_sheet = wb.active

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")

    thin_border_side = Side(style='thin', color='D3D3D3')
    medium_border_side = Side(style='medium', color='1F4E78')
    separator_bottom_side = Side(style='medium', color='1F4E78')

    data_font = Font(name="Arial", size=9)
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")

    fill_even = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")
    fill_odd = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    
    fill_top_scorer = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
    fill_top_plus_minus = PatternFill(start_color="E8DAEF", end_color="E8DAEF", fill_type="solid")

    for team_name, df in combined_data_by_team.items():
        sheet_title = clean_sheet_name(team_name)
        ws = wb.create_sheet(title=sheet_title)

        ws.row_dimensions[1].height = 20
        for col_idx, col_name in enumerate(df.columns, start=1):
            cell = ws.cell(row=1, column=col_idx, value=col_name)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        current_row = 2
        num_cols = len(df.columns)
        match_index = 0

        for (match_date, match_opp), group in df.groupby(['Date', 'Opponent'], sort=False):
            group_temp = group.copy()
            group_temp['Temp_Min_Val'] = group_temp['MIN'].apply(parse_minutes)

            top_minutes = group_temp.sort_values(by='Temp_Min_Val', ascending=False).head(5).copy()
            remaining_players = group_temp[~group_temp.index.isin(top_minutes.index)].copy()

            if 'PTS' in top_minutes.columns:
                top_minutes = top_minutes.sort_values(by='PTS', ascending=False)
            if 'PTS' in remaining_players.columns:
                remaining_players = remaining_players.sort_values(by='PTS', ascending=False)

            top_minutes = top_minutes.drop(columns=['Temp_Min_Val'])
            remaining_players = remaining_players.drop(columns=['Temp_Min_Val'])

            ordered_group = pd.concat([top_minutes, remaining_players], ignore_index=True)

            block_start_row = current_row
            block_end_row = block_start_row + len(ordered_group) - 1
            base_fill = fill_even if match_index % 2 == 0 else fill_odd

            top_scorer_idx = None
            top_pm_idx = None
            
            if 'PTS' in ordered_group.columns and not ordered_group['PTS'].empty:
                top_scorer_idx = ordered_group['PTS'].idxmax()
            if '+/-' in ordered_group.columns and not ordered_group['+/-'].empty:
                top_pm_idx = ordered_group['+/-'].idxmax()

            for r_offset, (orig_idx, row_data) in enumerate(ordered_group.iterrows()):
                r_idx = block_start_row + r_offset
                ws.row_dimensions[r_idx].height = 18

                row_fill = base_fill
                if orig_idx == top_scorer_idx:
                    row_fill = fill_top_scorer
                elif orig_idx == top_pm_idx:
                    row_fill = fill_top_plus_minus

                for c_idx, val in enumerate(row_data, start=1):
                    cell = ws.cell(row=r_idx, column=c_idx, value=val)
                    cell.font = data_font
                    cell.fill = row_fill
                    cell.alignment = align_left if c_idx in [2, 3] else align_center

                    t = medium_border_side if r_idx == block_start_row else thin_border_side
                    b = medium_border_side if r_idx == block_end_row else thin_border_side
                    l = medium_border_side if c_idx == 1 else thin_border_side
                    r_side = medium_border_side if c_idx == num_cols else thin_border_side

                    if c_idx == 3 and r_offset == 4 and len(ordered_group) > 5:
                        b = separator_bottom_side

                    cell.border = Border(top=t, bottom=b, left=l, right=r_side)

            current_row = block_end_row + 1
            match_index += 1

        for col in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = max(max_len + 3, 10)

    if default_sheet in wb.worksheets:
        wb.remove(default_sheet)

    wb.save(file_name)
    print(f"Success! File '{file_name}' updated and saved.")

if __name__ == "__main__":
    update_all_nba_teams_stats()