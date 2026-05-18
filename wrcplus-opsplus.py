import os
import re
import pandas as pd
import numpy as np
import tkinter as tk
from tkinter import filedialog
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

TEMPLATE_FILE = 'Template.pptx'

def get_file_path_via_popup():
    """Opens a GUI popup window to select the Trackman CSV data file."""
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    
    print("Opening file selection popup... Please select your Trackman CSV file.")
    file_path = filedialog.askopenfilename(
        title="Select Trackman CSV Data File",
        filetypes=[("CSV Files", "*.csv"), ("All Files", "*.*")]
    )
    root.destroy()
    return file_path

def classify_all_events(row):
    """Tags outcomes to properly differentiate PA components and AB metrics."""
    if row.get('KorBB') == 'IntentionalWalk' or row.get('PlayResult') == 'IntentionalWalk':
        return 'IBB'
    elif row.get('KorBB') == 'Walk':
        return 'BB'
    elif row.get('PitchCall') == 'HitByPitch':
        return 'HBP'
    elif row.get('PlayResult') in ['Sacrifice', 'SacrificeFly']:
        return 'SF'
    elif row.get('KorBB') == 'Strikeout':
        return 'Strikeout'
    elif row.get('PitchCall') == 'InPlay':
        if row.get('PlayResult') in ['Single', 'Double', 'Triple', 'HomeRun']:
            return row['PlayResult']
        elif row.get('PlayResult') in ['Out', 'FieldersChoice', 'Error']:
            return 'FieldedOut'
    return 'UntrackedOut'


def normalize_player_name(name):
    if not isinstance(name, str):
        name = str(name)
    normalized = re.sub(r"[^\w\s-]", "", name).strip()
    normalized = re.sub(r"\s+", " ", normalized)
    return normalized


def save_team_pptx_report(template_path, output_path, selected_team, pf_100, leaderboard):
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Template file '{template_path}' not found.")

    prs = Presentation(template_path)
    slide = prs.slides[0]

    if slide.shapes.title:
        title_box = slide.shapes.title.text_frame
        p = title_box.paragraphs[0]
        p.text = f"{selected_team} Park-Adjusted Report"
        p.alignment = PP_ALIGN.CENTER
        p.runs[0].font.name = 'Beaver Bold'
        p.runs[0].font.size = Pt(32)

    rows = len(leaderboard) + 1
    cols = 13
    left = Inches(0.25)
    top = Inches(1.0)
    width = Inches(9.5)
    height = Inches(min(7.0, 0.5 + 0.25 * rows))

    table = slide.shapes.add_table(rows, cols, left, top, width, height).table
    for row in table.rows:
        for cell in row.cells:
            cell.fill.background()

    headers = ['Batter', 'PA', 'wRC+', 'OPS+', 'Avg EV', 'Max EV', 'Barrel%', 'HardHit%', 'SwSpot%', 'Chase%', 'Whiff%', 'K%', 'BB%']
    for col_index, header in enumerate(headers):
        cell = table.cell(0, col_index)
        cell.text = header
        for paragraph in cell.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.name = 'Beaver Bold'
                run.font.size = Pt(10)
                run.font.bold = True
                run.font.color.rgb = RGBColor(0, 0, 0)
            paragraph.alignment = PP_ALIGN.CENTER

    for row_index, (_, row) in enumerate(leaderboard.iterrows(), start=1):
        row_values = [
            row['Batter'],
            str(int(row['PA'])),
            f"{row['wRC+']:.0f}",
            f"{row['OPS+']:.0f}",
            f"{row['Avg_EV']:.1f}",
            f"{row['Max_EV']:.1f}",
            f"{row['Barrel%']:.1f}%",
            f"{row['HardHit%']:.1f}%",
            f"{row['SweetSpot%']:.1f}%",
            f"{row['Chase%']:.1f}%",
            f"{row['Whiff%']:.1f}%",
            f"{row['K%']:.1f}%",
            f"{row['BB%']:.1f}%"
        ]
        for col_index, value in enumerate(row_values):
            cell = table.cell(row_index, col_index)
            cell.text = value
            for paragraph in cell.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.name = 'Bahnscrift'
                    run.font.size = Pt(10)
                    run.font.bold = True
                    run.font.color.rgb = RGBColor(0, 0, 0)
                paragraph.alignment = PP_ALIGN.CENTER

    for column in table.columns:
        column.width = Inches(9.5 / cols)

    prs.save(output_path)


def process_park_adjusted_team_report():
    # 1. Load League Baseline Constants
    baseline_file = 'league-averages.csv'
    park_file = 'parkfactor.csv'
    
    if not os.path.exists(baseline_file):
        raise FileNotFoundError(f"Missing baseline file '{baseline_file}' in the current directory.")
    if not os.path.exists(park_file):
        raise FileNotFoundError(f"Missing park factor file '{park_file}' in the current directory.")
    
    lg_df = pd.read_csv(baseline_file)
    lg_row = lg_df.iloc[0]
    
    lg_OBP = lg_row['OBPStandard']
    lg_SLG = lg_row['SLG']
    lg_wOBA = lg_row['ScaledwOBA']
    wOBA_scale = lg_row['wOBAScale']
    runs_per_pa = lg_row['RperPA']
    
    # Load Park Factors table
    pf_df = pd.read_csv(park_file)
    
    # 2. Select and Load Trackman Data
    csv_file = get_file_path_via_popup()
    if not csv_file:
        print("No file selected. Exiting.")
        return
    
    print("Reading dataset, please wait...")
    data = pd.read_csv(csv_file)
    
    if 'BatterTeam' not in data.columns:
        print("Error: Could not find 'BatterTeam' column in this file. Available columns:")
        print(list(data.columns))
        return

    # 3. Manual Team Text Input
    print("\n" + "="*50)
    user_input = input("Enter the Team Name / Abbreviation to report on: ").strip()
    selected_team = user_input.upper()  # Handles case-insensitivity
    
    # Verify the team exists in the dataset
    available_teams = data['BatterTeam'].dropna().unique()
    if selected_team not in available_teams:
        print(f"\n[ERROR]: Team '{selected_team}' was not found in this Trackman file.")
        print("Double-check your spelling/abbreviation context.")
        print(f"Sample of teams found in this file: {list(available_teams[:10])}")
        return

    # 4. Extract Team Specific Park Factor
    pf_match = pf_df[pf_df['PrincipalHomeTeam'] == selected_team]
    if not pf_match.empty:
        if len(pf_match) > 1 and 'HomeGames' in pf_match.columns:
            pf_match = pf_match.sort_values(by='HomeGames', ascending=False).head(1)
        chosen_stadium = pf_match.iloc[0].get('Stadium', 'unknown stadium')
        pf_100 = float(pf_match.iloc[0]['ParkFactor_100'])
        print(f"\n-> Found {selected_team} Park Baseline from {chosen_stadium}. Base ParkFactor_100: {pf_100}")
    else:
        pf_100 = 100.0
        print(f"\n-> Warning: {selected_team} not found in parkfactor.csv. Defaulting to neutral (100.0)")
        
    pf_decimal = pf_100 / 100.0

    print(f"Compiling advanced park-adjusted leaderboard for: {selected_team}...")
    
    # Filter global pitch data for the selected team
    team_full_data = data[data['BatterTeam'] == selected_team].copy()
    team_full_data['Batter'] = team_full_data['Batter'].fillna('').astype(str).apply(normalize_player_name)

    # Sort data chronologically per plate appearance
    pa_cols = ['GameID', 'Inning', 'Top/Bottom', 'PAofInning']
    if 'PitchofPA' in team_full_data.columns:
        team_full_data = team_full_data.sort_values(pa_cols + ['PitchofPA'])
    
    # Isolate the terminal pitch of each PA for standard slash lines and metrics
    final_pitches = team_full_data.groupby(pa_cols).tail(1).copy()
    final_pitches['EventCategory'] = final_pitches.apply(classify_all_events, axis=1)
    
    # 5. Calculate Player Plate Appearance Statistics
    player_pa = final_pitches.groupby('Batter').agg(
        PA=('EventCategory', 'count'),
        B1=('EventCategory', lambda x: (x == 'Single').sum()),
        B2=('EventCategory', lambda x: (x == 'Double').sum()),
        B3=('EventCategory', lambda x: (x == 'Triple').sum()),
        HR=('EventCategory', lambda x: (x == 'HomeRun').sum()),
        BB=('EventCategory', lambda x: (x == 'BB').sum()),
        IBB=('EventCategory', lambda x: (x == 'IBB').sum()),
        HBP=('EventCategory', lambda x: (x == 'HBP').sum()),
        SO=('EventCategory', lambda x: (x == 'Strikeout').sum()),
        FO=('EventCategory', lambda x: (x == 'FieldedOut').sum()),
        UO=('EventCategory', lambda x: (x == 'UntrackedOut').sum())
    ).reset_index()
    
    player_pa['AB'] = player_pa['B1'] + player_pa['B2'] + player_pa['B3'] + player_pa['HR'] + player_pa['FO'] + player_pa['SO'] + player_pa['UO']
    player_pa['H'] = player_pa['B1'] + player_pa['B2'] + player_pa['B3'] + player_pa['HR']
    
    player_pa['OBP'] = (player_pa['H'] + player_pa['BB'] + player_pa['IBB'] + player_pa['HBP']) / player_pa['PA']
    player_pa['SLG'] = (player_pa['B1'] + (2 * player_pa['B2']) + (3 * player_pa['B3']) + (4 * player_pa['HR'])) / player_pa['AB']
    
    # Calculate unadjusted wOBA using Linear Weights mapping
    w_uBB, w_HBP, w_1B, w_2B, w_3B, w_HR = 0.69, 0.72, 0.89, 1.27, 1.62, 2.10
    pa_no_ibb = player_pa['PA'] - player_pa['IBB']
    wOBA_num = (w_uBB * player_pa['BB']) + (w_HBP * player_pa['HBP']) + (w_1B * player_pa['B1']) + (w_2B * player_pa['B2']) + (w_3B * player_pa['B3']) + (w_HR * player_pa['HR'])
    player_pa['wOBA'] = np.where(pa_no_ibb > 0, wOBA_num / pa_no_ibb, 0)
    
    # 6. Apply Park Adjustments (Sabermetric Additive Method for wRC+, Divisor Method for OPS+)
    player_pa['OPS+'] = 100 * ((player_pa['OBP'] / lg_OBP) + (player_pa['SLG'] / lg_SLG) - 1.0) / pf_decimal
    
    wRAA_per_pa = (player_pa['wOBA'] - lg_wOBA) / wOBA_scale
    player_pa['wRC+'] = 100 * (wRAA_per_pa + runs_per_pa * (2.0 - pf_decimal)) / runs_per_pa
    
    # 7. Calculate Pitch-by-Pitch Quality of Contact Metrics
    lower_barrel_bound = np.maximum(8, 27 - (team_full_data['ExitSpeed'] - 95))
    upper_barrel_bound = np.minimum(50, 30 + (team_full_data['ExitSpeed'] - 95))
    team_full_data['Is_Barrel'] = (team_full_data['ExitSpeed'] >= 95) & (team_full_data['Angle'] >= lower_barrel_bound) & (team_full_data['Angle'] <= upper_barrel_bound)
    team_full_data['Is_HardHit'] = team_full_data['ExitSpeed'] >= 92.5
    team_full_data['Is_SweetSpot'] = (team_full_data['Angle'] >= 10) & (team_full_data['Angle'] <= 32)
    
    contact_stats = team_full_data.groupby('Batter').agg(
        Avg_EV=('ExitSpeed', 'mean'),
        Max_EV=('ExitSpeed', 'max'),
        Barrels=('Is_Barrel', 'sum'),
        HardHits=('Is_HardHit', 'sum'),
        SweetSpots=('Is_SweetSpot', 'sum'),
        BBE=('ExitSpeed', 'count'),
        LA_Count=('Angle', 'count')
    ).reset_index()
    
    contact_stats['Barrel%'] = (contact_stats['Barrels'] / contact_stats['BBE']) * 100
    contact_stats['HardHit%'] = (contact_stats['HardHits'] / contact_stats['BBE']) * 100
    contact_stats['SweetSpot%'] = (contact_stats['SweetSpots'] / contact_stats['LA_Count']) * 100
    
    # 8. Calculate Plate Discipline Tracking (Swings, Whiffs, and O-Zone Chases)
    team_full_data['Is_Swing'] = team_full_data['PitchCall'].isin(['StrikeSwinging', 'InPlay', 'FoulBall'])
    team_full_data['Is_Whiff'] = team_full_data['PitchCall'] == 'StrikeSwinging'
    
    team_full_data['Is_O_Zone'] = (team_full_data['PlateLocSide'] < -0.708) | (team_full_data['PlateLocSide'] > 0.708) | (team_full_data['PlateLocHeight'] < 1.5) | (team_full_data['PlateLocHeight'] > 3.5)
    team_full_data['Is_Chase'] = team_full_data['Is_O_Zone'] & team_full_data['Is_Swing']
    
    discipline_stats = team_full_data.groupby('Batter').agg(
        Swings=('Is_Swing', 'sum'),
        Whiffs=('Is_Whiff', 'sum'),
        O_Zone_Pitches=('Is_O_Zone', 'sum'),
        Chases=('Is_Chase', 'sum')
    ).reset_index()
    
    discipline_stats['Whiff%'] = (discipline_stats['Whiffs'] / discipline_stats['Swings']) * 100
    discipline_stats['Chase%'] = (discipline_stats['Chases'] / discipline_stats['O_Zone_Pitches']) * 100
    
        # 9. Merge Metrics and save the report to PowerPoint
    leaderboard = player_pa.merge(contact_stats, on='Batter').merge(discipline_stats, on='Batter')
    leaderboard['K%'] = (leaderboard['SO'] / leaderboard['PA']) * 100
    leaderboard['BB%'] = ((leaderboard['BB'] + leaderboard['IBB']) / leaderboard['PA']) * 100
    
    # Small sample filter
    leaderboard = leaderboard[leaderboard['PA'] >= 3].sort_values(by='wRC+', ascending=False)
    
    safe_name = ''.join(c for c in selected_team if c.isalnum() or c in ' _-').rstrip()
    output_filename = f"{safe_name}.pptx"
    output_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), output_filename)

    save_team_pptx_report(TEMPLATE_FILE, output_path, selected_team, pf_100, leaderboard.head(20))
    print(f"Saved PowerPoint report to: {output_path}")

if __name__ == "__main__":
    process_park_adjusted_team_report()