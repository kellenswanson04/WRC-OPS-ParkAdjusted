import pandas as pd
import numpy as np
import tkinter as tk
from tkinter import filedialog
import os

def get_file_path_via_popup():
    """Opens a GUI popup window to let the user select a Trackman CSV file."""
    root = tk.Tk()
    root.withdraw() 
    root.attributes('-topmost', True)
    
    print("Please select your Trackman CSV file.")
    file_path = filedialog.askopenfilename(
        title="Select Trackman CSV Data File",
        filetypes=[("CSV Files", "*.csv"), ("All Files", "*.*")]
    )
    root.destroy()
    return file_path

def classify_all_events(row):
    """
    Tags every final pitch event to properly split 
    At-Bats from Plate Appearances.
    """
    # Identify Intentional Walks explicitly if tracked by Trackman
    if row.get('KorBB') == 'IntentionalWalk' or row.get('PlayResult') == 'IntentionalWalk':
        return 'IBB'
    elif row.get('KorBB') == 'Walk':
        return 'BB'
    elif row.get('PitchCall') == 'HitByPitch':
        return 'HBP'
    elif row.get('PlayResult') == 'Sacrifice':
        return 'SF' # Grouping sacrifices into general non-AB category
    elif row.get('KorBB') == 'Strikeout':
        return 'Strikeout'
    elif row.get('PitchCall') == 'InPlay':
        if row.get('PlayResult') in ['Single', 'Double', 'Triple', 'HomeRun']:
            return row['PlayResult']
        elif row.get('PlayResult') in ['Out', 'FieldersChoice', 'Error']:
            return 'FieldedOut'
    return 'UntrackedOut'

def calculate_league_baselines(data_path):
    if not data_path:
        print("\nSelection canceled. No file selected.")
        return None
        
    try:
        data = pd.read_csv(data_path)
        print(f"\nSuccessfully loaded: {os.path.basename(data_path)}")
    except Exception as e:
        print(f"\nError reading file: {e}")
        return None

    # --- 1. TRACKMAN FINAL PITCH ISOLATION ---
    pa_cols = ['GameID', 'Inning', 'Top/Bottom', 'PAofInning']
    
    # Sort to ensure sequential pitch tracking is correct
    if 'PitchofPA' in data.columns:
        data = data.sort_values(pa_cols + ['PitchofPA'])
        
    # Isolate only the conclusive pitch row of each Plate Appearance
    final_pitches = data.groupby(pa_cols).tail(1).copy()

    # Apply event classifier mapping
    final_pitches['EventCategory'] = final_pitches.apply(classify_all_events, axis=1)

    # --- 2. AGGREGATE COUNTS ---
    # Total PAs are simply the total number of unique final pitches
    lg_pa = len(final_pitches)
    
    # Extract components using boolean indexing masks
    lg_b1 = (final_pitches['EventCategory'] == 'Single').sum()
    lg_b2 = (final_pitches['EventCategory'] == 'Double').sum()
    lg_b3 = (final_pitches['EventCategory'] == 'Triple').sum()
    lg_hr = (final_pitches['EventCategory'] == 'HomeRun').sum()
    
    lg_bb = (final_pitches['EventCategory'] == 'BB').sum()
    lg_ibb = (final_pitches['EventCategory'] == 'IBB').sum()
    lg_hbp = (final_pitches['EventCategory'] == 'HBP').sum()
    lg_sf = (final_pitches['EventCategory'] == 'SF').sum()
    
    # At-Bats include all hits and field outs, excluding walks, HBPs, and sacrifices
    ab_categories = ['Single', 'Double', 'Triple', 'HomeRun', 'FieldedOut', 'Strikeout', 'UntrackedOut']
    lg_ab = final_pitches['EventCategory'].isin(ab_categories).sum()
    lg_hits = lg_b1 + lg_b2 + lg_b3 + lg_hr
    
    # Track dynamic runs scored across your whole environment
    total_runs = final_pitches['RunsScored'].sum() if 'RunsScored' in final_pitches.columns else 0

    # --- 3. SABERMETRIC MATRIX & BASELINE ALIGNMENT ---
    # Traditional Slash Lines
    lg_AVG = lg_hits / lg_ab if lg_ab > 0 else 0
    lg_OBP_standard = (lg_hits + lg_bb + lg_ibb + lg_hbp) / lg_pa if lg_pa > 0 else 0
    lg_SLG = (lg_b1 + (2 * lg_b2) + (3 * lg_b3) + (4 * lg_hr)) / lg_ab if lg_ab > 0 else 0
    
    # Target baseline calculation (OBP excluding Intentional Walks)
    pa_no_ibb = (lg_pa - lg_ibb)
    lg_OBP_no_IBB = (lg_hits + lg_bb + lg_hbp) / pa_no_ibb if pa_no_ibb > 0 else 0
    
    # Unscaled Linear weights matrix (Runs created relative to an out baseline)
    w_uBB, w_HBP, w_1B, w_2B, w_3B, w_HR = 0.69, 0.72, 0.89, 1.27, 1.62, 2.10

    # Raw wOBA calculation (Denominator excludes IBB to line up with our target OBP)
    wOBA_numerator = (w_uBB * lg_bb) + (w_HBP * lg_hbp) + (w_1B * lg_b1) + (w_2B * lg_b2) + (w_3B * lg_b3) + (w_HR * lg_hr)
    raw_unscaled_wOBA = wOBA_numerator / pa_no_ibb if pa_no_ibb > 0 else 0

    # Solve for scale factor: Scale = Target OBP / Raw wOBA
    dynamic_wOBA_scale = lg_OBP_no_IBB / raw_unscaled_wOBA if raw_unscaled_wOBA > 0 else 1.15
    final_lg_wOBA = raw_unscaled_wOBA * dynamic_wOBA_scale
    
    runs_per_pa = total_runs / lg_pa if lg_pa > 0 else 0

    # --- 4. OUTPUT TO TERMINAL ---
    print("=" * 50)
    print("    TRACKMAN BASELINE CALCULATOR (PITCH FILTERED)  ")
    print("=" * 50)
    print(f"File Processed:                {os.path.basename(data_path)}")
    print(f"True Plate Appearances (PA):   {lg_pa:,}")
    print(f"True At-Bats (AB):             {lg_ab:,}")
    print(f"Intentional Walks (IBB):       {lg_ibb:,}")
    print(f"Total Environmental Runs:      {total_runs:,}")
    print("-" * 50)
    print(f"League Batting Average (BA):   .{int(round(lg_AVG, 3)*1000):03d}")
    print(f"Standard League OBP:           .{int(round(lg_OBP_standard, 3)*1000):03d}")
    print(f"Target League OBP (No IBB):    .{int(round(lg_OBP_no_IBB, 3)*1000):03d}")
    print(f"League Slugging Pct (SLG):     .{int(round(lg_SLG, 3)*1000):03d}")
    print("-" * 50)
    print(f"Raw Unscaled League wOBA:      {raw_unscaled_wOBA:.4f}")
    print(f"Calculated Custom wOBA Scale:  {dynamic_wOBA_scale:.4f}")
    print(f"Final Scaled League wOBA:      .{int(round(final_lg_wOBA, 3)*1000):03d}")
    print(f"League Runs per PA (R/PA):     {runs_per_pa:.4f}")
    print("=" * 50)

    output_data = {
        'File Processed': os.path.basename(data_path),
        'PA': lg_pa,
        'AB': lg_ab,
        'IBB': lg_ibb,
        'TotalRuns': total_runs,
        'AVG': round(lg_AVG, 3),
        'OBPStandard': round(lg_OBP_standard, 3),
        'OBP': round(lg_OBP_no_IBB, 3),
        'SLG': round(lg_SLG, 3),
        'UnscaledwOBA': round(raw_unscaled_wOBA, 4),
        'wOBAScale': round(dynamic_wOBA_scale, 4),
        'ScaledwOBA': round(final_lg_wOBA, 3),
        'RperPA': round(runs_per_pa, 4)
    }

    output_csv_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'league-averages.csv')
    pd.DataFrame([output_data]).to_csv(output_csv_path, index=False)
    print(f"Saved output to: {output_csv_path}")

    return {
        'lg_OBP': lg_OBP_standard,
        'lg_SLG': lg_SLG,
        'lg_wOBA': final_lg_wOBA,
        'runs_per_pa': runs_per_pa,
        'wOBA_scale': dynamic_wOBA_scale,
        'csv_path': output_csv_path
    }

if __name__ == "__main__":
    selected_file = get_file_path_via_popup()
    calculate_league_baselines(selected_file)