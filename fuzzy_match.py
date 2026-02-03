"""
Fuzzy Match: Forbes List Names to Raisers Edge CRM

This script matches names from Forbes lists against your Raisers Edge CRM
and outputs all matches sorted by matching score.

Input files required:
- forbes_list.csv: Columns - name, list_name
- re_crm.csv: Columns - re_name, re_id

Output:
- matches_output.xlsx: name, list_name, matches (sorted by score)
"""

import pandas as pd
from rapidfuzz import fuzz, process
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
import sys


def load_data(forbes_path: str, re_path: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Load Forbes list and RE CRM data from CSV files."""
    forbes_df = pd.read_csv(forbes_path)
    re_df = pd.read_csv(re_path)
    
    # Standardize column names
    forbes_df.columns = forbes_df.columns.str.strip().str.lower()
    re_df.columns = re_df.columns.str.strip().str.lower()
    
    return forbes_df, re_df


def normalize_name(name: str) -> str:
    """Normalize name for better matching."""
    if pd.isna(name):
        return ""
    name = str(name).lower().strip()
    # Remove common prefixes/suffixes
    for prefix in ['dr.', 'dr ', 'mr.', 'mr ', 'mrs.', 'mrs ', 'ms.', 'ms ', 'prof.', 'prof ']:
        if name.startswith(prefix):
            name = name[len(prefix):]
    for suffix in [' jr', ' jr.', ' sr', ' sr.', ' ii', ' iii', ' iv']:
        if name.endswith(suffix):
            name = name[:-len(suffix)]
    return name.strip()


def fuzzy_match_names(
    forbes_df: pd.DataFrame,
    re_df: pd.DataFrame,
    score_cutoff: int = 60,
    max_matches: int = 10
) -> pd.DataFrame:
    """
    Perform fuzzy matching between Forbes names and RE CRM names.
    
    Args:
        forbes_df: DataFrame with 'name' and 'list_name' columns
        re_df: DataFrame with 're_name' and 're_id' columns
        score_cutoff: Minimum score to consider a match (0-100)
        max_matches: Maximum number of matches to return per Forbes name
    
    Returns:
        DataFrame with columns: name, list_name, matches
    """
    # Build RE lookup dictionary: normalized_name -> (original_name, id)
    re_lookup = {}
    for _, row in re_df.iterrows():
        norm_name = normalize_name(row['re_name'])
        if norm_name:
            if norm_name not in re_lookup:
                re_lookup[norm_name] = []
            re_lookup[norm_name].append((row['re_name'], row['re_id']))
    
    re_names = list(re_lookup.keys())
    results = []
    
    for _, forbes_row in forbes_df.iterrows():
        forbes_name = forbes_row['name']
        list_name = forbes_row['list_name']
        norm_forbes_name = normalize_name(forbes_name)
        
        if not norm_forbes_name:
            results.append({
                'name': forbes_name,
                'list_name': list_name,
                'matches': ''
            })
            continue
        
        # Get top matches using multiple scoring methods
        matches_dict = {}
        
        # Token set ratio (good for names with different word orders)
        token_matches = process.extract(
            norm_forbes_name,
            re_names,
            scorer=fuzz.token_set_ratio,
            limit=max_matches * 2,
            score_cutoff=score_cutoff
        )
        
        # Token sort ratio (good for consistent word order)
        sort_matches = process.extract(
            norm_forbes_name,
            re_names,
            scorer=fuzz.token_sort_ratio,
            limit=max_matches * 2,
            score_cutoff=score_cutoff
        )
        
        # Weighted ratio (overall similarity)
        weighted_matches = process.extract(
            norm_forbes_name,
            re_names,
            scorer=fuzz.WRatio,
            limit=max_matches * 2,
            score_cutoff=score_cutoff
        )
        
        # Combine all matches, taking the best score for each name
        for match_name, score, _ in token_matches + sort_matches + weighted_matches:
            if match_name in matches_dict:
                matches_dict[match_name] = max(matches_dict[match_name], score)
            else:
                matches_dict[match_name] = score
        
        # Convert to list and sort by score
        sorted_matches = sorted(matches_dict.items(), key=lambda x: x[1], reverse=True)[:max_matches]
        
        # Format matches as string
        match_strings = []
        for norm_name, score in sorted_matches:
            for re_name, re_id in re_lookup[norm_name]:
                match_strings.append(f"({re_name}, {re_id}, {int(score)})")
        
        results.append({
            'name': forbes_name,
            'list_name': list_name,
            'matches': ', '.join(match_strings[:max_matches])
        })
    
    return pd.DataFrame(results)


def save_to_excel(df: pd.DataFrame, output_path: str):
    """Save results to a formatted Excel file."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Fuzzy Match Results"
    
    # Header styling
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Write headers
    headers = ['Name', 'List Name', 'Matches (RE_Name, RE_ID, Score)']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border
    
    # Write data
    for row_idx, row in enumerate(df.itertuples(index=False), 2):
        for col_idx, value in enumerate(row, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border
            if col_idx == 3:  # Matches column
                cell.alignment = Alignment(wrap_text=True)
    
    # Set column widths
    ws.column_dimensions['A'].width = 30
    ws.column_dimensions['B'].width = 25
    ws.column_dimensions['C'].width = 80
    
    # Freeze header row
    ws.freeze_panes = 'A2'
    
    wb.save(output_path)


def main():
    # Configuration
    FORBES_PATH = 'forbes_list.csv'    # Source
    RE_PATH = 're_crm.csv'             # Destination
    OUTPUT_XLSX = 'matches_output.xlsx'
    OUTPUT_CSV = 'matches_output.csv'
    SCORE_CUTOFF = 60  # Minimum matching score (0-100)
    MAX_MATCHES = 10   # Maximum matches per Forbes name
    
    print("Loading data...")
    forbes_df, re_df = load_data(FORBES_PATH, RE_PATH)
    print(f"  Forbes list: {len(forbes_df)} names")
    print(f"  RE CRM: {len(re_df)} records")
    
    print("\nPerforming fuzzy matching...")
    results_df = fuzzy_match_names(
        forbes_df, 
        re_df, 
        score_cutoff=SCORE_CUTOFF,
        max_matches=MAX_MATCHES
    )
    
    # Count matches found
    matches_found = results_df['matches'].apply(lambda x: len(x) > 0).sum()
    print(f"  Found matches for {matches_found}/{len(forbes_df)} Forbes names")
    
    print(f"\nSaving results...")
    save_to_excel(results_df, OUTPUT_XLSX)
    results_df.to_csv(OUTPUT_CSV, index=False)
    print(f"  Excel: {OUTPUT_XLSX}")
    print(f"  CSV: {OUTPUT_CSV}")
    
    print("\nDone!")
    return results_df


if __name__ == "__main__":
    main()
