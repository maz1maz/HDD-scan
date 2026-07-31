# -*- coding: utf-8 -*-
"""
Media Archiver Pro (v1.3) - Bulletproof & Custom Exclusions
-----------------------------------------------------------
A unified tool to scan your hard drive and generate a beautifully styled,
consolidated Excel media report (Movies and TV Series) completely in English.
Handles folders with only movies or only TV series, and prevents generic root
folders (like 'File', 'UHD', 'Archive') from being treated as movie titles.

Author: Arena.ai AI Assistant
Date: 2026
"""

import os
import sys
import re
import csv

# --- AUTO-INSTALL DEPENDENCIES ---
try:
    import pandas as pd
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("\n[!] Required libraries (pandas or openpyxl) are missing.")
    print("[-] Attempting to install them automatically using pip...")
    import subprocess
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "pandas", "openpyxl"])
        import pandas as pd
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter
        print("[+] Libraries installed successfully!\n")
    except Exception as e:
        print(f"[x] Auto-installation failed: {e}")
        print("[!] Please install them manually by opening command prompt/terminal and typing:")
        print("    pip install pandas openpyxl")
        input("\nPress Enter to exit...")
        sys.exit(1)


# --- FORMAT SIZE ---
def format_size(bytes_size):
    if bytes_size >= 1024 * 1024 * 1024 * 1024:
        return f"{bytes_size / (1024 * 1024 * 1024 * 1024):.2f} TB"
    elif bytes_size >= 1024 * 1024 * 1024:
        return f"{bytes_size / (1024 * 1024 * 1024):.2f} GB"
    elif bytes_size >= 1024 * 1024:
        return f"{bytes_size / (1024 * 1024):.1f} MB"
    elif bytes_size >= 1024:
        return f"{bytes_size / 1024:.1f} KB"
    else:
        return f"{bytes_size} B"

# Alias to prevent NameError
bytes_to_human = format_size

def parse_size_to_bytes(size_str):
    if not isinstance(size_str, str):
        return 0
    size_str = size_str.strip()
    match = re.match(r'^([\d\.]+)\s*(GB|MB|KB|B)$', size_str, re.IGNORECASE)
    if not match:
        return 0
    val = float(match.group(1))
    unit = match.group(2).upper()
    if unit == 'GB':
        return int(val * 1024 * 1024 * 1024)
    elif unit == 'MB':
        return int(val * 1024 * 1024)
    elif unit == 'KB':
        return int(val * 1024)
    else:
        return int(val)


# --- SCAN TARGET DIRECTORY ---
def scan_drive(target_dir):
    # Extremely comprehensive video formats
    video_exts = {
        '.mkv', '.mp4', '.avi', '.flv', '.mov', '.wmv', '.mpg', '.mpeg', 
        '.m4v', '.3gp', '.webm', '.ts', '.m2ts', '.vob', '.tp', '.trp', '.mts'
    }
    book_exts = {'.pdf', '.epub', '.mobi', '.djvu', '.cbz', '.cbr'}
    
    scanned_items = []
    skipped_folders = []
    
    # Standardize path for Windows long paths bypass (\\?\ prefix)
    scan_path = os.path.abspath(target_dir)
    if os.name == 'nt' and not scan_path.startswith('\\\\?\\'):
        if scan_path.startswith('\\\\'):
            scan_path = '\\\\?\\UNC\\' + scan_path[2:]
        else:
            scan_path = '\\\\?\\' + scan_path

    print(f"\n[+] Starting scan on: {target_dir}")
    print("[+] Bypassing path limits and following shortcuts...")
    print("--------------------------------------------------------------------------------")
    
    count = 0
    def on_walk_error(err):
        skipped_folders.append(err.filename)

    for root, dirs, files in os.walk(scan_path, followlinks=True, onerror=on_walk_error):
        # Print directory progress
        display_root = root
        if display_root.startswith('\\\\?\\'):
            display_root = display_root[4:]
        print(f"Scanning folder: {display_root}")
        
        for file in files:
            name, ext = os.path.splitext(file)
            ext_lower = ext.lower()
            
            category = None
            if ext_lower in video_exts:
                category = "Video"
            elif ext_lower in book_exts:
                category = "Book"
                
            if category:
                file_path = os.path.join(root, file)
                try:
                    size_bytes = os.path.getsize(file_path)
                    size_human = format_size(size_bytes)
                    
                    clean_root = root
                    if clean_root.startswith('\\\\?\\UNC\\'):
                        clean_root = '\\\\' + clean_root[8:]
                    elif clean_root.startswith('\\\\?\\'):
                        clean_root = clean_root[4:]
                    
                    scanned_items.append({
                        'File name': name,
                        'Category': category,
                        'Format': ext_lower[1:].upper(),
                        'Size': size_human,
                        'Size_Bytes': size_bytes,
                        'Folder': clean_root
                    })
                    count += 1
                except Exception:
                    continue
                    
    print("--------------------------------------------------------------------------------")
    print(f"[+] Scan complete! Found {len(scanned_items)} media files.")
    if skipped_folders:
        print(f"[!] Skipped {len(skipped_folders)} folders due to permission issues.")
    return scanned_items


# --- PROCESS DATA AND GENERATE EXCEL ---
def generate_report(items, output_filename="Media_Library_Report.xlsx"):
    print("[+] Processing data and consolidating duplicates...")
    df = pd.DataFrame(items)
    
    if df.empty:
        print("[!] No media items to process.")
        return
    
    # TV vs Movie classification
    def classify_item(row):
        folder = str(row['Folder'])
        filename = str(row['File name'])
        
        is_tv = False
        if 'SEASON' in folder.upper() or 'SEASON' in filename.upper():
            is_tv = True
        elif re.search(r'\b(S\d\d|S\d+E\d+)\b', folder, re.IGNORECASE):
            is_tv = True
        elif re.search(r'\b(S\d\dE\d\d|S\d+E\d+)\b', filename, re.IGNORECASE):
            is_tv = True
        elif 'MdrnFmly' in filename or 'Sherlock' in filename or 'MdMn' in filename:
            is_tv = True
            
        return 'TV' if is_tv else 'Movie'

    df['MediaType'] = df.apply(classify_item, axis=1)

    # Clean core folder name (with extended exclusions for generic folder names)
    def get_clean_core_folder(folder):
        if not isinstance(folder, str):
            return ""
        
        # Extended list of generic terms to exclude
        exclude_terms = {
            'H:', 'G:', 'D:', 'C:', 'E:', 'F:', 'I:', 'J:', 'U:', 'V:', 'W:', 'X:', 'Y:', 'Z:',
            'TV', 'ARCHIVE', 'COPY', 'M', '2000-2020', 'TEMP',
            'FILE', 'FILES', 'UHD', 'VIDEO', 'VIDEOS', 'MOVIE', 'MOVIES',
            'DOWNLOAD', 'DOWNLOADS', 'NEW FOLDER', 'NEW', 'MEDIA'
        }
        
        parts = folder.split('\\')
        filtered_parts = []
        for p in parts:
            p_strip = p.strip()
            if not p_strip:
                continue
            p_upper = p_strip.upper()
            
            # Clean letter drives with trailing colons
            p_upper_clean = re.sub(r':[\\/]?$', ':', p_upper)
            
            if p_upper in exclude_terms or p_upper_clean in exclude_terms:
                continue
            if re.search(r'^(SEASON|S\d+|SERIES)\b', p_upper):
                continue
            filtered_parts.append(p_strip)
            
        if filtered_parts:
            return filtered_parts[0]
        return ""

    df['CoreFolder'] = df['Folder'].apply(get_clean_core_folder)

    # Extract Series Name
    def get_series_name(row):
        if row['MediaType'] != 'TV':
            return None
        core = row['CoreFolder']
        if not core:
            return "Unknown Series"
        
        core = re.sub(r'^\d{4}\s*', '', core)
        core = re.sub(r'\s*\(\d{4}[–\d]*\).*', '', core)
        core = re.sub(r'\s*\b\d{4}\b.*', '', core)
        core = re.sub(r'\s*-\s*Season.*', '', core, flags=re.IGNORECASE)
        core = re.sub(r'\s*Season.*', '', core, flags=re.IGNORECASE)
        core = re.sub(r'\s*S\d+.*', '', core, flags=re.IGNORECASE)
        
        series_candidate = core.strip()
        series_lower = series_candidate.lower()
        
        if 'mdrnfmly' in series_lower or 'modern family' in series_lower:
            return 'Modern Family'
        if 'mdmn' in series_lower or 'mad men' in series_lower:
            return 'Mad Men'
        if 'twin peaks' in series_lower:
            return 'Twin Peaks'
        if 'sherlock' in series_lower:
            return 'Sherlock'
        if 'luther' in series_lower or 'lthr' in series_lower:
            return 'Luther'
        if 'walking dead' in series_lower:
            return 'The Walking Dead'
        return series_candidate

    df['SeriesName'] = df.apply(get_series_name, axis=1)

    # Extract Movie Title and Year (Smart Year/Title parser)
    def get_movie_info(row):
        if row['MediaType'] != 'Movie':
            return None, None
        core = row['CoreFolder']
        filename = str(row['File name'])
        
        # Determine year
        year = None
        year_match = re.search(r'\b(19\d\d|20\d\d)\b', core) if core else None
        if year_match:
            year = int(year_match.group(1))
        else:
            year_match_f = re.search(r'\b(19\d\d|20\d\d)\b', filename)
            if year_match_f:
                year = int(year_match_f.group(1))
                
        # Determine title
        if core:
            title = core
        else:
            title = filename
            
        title = re.sub(r'^\d{4}\s*', '', title)
        title = re.sub(r'\s*\(\d{4}\).*', '', title)
        title = re.sub(r'\s*\b\d{4}\b.*', '', title)
        
        # Clean up tags and symbols if we used filename as title
        if not core:
            title = re.sub(r'[\._]1080p.*', '', title, flags=re.IGNORECASE)
            title = re.sub(r'[\._]720p.*', '', title, flags=re.IGNORECASE)
            title = re.sub(r'[\._]2160p.*', '', title, flags=re.IGNORECASE)
            title = re.sub(r'[\._]4k.*', '', title, flags=re.IGNORECASE)
            title = re.sub(r'[\._]WEB-DL.*', '', title, flags=re.IGNORECASE)
            title = re.sub(r'[\._]BluRay.*', '', title, flags=re.IGNORECASE)
            title = re.sub(r'[\._]HDTV.*', '', title, flags=re.IGNORECASE)
            title = re.sub(r'[\._]DVDRip.*', '', title, flags=re.IGNORECASE)
            title = re.sub(r'[\._]XviD.*', '', title, flags=re.IGNORECASE)
            title = re.sub(r'[\._]Farsi.*', '', title, flags=re.IGNORECASE)
            title = re.sub(r'[\._]Dubbed.*', '', title, flags=re.IGNORECASE)
            title = re.sub(r'[\._]', ' ', title)
            
        title = title.strip()
        if not title:
            title = "Unknown Movie"
            
        return title, year

    m_details = df.apply(get_movie_info, axis=1)
    df['MovieTitle'] = [m[0] for m in m_details]
    df['MovieYear'] = [m[1] for m in m_details]

    # Resolutions
    def get_resolution(row):
        filename = str(row['File name'])
        folder = str(row['Folder'])
        res_match = re.search(r'(1080p|720p|2160p|4k|480p|576p)', filename, re.IGNORECASE)
        if res_match:
            return res_match.group(1).lower()
        res_match_f = re.search(r'(1080p|720p|2160p|4k|480p|576p)', folder, re.IGNORECASE)
        if res_match_f:
            return res_match_f.group(1).lower()
        return 'Unknown'

    df['Resolution'] = df.apply(get_resolution, axis=1)

    # Farsi dubbed
    def get_farsi_dubbed(row):
        filename = str(row['File name']).lower()
        folder = str(row['Folder']).lower()
        if 'farsi' in filename or 'farsi' in folder:
            return True
        if 'fa dub' in filename or 'fa dub' in folder or 'fa  dub' in filename or 'fa  dub' in folder:
            return True
        if 'dubbed' in filename or 'dubbed' in folder:
            return True
        return False

    df['FarsiDubbed'] = df.apply(get_farsi_dubbed, axis=1)

    # Extract Season & Episode
    def extract_season_episode(row):
        if row['MediaType'] != 'TV':
            return None, None
        filename = str(row['File name'])
        folder = str(row['Folder'])
        season = None
        episode = None
        
        se_match = re.search(r'S(\d+)\s*E(\d+)', filename, re.IGNORECASE)
        if se_match:
            return int(se_match.group(1)), int(se_match.group(2))
            
        se_match_f = re.search(r'S(\d+)\s*E(\d+)', folder, re.IGNORECASE)
        if se_match_f:
            return int(se_match_f.group(1)), int(se_match_f.group(2))

        season_match = re.search(r'Season\s*(\d+)', folder, re.IGNORECASE)
        if season_match:
            season = int(season_match.group(1))
        else:
            season_match_s = re.search(r'\bS(\d+)\b', folder, re.IGNORECASE)
            if season_match_s:
                season = int(season_match_s.group(1))
                
        ep_match = re.search(r'\bE(\d+)\b', filename, re.IGNORECASE)
        if ep_match:
            episode = int(ep_match.group(1))
        else:
            ep_match_2 = re.search(r'Ep(?:isode)?\s*(\d+)', filename, re.IGNORECASE)
            if ep_match_2:
                episode = int(ep_match_2.group(1))
        return season, episode

    se_info = df.apply(extract_season_episode, axis=1)
    df['Season'] = [s[0] for s in se_info]
    df['Episode'] = [s[1] for s in se_info]


    # --- CONSOLIDATE MOVIES ---
    df_movies = df[df['MediaType'] == 'Movie'].copy()
    if df_movies.empty:
        grouped_movies = pd.DataFrame(columns=[
            'MovieTitle', 'MovieYear', 'files_count', 'total_size_bytes', 
            'resolutions', 'formats', 'dubbed_count', 'folders', 'Description', 'DubbedStatus', 'SizeHuman'
        ])
    else:
        grouped_movies = df_movies.groupby(['MovieTitle', 'MovieYear'], dropna=False).agg(
            files_count=('File name', 'count'),
            total_size_bytes=('Size_Bytes', 'sum'),
            resolutions=('Resolution', lambda x: ', '.join(sorted(x.unique()))),
            formats=('Format', lambda x: ', '.join(sorted(x.unique()))),
            dubbed_count=('FarsiDubbed', 'sum'),
            folders=('Folder', lambda x: ' | '.join(sorted(x.unique())))
        ).reset_index()

        def get_movie_description_en(row):
            cnt = int(row['files_count'])
            res_list = str(row['resolutions']).split(', ')
            dub_cnt = int(row['dubbed_count'])
            parts = []
            if cnt > 1:
                parts.append(f"{cnt} separate files")
            if len(res_list) > 1:
                parts.append(f"Qualities: {', '.join(res_list)}")
            else:
                parts.append(f"Quality {res_list[0]}")
            if dub_cnt == 0:
                parts.append("Original Audio")
            elif dub_cnt == cnt:
                parts.append("Farsi Dubbed")
            else:
                parts.append("Dual Versions (Farsi Dubbed + Original)")
            return " | ".join(parts)

        grouped_movies['Description'] = grouped_movies.apply(get_movie_description_en, axis=1)

        def get_movie_dubbed_status_en(row):
            cnt = int(row['files_count'])
            dub_cnt = int(row['dubbed_count'])
            if dub_cnt == 0:
                return "Original Audio"
            elif dub_cnt == cnt:
                return "Farsi Dubbed"
            else:
                return "Dual Audio"

        grouped_movies['DubbedStatus'] = grouped_movies.apply(get_movie_dubbed_status_en, axis=1)
        grouped_movies['SizeHuman'] = grouped_movies['total_size_bytes'].apply(bytes_to_human)
        grouped_movies = grouped_movies.sort_values(by='MovieTitle')


    # --- CONSOLIDATE TV SERIES ---
    df_tv = df[df['MediaType'] == 'TV'].copy()
    if df_tv.empty:
        ultra_tv = pd.DataFrame(columns=[
            'SeriesName', 'SeasonsDisplay', 'total_episodes', 'resolutions', 
            'DubbedStatus', 'SizeHuman', 'breakdown_str', 'sample_folder'
        ])
    else:
        grouped_seasons = df_tv.groupby(['SeriesName', 'Season']).agg(
            ep_count=('Episode', 'count'),
            min_ep=('Episode', 'min'),
            max_ep=('Episode', 'max'),
            size_bytes=('Size_Bytes', 'sum'),
            dub_count=('FarsiDubbed', 'sum')
        ).reset_index()

        def build_season_detail_string_en(row):
            s_num = int(row['Season']) if pd.notna(row['Season']) else "N/A"
            cnt = int(row['ep_count'])
            mn = row['min_ep']
            mx = row['max_ep']
            
            if pd.isna(mn) or pd.isna(mx):
                ep_range = f"{cnt} episodes"
            else:
                mn, mx = int(mn), int(mx)
                ep_range = f"Ep {mn}" if mn == mx else f"Ep {mn}-{mx} ({cnt} eps)"
                    
            dub_cnt = int(row['dub_count'])
            dub_desc = "Farsi Dubbed" if dub_cnt == cnt else (f"Dubbed ({dub_cnt} eps)" if dub_cnt > 0 else "Original")
            return f"Season {s_num} [{ep_range} - {dub_desc}]"

        grouped_seasons['DetailStr'] = grouped_seasons.apply(build_season_detail_string_en, axis=1)

        ultra_tv = df_tv.groupby('SeriesName').agg(
            total_episodes=('File name', 'count'),
            total_size_bytes=('Size_Bytes', 'sum'),
            resolutions=('Resolution', lambda x: ', '.join(sorted(x.unique()))),
            dub_count=('FarsiDubbed', 'sum'),
            sample_folder=('Folder', 'first')
        ).reset_index()

        seasons_list = grouped_seasons.groupby('SeriesName').agg(
            seasons_avail=('Season', lambda x: ', '.join(sorted([str(int(s)) for s in x.dropna().unique()], key=int))),
            breakdown_str=('DetailStr', lambda x: ' | '.join(x.tolist()))
        ).reset_index()

        ultra_tv = pd.merge(ultra_tv, seasons_list, on='SeriesName', how='left')

        def get_seasons_display_en(val):
            if not val:
                return "N/A"
            seasons = str(val).split(', ')
            return f"Season {seasons[0]}" if len(seasons) == 1 else f"Seasons {', '.join(seasons)}"

        ultra_tv['SeasonsDisplay'] = ultra_tv['seasons_avail'].apply(get_seasons_display_en)

        def get_ultra_dubbed_status_en(row):
            cnt = int(row['total_episodes'])
            dub_cnt = int(row['dub_count'])
            return "Original Audio" if dub_cnt == 0 else ("Farsi Dubbed" if dub_cnt == cnt else f"Partially Dubbed ({dub_cnt} eps)")

        ultra_tv['DubbedStatus'] = ultra_tv.apply(get_ultra_dubbed_status_en, axis=1)
        ultra_tv['SizeHuman'] = ultra_tv['total_size_bytes'].apply(bytes_to_human)
        ultra_tv = ultra_tv.sort_values(by='SeriesName')


    # --- EXCEL GENERATION LTR ---
    wb = openpyxl.Workbook()

    # Sheet 1: Movies
    ws_movies = wb.active
    ws_movies.title = "Movies"
    ws_movies.views.sheetView[0].showGridLines = True
    ws_movies.sheet_properties.tabColor = "107C41"
    ws_movies.sheet_view.rightToLeft = False

    # Sheet 2: TV Series
    ws_tv = wb.create_sheet(title="TV Series")
    ws_tv.views.sheetView[0].showGridLines = True
    ws_tv.sheet_properties.tabColor = "5C2D91"
    ws_tv.sheet_view.rightToLeft = False

    # Styling
    font_title = Font(name='Segoe UI', size=11, bold=True, color='FFFFFF')
    font_body = Font(name='Segoe UI', size=10)
    fill_movie_header = PatternFill(start_color='107C41', end_color='107C41', fill_type='solid')
    fill_tv_header = PatternFill(start_color='5C2D91', end_color='5C2D91', fill_type='solid')
    fill_dubbed = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
    fill_1080p = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')

    align_center = Alignment(horizontal='center', vertical='center')
    align_left = Alignment(horizontal='left', vertical='center')

    border_thin_side = Side(border_style="thin", color="D9D9D9")
    border_grid = Border(left=border_thin_side, right=border_thin_side, top=border_thin_side, bottom=border_thin_side)

    # Movies Sheet
    headers_movies = ["No.", "Movie Title", "Release Year", "Resolutions", "Audio / Version", "Formats", "Total Size", "File Details", "Files Count", "Folder Paths"]
    ws_movies.append(headers_movies)

    for col_idx, h in enumerate(headers_movies, 1):
        cell = ws_movies.cell(row=1, column=col_idx)
        cell.font = font_title
        cell.fill = fill_movie_header
        cell.alignment = align_center
    ws_movies.row_dimensions[1].height = 28

    if not grouped_movies.empty:
        for idx, (_, r) in enumerate(grouped_movies.iterrows(), 1):
            yr = int(r['MovieYear']) if pd.notna(r['MovieYear']) else "N/A"
            row_data = [
                idx, r['MovieTitle'], yr, r['resolutions'], r['DubbedStatus'],
                r['formats'], r['SizeHuman'], r['Description'], int(r['files_count']), r['folders']
            ]
            ws_movies.append(row_data)
            curr_row = ws_movies.max_row
            ws_movies.row_dimensions[curr_row].height = 22
            
            for col_idx in range(1, len(headers_movies) + 1):
                cell = ws_movies.cell(row=curr_row, column=col_idx)
                cell.font = font_body
                cell.border = border_grid
                if col_idx in [1, 3, 4, 6, 7, 9]:
                    cell.alignment = align_center
                else:
                    cell.alignment = align_left
                    
                if col_idx == 5 and "Dubbed" in str(r['DubbedStatus']):
                    cell.fill = fill_dubbed
                if col_idx == 4 and '1080p' in str(r['resolutions']):
                    cell.fill = fill_1080p

    for col in ws_movies.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value is not None:
                max_len = max(max_len, len(str(cell.value)))
        ws_movies.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 45)

    # TV Series Sheet
    headers_tv = ["No.", "Series Name", "Seasons Available", "Total Episodes", "Resolutions", "Audio / Version", "Total Size", "Season & Episode Breakdown", "Sample Folder Path"]
    ws_tv.append(headers_tv)

    for col_idx, h in enumerate(headers_tv, 1):
        cell = ws_tv.cell(row=1, column=col_idx)
        cell.font = font_title
        cell.fill = fill_tv_header
        cell.alignment = align_center
    ws_tv.row_dimensions[1].height = 28

    if not ultra_tv.empty:
        for idx, (_, r) in enumerate(ultra_tv.iterrows(), 1):
            row_data = [
                idx, r['SeriesName'], r['SeasonsDisplay'], int(r['total_episodes']),
                r['resolutions'], r['DubbedStatus'], r['SizeHuman'], r['breakdown_str'], r['sample_folder']
            ]
            ws_tv.append(row_data)
            curr_row = ws_tv.max_row
            ws_tv.row_dimensions[curr_row].height = 22
            
            for col_idx in range(1, len(headers_tv) + 1):
                cell = ws_tv.cell(row=curr_row, column=col_idx)
                cell.font = font_body
                cell.border = border_grid
                if col_idx in [1, 3, 4, 5, 7]:
                    cell.alignment = align_center
                else:
                    cell.alignment = align_left
                    
                if col_idx == 6 and "Dubbed" in str(r['DubbedStatus']):
                    cell.fill = fill_dubbed
                if col_idx == 5 and '1080p' in str(r['resolutions']):
                    cell.fill = fill_1080p

    for col in ws_tv.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value is not None:
                max_len = max(max_len, len(str(cell.value)))
        ws_tv.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 45)

    wb.save(output_filename)
    print(f"\n[+] Successfully generated beautifully styled English Excel file: '{output_filename}'")
    print("================================================================================")


if __name__ == "__main__":
    print("==========================================================")
    print("        Media Archiver Pro (v1.3) - Offline Tool")
    print("==========================================================")
    
    # Get scan path
    scan_path = input("Enter path or drive letter to scan (e.g. D:\\ or G:\\Archive): ").strip()
    if not scan_path:
        scan_path = "."
        
    if not os.path.exists(scan_path):
        print(f"[x] Error: Path '{scan_path}' does not exist!")
        input("\nPress Enter to exit...")
        sys.exit(1)
        
    # Run scan
    items = scan_drive(scan_path)
    if items:
        out_excel = input("Enter output Excel filename [Default: Media_Library_Report.xlsx]: ").strip()
        if not out_excel:
            out_excel = "Media_Library_Report.xlsx"
        if not out_excel.endswith('.xlsx'):
            out_excel += '.xlsx'
            
        generate_report(items, out_excel)
    else:
        print("[x] No media files found to process.")
        
    input("\nFinished! Press Enter to exit...")
