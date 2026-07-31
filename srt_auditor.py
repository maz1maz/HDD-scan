# -*- coding: utf-8 -*-
"""
Subtitle Auditor Pro (v1.4) - Ultra Smart
------------------------------------------
Advanced subtitling auditing tool with custom constraints:
1. Ignores 'extras', 'extra', 'bonus', 'samples', 'trailers' subfolders.
2. For Movie folders, audits ONLY the LARGEST video file (main movie), ignoring trailers/samples.
3. For TV Series, consolidates results into a concise summary per season (showing missing episode counts).
4. Supports 10+ subtitle extensions: .SRT, .SUB, .IDX, .ASS, .SSA, .TXT, .VOB, .VTT, .SMI, .SAMI, .RT.

Author: Arena.ai AI Assistant
Date: 2026
"""

import os
import sys
import re

# --- AUTO-INSTALL PANDAS ---
try:
    import pandas as pd
except ImportError:
    print("\n[!] Required library (pandas) is missing.")
    print("[-] Attempting to install it automatically using pip...")
    import subprocess
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "pandas"])
        import pandas as pd
        print("[+] pandas installed successfully!\n")
    except Exception as e:
        print(f"[x] Auto-installation failed: {e}")
        print("[!] Please install it manually by opening command prompt/terminal and typing:")
        print("    pip install pandas")
        input("\nPress Enter to exit...")
        sys.exit(1)


def format_size(bytes_size):
    if bytes_size >= 1024 * 1024 * 1024:
        return f"{bytes_size / (1024 * 1024 * 1024):.2f} GB"
    elif bytes_size >= 1024 * 1024:
        return f"{bytes_size / (1024 * 1024):.1f} MB"
    else:
        return f"{bytes_size / 1024:.1f} KB"

def is_farsi_dubbed(filename, folder):
    fn_lower = filename.lower()
    fld_lower = folder.lower()
    if 'farsi' in fn_lower or 'farsi' in fld_lower:
        return True
    if 'fa dub' in fn_lower or 'fa dub' in fld_lower or 'fa  dub' in fn_lower or 'fa  dub' in fld_lower:
        return True
    if 'dubbed' in fn_lower or 'dubbed' in fld_lower:
        return True
    return False

def get_clean_core_folder(folder):
    if not isinstance(folder, str):
        return ""
    folder_clean = re.sub(r'^[a-zA-Z]:Archive\\?', '', folder)
    folder_clean = re.sub(r'^[a-zA-Z]:\\?', '', folder_clean)
    
    parts = folder_clean.split('\\')
    exclude_terms = {'H:', 'TV', 'ARCHIVE', 'COPY', 'M', '2000-2020', 'TEMP'}
    filtered_parts = []
    for p in parts:
        p_strip = p.strip()
        if not p_strip:
            continue
        p_upper = p_strip.upper()
        if p_upper in exclude_terms:
            continue
        if re.search(r'^(SEASON|S\d+|SERIES)\b', p_upper):
            continue
        filtered_parts.append(p_strip)
    if filtered_parts:
        return filtered_parts[0]
    return ""

def get_series_name(core, folder):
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

def extract_season_episode(filename, folder):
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


def audit_subtitles(target_dir):
    video_exts = {
        '.mkv', '.mp4', '.avi', '.flv', '.mov', '.wmv', '.mpg', '.mpeg', 
        '.m4v', '.3gp', '.webm', '.ts', '.m2ts', '.vob', '.tp', '.trp', '.mts'
    }
    
    # Supported subtitle extensions
    subtitle_exts = {
        '.srt', '.sub', '.idx', '.ass', '.ssa', '.txt', '.vob', '.vtt', '.smi', '.sami', '.rt'
    }
    
    # Subfolders to ignore (case-insensitive)
    ignore_folder_patterns = re.compile(r'\\(extras?|bonus|samples?|trailers?)\b', re.IGNORECASE)
    
    missing_movies = []
    missing_tv_episodes = [] 
    
    total_folders_scanned = 0
    total_videos_audited = 0
    
    scan_path = os.path.abspath(target_dir)
    if os.name == 'nt' and not scan_path.startswith('\\\\?\\'):
        if scan_path.startswith('\\\\'):
            scan_path = '\\\\?\\UNC\\' + scan_path[2:]
        else:
            scan_path = '\\\\?\\' + scan_path

    print(f"\n[+] Smart subtitle audit started on: {target_dir}")
    print("[+] Constraint 1: Skipping all 'extra', 'extras', 'bonus', 'sample', 'trailer' directories.")
    print("[+] Constraint 2: Scanning ONLY the largest file (main movie) in Movie folders.")
    print("[+] Constraint 3: Consolidating TV Series missing subtitles by Season.")
    print("--------------------------------------------------------------------------------")
    
    for root, dirs, files in os.walk(scan_path, followlinks=True):
        clean_root_display = root[4:] if root.startswith('\\\\?\\') else root
        if ignore_folder_patterns.search(clean_root_display):
            continue
            
        files_set = {f.lower(): f for f in files}
        video_files = []
        
        for file in files:
            name, ext = os.path.splitext(file)
            ext_lower = ext.lower()
            if ext_lower in video_exts:
                video_files.append(file)
                
        if not video_files:
            continue
            
        total_folders_scanned += 1
        print(f"Auditing folder: {clean_root_display}")
        
        # Classify folder: TV or Movie
        is_tv_folder = False
        for vf in video_files:
            folder_upper = root.upper()
            vf_upper = vf.upper()
            if 'SEASON' in folder_upper or 'SEASON' in vf_upper:
                is_tv_folder = True
                break
            elif re.search(r'\b(S\d\d|S\d+E\d+)\b', folder_upper) or re.search(r'\b(S\d\dE\d\d|S\d+E\d+)\b', vf_upper):
                is_tv_folder = True
                break
            elif 'MDRNFMLY' in vf_upper or 'SHERLOCK' in vf_upper or 'MDMN' in vf_upper or 'H:\\TV' in folder_upper:
                is_tv_folder = True
                break
                
        # --- IF TV SERIES ---
        if is_tv_folder:
            core_folder = get_clean_core_folder(root)
            series_name = get_series_name(core_folder, root)
            
            for file in video_files:
                name, ext = os.path.splitext(file)
                if is_farsi_dubbed(name, root):
                    continue
                    
                total_videos_audited += 1
                
                has_subtitle = False
                for sub_ext in subtitle_exts:
                    sub_filename_lower = f"{name.lower()}{sub_ext}"
                    if sub_filename_lower in files_set:
                        has_subtitle = True
                        break
                        
                if not has_subtitle:
                    season, episode = extract_season_episode(name, root)
                    missing_tv_episodes.append({
                        'series': series_name,
                        'season': season if season is not None else "Unknown",
                        'episode': episode,
                        'filename': file,
                        'folder': clean_root_display
                    })
                    
        # --- IF MOVIE (LARGEST file only) ---
        else:
            largest_file = None
            largest_size = -1
            
            for file in video_files:
                file_path = os.path.join(root, file)
                try:
                    size = os.path.getsize(file_path)
                    if size > largest_size:
                        largest_size = size
                        largest_file = file
                except Exception:
                    continue
                    
            if largest_file:
                total_videos_audited += 1
                name, ext = os.path.splitext(largest_file)
                if is_farsi_dubbed(name, root):
                    continue
                    
                has_subtitle = False
                for sub_ext in subtitle_exts:
                    sub_filename_lower = f"{name.lower()}{sub_ext}"
                    if sub_filename_lower in files_set:
                        has_subtitle = True
                        break
                        
                if not has_subtitle:
                    missing_movies.append({
                        'filename': largest_file,
                        'size': format_size(largest_size),
                        'folder': clean_root_display
                    })
                    
    # --- CONSOLIDATE TV RESULTS BY SERIES & SEASON ---
    tv_df = pd.DataFrame(missing_tv_episodes)
    consolidated_tv = []
    
    if not tv_df.empty:
        grouped_tv = tv_df.groupby(['series', 'season'])
        for (series, season), group in grouped_tv:
            eps_count = len(group)
            
            ep_list = []
            for ep in group['episode'].dropna():
                try:
                    ep_list.append(int(ep))
                except:
                    pass
            ep_list = sorted(list(set(ep_list)))
            
            if ep_list:
                if len(ep_list) > 2 and ep_list[-1] - ep_list[0] == len(ep_list) - 1:
                    ep_range = f"Ep {ep_list[0]}-{ep_list[-1]}"
                else:
                    ep_range = "Ep " + ", ".join([str(e) for e in ep_list])
            else:
                ep_range = f"{eps_count} episodes"
                
            sample_folder = group['folder'].iloc[0]
            consolidated_tv.append({
                'series': series,
                'season': f"Season {season}" if season != "Unknown" else "Unknown Season",
                'range': ep_range,
                'count': eps_count,
                'folder': sample_folder
            })
            
    print("--------------------------------------------------------------------------------")
    print("[+] Audit complete!")
    print(f"    - Total folders audited: {total_folders_scanned}")
    print(f"    - Total main movies & episodes audited: {total_videos_audited}")
    print(f"    - Missing movie subtitles (Main files only): {len(missing_movies)}")
    print(f"    - Missing TV Series seasons: {len(consolidated_tv)}")
    
    return missing_movies, consolidated_tv

def write_report(missing_movies, consolidated_tv, output_filename="missing_subtitles_report.txt"):
    try:
        with open(output_filename, 'w', encoding='utf-8') as f:
            f.write("==================================================================\n")
            f.write("        ULTRA SMART SUBTITLE AUDIT REPORT - DRIECTORY ARCHIVE\n")
            f.write("==================================================================\n\n")
            f.write("Audit Rules Applied:\n")
            f.write("  1. EXCLUDED all folders containing 'extras', 'bonus', 'sample', 'trailer'.\n")
            f.write("  2. Checked ONLY the single largest file (Main Movie) in Movie folders.\n")
            f.write("  3. Consolidated TV Series missing episodes into Season-level summaries.\n")
            f.write("  4. Checked 11 subtitle formats: .SRT, .SUB, .IDX, .ASS, .SSA, .TXT, .VOB, .VTT, .SMI, .SAMI, .RT\n\n")
            
            f.write(f"Summary Statistics:\n")
            f.write(f"-------------------\n")
            f.write(f"Movies Missing Subtitles (Main files only)   : {len(missing_movies)}\n")
            f.write(f"TV Series Seasons with Missing Subtitles      : {len(consolidated_tv)}\n\n")
            
            f.write("==================================================================\n")
            f.write("         1. TV SERIES SEASONS MISSING SUBTITLES\n")
            f.write("==================================================================\n\n")
            
            if not consolidated_tv:
                f.write("No original-language TV Series seasons are missing subtitles!\n\n")
            else:
                for idx, item in enumerate(consolidated_tv, 1):
                    f.write(f"{idx:2d}. {item['series']} - {item['season']}\n")
                    f.write(f"    [Status] : Missing subtitles for {item['range']} ({item['count']} episodes)\n")
                    f.write(f"    [Folder] : {item['folder']}\n")
                    f.write("-" * 80 + "\n")
            f.write("\n")
            
            f.write("==================================================================\n")
            f.write("         2. MOVIES MISSING SUBTITLES (MAIN FILE ONLY)\n")
            f.write("==================================================================\n\n")
            
            if not missing_movies:
                f.write("No original-language Movies are missing subtitles!\n")
            else:
                for idx, item in enumerate(missing_movies, 1):
                    f.write(f"{idx:2d}. {item['filename']} ({item['size']})\n")
                    f.write(f"    [Folder] : {item['folder']}\n")
                    f.write("-" * 80 + "\n")
                    
        print(f"\n[+] Successfully generated subtitle report: '{output_filename}'")
        print("    Please check the report file to see the clean, grouped results!")
    except Exception as e:
        print(f"[x] Error writing report file: {e}")

if __name__ == "__main__":
    print("==========================================================")
    print("    Subtitle Auditor Pro (v1.4) - Ultra Smart Tool")
    print("==========================================================")
    
    scan_path = input("Enter path of Drive H (e.g. H:\\ or H:\\Archive): ").strip()
    if not scan_path:
        scan_path = "."
        
    if not os.path.exists(scan_path):
        print(f"[x] Error: Path '{scan_path}' does not exist!")
        input("\nPress Enter to exit...")
        sys.exit(1)
        
    missing_movies, consolidated_tv = audit_subtitles(scan_path)
    write_report(missing_movies, consolidated_tv)
        
    input("\nFinished! Press Enter to exit...")
