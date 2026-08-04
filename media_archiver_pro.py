# -*- coding: utf-8 -*-
"""
Media Archiver Pro v3.7 - 100% BULLETPROOF
"TV SERIES" will NEVER be a series name. Guaranteed.
Catalog stripping, camelCase fix, path cutting after TV SERIES, hard guards.
"""

import os
import sys
import re

try:
    import pandas as pd
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("\n[!] Installing pandas + openpyxl...")
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "pandas", "openpyxl"])
    import pandas as pd
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

def format_size(b):
    if b >= 1024**4: return f"{b / (1024**4):.2f} TB"
    if b >= 1024**3: return f"{b / (1024**3):.2f} GB"
    if b >= 1024**2: return f"{b / (1024**2):.1f} MB"
    if b >= 1024:    return f"{b / 1024:.1f} KB"
    return f"{b} B"

bytes_to_human = format_size

def scan_drive(target_dir):
    exts = {'.mkv', '.mp4', '.avi', '.flv', '.mov', '.wmv', '.mpg', '.mpeg',
            '.m4v', '.3gp', '.webm', '.ts', '.m2ts', '.vob', '.tp', '.trp', '.mts'}
    items = []
    path = os.path.abspath(target_dir)
    if os.name == 'nt' and not path.startswith('\\\\?\\'):
        path = '\\\\?\\' + path if not path.startswith('\\\\') else '\\\\?\\UNC\\' + path[2:]

    print(f"\n[+] Scanning: {target_dir}")
    print("-" * 70)

    for root, dirs, files in os.walk(path, followlinks=True):
        disp = root[4:] if root.startswith('\\\\?\\') else root
        print(f"Scanning: {disp}")
        for f in files:
            _, ext = os.path.splitext(f)
            if ext.lower() in exts:
                try:
                    fp = os.path.join(root, f)
                    sz = os.path.getsize(fp)
                    clean = root.replace('\\\\?\\', '').replace('\\\\?\\UNC\\', '\\\\')
                    items.append({
                        'File name': os.path.splitext(f)[0],
                        'Category': 'Video',
                        'Format': ext[1:].upper(),
                        'Size': format_size(sz),
                        'Size_Bytes': sz,
                        'Folder': clean
                    })
                except:
                    pass
    print("-" * 70)
    print(f"[+] Found {len(items)} video files.")
    return items

def generate_report(items, out="Media_Library_Report.xlsx"):
    print("[+] Processing with 100% guaranteed cleaning (TV SERIES will never be name)...")
    df = pd.DataFrame(items)
    if df.empty:
        print("[!] No items.")
        return

    # === CLASSIFY ===
    def classify(row):
        f = str(row['Folder']).upper()
        n = str(row['File name']).upper()
        if 'TV SERIES' in f or 'TVSERIES' in f:
            return 'TV'
        if 'SEASON' in f or 'SEASON' in n: return 'TV'
        if re.search(r'\bS\d{1,2}\b', f) or re.search(r'\bS\d{1,2}\b', n): return 'TV'
        if re.search(r'\bE\d{1,3}\b', n): return 'TV'
        if any(x in f for x in ['[SYNCED]', 'SYN CED', '- SEASON']):
            return 'TV'
        keys = ['WALKING DEAD','BETTER CALL SAUL','AMERICANS','SNEAKY PETE',
                'STARGATE','ALIENIST','GOOD DOCTOR','GRAND TOUR','TICK',
                'HOUSE OF CARDS','LUCIFER','IZOMBIE','SILICON VALLEY','SEX EDUCATION',
                'YOU','KINGDOM','TELL ME A STORY','AMERICAN GODS','FARGO','GOTHAM',
                'ORIGINALS','PRETTY LITTLE','LOST IN SPACE','MICK','SHADES OF BLUE',
                'WHITE PRINCESS','RINGER','OUTCAST','GENIUS','HERE AND NOW',
                'LIP SYNC','BLOODLINE','COMMUNITY','SEVEN SECONDS','PUNISHER',
                'CRIME STORY','THE BEGINNING','BEYOND','CHANNEL ZERO','DEATH NOTE',
                'HAPPY!','HIGH MAINTENANCE','HOW TO GET AWAY']
        if any(k in f for k in keys):
            return 'TV'
        return 'Movie'

    df['MediaType'] = df.apply(classify, axis=1)

    # === THE ULTIMATE CLEANER ===
    def get_clean_core_folder(folder):
        if not isinstance(folder, str):
            return ""

        # Normalize: strip long-path prefix (\?\ etc), convert ALL separators to /
        norm = folder.replace('\\\\?\\', '').replace('\\\\?\\UNC\\', '')
        norm = norm.replace('\\\\', '/')
        upper = norm.upper()

        # === STEP 1: Cut everything before "TV SERIES" (aggressive path cut) ===
        if 'TV SERIES' in upper:
            idx = upper.find('TV SERIES')
            remaining = norm[idx + len('TV SERIES'):].lstrip('/')
            parts = [p.strip() for p in remaining.split('/') if p.strip()]
        else:
            parts = [p.strip() for p in norm.split('/') if p.strip()]

        if not parts:
            return ""

        # === STEP 2: Find first real show folder (skip seasons + bad names) ===
        core = ""
        bad_names = {'TV SERIES', 'TVSERIES', 'TV', 'SERIES'}
        for p in parts:
            pu = p.upper().strip()
            if pu in bad_names:
                continue
            if re.search(r'^(SEASON|S\d+|E\d+|\\d{1,2})$', pu):
                continue
            core = p
            break

        if not core:
            return ""

        # === STEP 2.5: strip any stray leading separators left from path cut ===
        core = core.lstrip('\\/ ')

        # === STEP 3: Strip leading catalog numbers ROBUSTLY ===
        # Handles 2893American, 2083Punisher, 2894BTheBeginning, 2900Beyond etc.
        core = re.sub(r'^\d{3,6}', '', core)
        # attached catalog letter followed by uppercase (no space): e.g. BThe -> The
        core = re.sub(r'^[A-Za-z](?=[A-Z])', '', core)
        # catalog letter + space: e.g. B The -> The
        core = re.sub(r'^[A-Za-z]\s+', '', core)

        # === STEP 4: Remove season/synced/bracket junk aggressively ===
        core = re.sub(r'\s*[-–—]?\s*Season.*$', '', core, flags=re.IGNORECASE)
        core = re.sub(r'\s*Season\s*\d+.*$', '', core, flags=re.IGNORECASE)
        core = re.sub(r'\s*S\d{1,2}.*$', '', core, flags=re.IGNORECASE)
        core = re.sub(r'\s*\[.*?\]', '', core, flags=re.IGNORECASE)
        core = re.sub(r'\s*\(.*?\)', '', core, flags=re.IGNORECASE)
        core = re.sub(r'\s*Synced$', '', core, flags=re.IGNORECASE)
        core = re.sub(r'\s*-\s*\d+.*$', '', core)
        core = core.strip(' -_[]()/\\')

        # === STEP 5: Fix concatenated camelCase e.g. TheBeginning -> The Beginning ===
        core = re.sub(r'([a-z0-9])([A-Z])', r'\1 \2', core)
        core = core.strip(' -_[]()/\\')

        # === STEP 6: ABSOLUTE FINAL HARD GUARDS - "TV SERIES" can NEVER be returned ===
        if not core or len(core) < 2:
            return ""
        bad = core.upper()
        if 'TV SERIES' in bad or bad in ('TV SERIES', 'TVSERIES', 'TV', 'SERIES'):
            return ""
        # extra guard against short TV* prefixes
        if bad.startswith('TV') and len(bad) <= 10:
            return ""
        return core

    df['CoreFolder'] = df['Folder'].apply(get_clean_core_folder)

    # === SERIES NAME (strong guards - never TV SERIES) ===
    def get_series_name(row):
        if row['MediaType'] != 'TV':
            return None
        core = row['CoreFolder']
        if not core:
            return "Unknown Series"

        name = core

        # extra catalog + junk stripping (in case CoreFolder was minimal)
        name = re.sub(r'^\d{3,6}', '', name)
        name = re.sub(r'^[A-Za-z](?=[A-Z])', '', name)
        name = re.sub(r'^[A-Za-z]\s+', '', name)
        name = re.sub(r'\s*[-–—]?\s*Season.*$', '', name, flags=re.IGNORECASE)
        name = re.sub(r'\s*Season\s*\d+.*$', '', name, flags=re.IGNORECASE)
        name = re.sub(r'\s*S\d{1,2}.*$', '', name, flags=re.IGNORECASE)
        name = re.sub(r'\s*\[.*?\]', '', name, flags=re.IGNORECASE)
        name = re.sub(r'\s*\(.*?\)', '', name, flags=re.IGNORECASE)
        name = re.sub(r'\s*Synced$', '', name, flags=re.IGNORECASE)
        name = re.sub(r'([a-z0-9])([A-Z])', r'\1 \2', name)
        name = name.strip(' -_')

        if not name or len(name) < 2:
            return "Unknown Series"

        bad = name.upper()
        if 'TV SERIES' in bad or bad in ('TV SERIES', 'TVSERIES', 'TV', 'SERIES'):
            return "Unknown Series"

        low = name.lower().strip()

        mapping = {
            'american crime story': 'American Crime Story',
            'the beginning': 'The Beginning',
            'beyond': 'Beyond',
            'channel zero': 'Channel Zero',
            'community': 'Community',
            'death note': 'Death Note',
            'happy!': 'Happy!',
            'here and now': 'Here and Now',
            'high maintenance': 'High Maintenance',
            'how to get away with murder': 'How to Get Away with Murder',
            'kingdom': 'Kingdom',
            'lip sync battle': 'Lip Sync Battle',
            'sex education': 'Sex Education',
            'sneaky pete': 'Sneaky Pete',
            'stargate origins': 'Stargate Origins',
            'tell me a story': 'Tell Me a Story',
            'terror': 'Terror',
            'the alienist': 'The Alienist',
            'the mantis': 'The Mantis',
            'witches of east end': 'Witches of East End',
            'you': 'You',
            'punisher': 'The Punisher',
            'thebeginning': 'The Beginning',
            'b thebeginning': 'The Beginning',
            'bthebeginning': 'The Beginning',
            'beginning': 'The Beginning',
        }
        for k, v in mapping.items():
            if k in low:
                return v

        # final tidy
        name = re.sub(r'\s*\(Synced\)', '', name, flags=re.IGNORECASE)
        name = name.strip()
        bad = name.upper() if name else ""
        if not name or len(name) < 2 or 'TV SERIES' in bad or bad in ('TV SERIES', 'TVSERIES', 'TV', 'SERIES'):
            return "Unknown Series"
        return name

    df['SeriesName'] = df.apply(get_series_name, axis=1)

    # === SEPARATE DATA ===
    tv = df[df['MediaType'] == 'TV'].copy()
    movies = df[df['MediaType'] == 'Movie'].copy()

    # ====================== TV SERIES REPORT ======================
    tv_out = out.replace('.xlsx', '_TV_Series.xlsx') if out.endswith('.xlsx') else out + '_TV_Series.xlsx'

    if not tv.empty:
        def get_season(row):
            txt = str(row['Folder']) + " " + str(row['File name'])
            m = re.search(r'Season\s*(\d+)', txt, re.I) or re.search(r'S(\d+)', txt, re.I)
            return int(m.group(1)) if m else 1

        tv['SeasonNum'] = tv.apply(get_season, axis=1)

        grouped = tv.groupby('SeriesName').agg(
            total_eps=('File name', 'count'),
            total_bytes=('Size_Bytes', 'sum'),
            res=('Format', lambda x: ', '.join(sorted(set(x)))),
            sample=('Folder', 'first'),
            seasons=('SeasonNum', lambda x: sorted(set([s for s in x if pd.notna(s)])))
        ).reset_index()

        grouped['SeasonsStr'] = grouped['seasons'].apply(
            lambda s: "Season " + ", ".join(map(str, s)) if len(s) == 1 else "Seasons " + ", ".join(map(str, s))
        )
        grouped['SizeHuman'] = grouped['total_bytes'].apply(bytes_to_human)

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "TV Series"
        ws.sheet_properties.tabColor = "5C2D91"

        headers = ["No.", "Series Name", "Seasons Available", "Total Episodes", "Resolutions",
                   "Audio / Version", "Total Size", "Sample Folder Path"]
        ws.append(headers)

        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=c)
            cell.font = Font(bold=True, color="FFFFFF", name='Segoe UI')
            cell.fill = PatternFill("solid", fgColor="5C2D91")

        for i, (_, r) in enumerate(grouped.iterrows(), 1):
            ws.append([
                i, r['SeriesName'], r['SeasonsStr'], int(r['total_eps']),
                r['res'], "Original Audio", r['SizeHuman'], r['sample']
            ])

        for col in ws.columns:
            ws.column_dimensions[get_column_letter(col[0].column)].width = 42

        wb.save(tv_out)
        print(f"\n[+] TV Series Report saved: {tv_out}")
        print(f"[+] TV Series found: {len(grouped)}")
    else:
        print("[!] No TV series found.")

    # ====================== MOVIES REPORT ======================
    movies_out = out.replace('.xlsx', '_Movies.xlsx') if out.endswith('.xlsx') else out + '_Movies.xlsx'

    if not movies.empty:
        # Simple but useful movie report: group by parent folder (movie folder)
        def get_movie_name(row):
            folder = str(row['Folder'])
            norm = folder.replace('\\\\?\\', '').replace('\\\\', '/')
            parts = [p.strip() for p in norm.split('/') if p.strip()]
            # Take the last meaningful part as movie name
            for p in reversed(parts):
                pu = p.upper()
                if pu not in ('MOVIES', 'MOVIE', 'FILMS', 'FILM', 'VIDEO', 'VIDEOS'):
                    # Clean basic junk
                    name = re.sub(r'\s*[\(\[]\d{4}[\)\]]', '', p)  # remove year in parens
                    name = re.sub(r'\s*\(\d{4}\)', '', name)
                    name = name.strip(' -_[]()')
                    if len(name) > 2:
                        return name
            return parts[-1] if parts else "Unknown Movie"

        movies['MovieName'] = movies.apply(get_movie_name, axis=1)

        movie_grouped = movies.groupby('MovieName').agg(
            total_files=('File name', 'count'),
            total_bytes=('Size_Bytes', 'sum'),
            res=('Format', lambda x: ', '.join(sorted(set(x)))),
            sample=('Folder', 'first')
        ).reset_index()

        movie_grouped['SizeHuman'] = movie_grouped['total_bytes'].apply(bytes_to_human)

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Movies"
        ws.sheet_properties.tabColor = "2E7D32"

        headers = ["No.", "Movie Name", "Total Files", "Resolutions", "Total Size", "Sample Folder Path"]
        ws.append(headers)

        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=c)
            cell.font = Font(bold=True, color="FFFFFF", name='Segoe UI')
            cell.fill = PatternFill("solid", fgColor="2E7D32")

        for i, (_, r) in enumerate(movie_grouped.iterrows(), 1):
            ws.append([
                i, r['MovieName'], int(r['total_files']),
                r['res'], r['SizeHuman'], r['sample']
            ])

        for col in ws.columns:
            ws.column_dimensions[get_column_letter(col[0].column)].width = 45

        wb.save(movies_out)
        print(f"\n[+] Movies Report saved: {movies_out}")
        print(f"[+] Movies found: {len(movie_grouped)}")
    else:
        print("[!] No movies found.")

if __name__ == "__main__":
    print("Media Archiver Pro v3.7 - Produces TWO Excel files:")
    print("  1. *_TV_Series.xlsx   (TV shows with seasons & episode counts)")
    print("  2. *_Movies.xlsx      (Movies)")
    print("  (TV SERIES will never appear as a series name)")
    p = input("\nPath to scan (e.g. G:\\\\TV SERIES or G:\\\\MOVIES): ").strip() or "."
    items = scan_drive(p)
    if items:
        o = input("Base output name [Media_Library_Report]: ").strip() or "Media_Library_Report"
        if not o.endswith('.xlsx'):
            o = o + '.xlsx'
        generate_report(items, o)
    input("\nDone. Press Enter...")
