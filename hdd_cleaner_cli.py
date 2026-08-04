#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import os, sys, argparse, re
if os.name == "nt":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except: pass
try:
    from clean_folder_names import clean_folder_names
except ImportError:
    def clean_folder_names(path: str) -> str:
        if not isinstance(path, str) or not path.strip(): return ""
        norm = path.replace('\\', '/').strip('/')
        parts = [p.strip() for p in norm.split('/') if p.strip()]
        if not parts: return ""
        root_keywords = ['TV SERIES', 'TVSERIES', 'MOVIES', 'MOVIE', 'FILMS', 'FILM']
        root_idx = -1
        for i, p in enumerate(parts):
            if p.upper() in root_keywords: root_idx = i; break
        core = parts[root_idx + 1] if root_idx != -1 and root_idx + 1 < len(parts) else parts[-1]
        core = re.sub(r'^\d{3,6}\s*', '', core.lstrip('\\/ '))
        core = re.sub(r'\s*[-–—]?\s*Season.*$', '', core, flags=re.IGNORECASE)
        core = re.sub(r'\s*\[.*?\]', '', core, flags=re.IGNORECASE)
        core = core.strip(' -_[]/\\')
        core = re.sub(r'([a-z0-9])([A-Z])', r'\1 \2', core).strip()
        if not core or len(core) < 2: return ""
        bad = core.upper()
        if bad in ('TV SERIES', 'TVSERIES', 'TV', 'SERIES') or (bad.startswith('TV') and len(bad) <= 10): return ""
        return core

try:
    import pandas as pd
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "pandas", "openpyxl"])
    import pandas as pd
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

def format_size(b):
    if b >= 1024**4: return f"{b / (1024**4):.2f} TB"
    if b >= 1024**3: return f"{b / (1024**3):.2f} GB"
    if b >= 1024**2: return f"{b / (1024**2):.1f} MB"
    if b >= 1024: return f"{b / 1024:.1f} KB"
    return f"{b} B"

def scan_folder(target_dir, hint=""):
    exts = {'.mkv','.mp4','.avi','.flv','.mov','.wmv','.mpg','.mpeg','.m4v','.3gp','.webm','.ts','.m2ts','.vob','.tp','.trp','.mts'}
    items = []
    path = os.path.abspath(target_dir)
    if os.name == 'nt' and not path.startswith('\\\\?\\'):
        path = '\\\\?\\' + path if not path.startswith('\\\\') else '\\\\?\\UNC\\' + path[2:]
    print(f"[+] Scanning: {target_dir}")
    try:
        for root, dirs, files in os.walk(path, followlinks=True):
            for f in files:
                _, ext = os.path.splitext(f)
                if ext.lower() in exts:
                    try:
                        fp = os.path.join(root, f)
                        sz = os.path.getsize(fp)
                        clean_root = root.replace('\\\\?\\', '').replace('\\\\?\\UNC\\', '\\\\')
                        items.append({'File name': os.path.splitext(f)[0], 'Format': ext[1:].upper(), 'Size_Bytes': sz, 'Folder': clean_root, 'Hint': hint})
                    except: pass
    except Exception as e: print(f"[!] Error: {e}")
    return items

def create_excel(items, out_path, report_type="TV"):
    if not items: return None, 0
    df = pd.DataFrame(items)
    df['MediaType'] = 'TV' if report_type == "TV" else 'Movie'
    df['CleanName'] = df['Folder'].apply(clean_folder_names)
    tv = df[df['MediaType'] == 'TV'].copy()
    movies = df[df['MediaType'] == 'Movie'].copy()
    if report_type == "TV" and not tv.empty:
        def get_season(row):
            txt = str(row['Folder']) + " " + str(row['File name'])
            m = re.search(r'Season\s*(\d+)', txt, re.I) or re.search(r'S(\d+)', txt, re.I)
            return int(m.group(1)) if m else 1
        tv['SeasonNum'] = tv.apply(get_season, axis=1)
        grouped = tv.groupby('CleanName').agg(total_eps=('File name', 'count'), total_bytes=('Size_Bytes', 'sum'), res=('Format', lambda x: ', '.join(sorted(set(x)))), sample=('Folder', 'first'), seasons=('SeasonNum', lambda x: sorted(set(x.dropna())))).reset_index()
        grouped['SeasonsStr'] = grouped['seasons'].apply(lambda s: "Season " + ", ".join(map(str, s)) if len(s) == 1 else "Seasons " + ", ".join(map(str, s)))
        grouped['Size'] = grouped['total_bytes'].apply(format_size)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "TV Series"
        ws.sheet_properties.tabColor = "5C2D91"
        headers = ["No.", "Series Name", "Seasons", "Episodes", "Resolutions", "Size", "Sample Path"]
        ws.append(headers)
        for c in range(1, len(headers)+1):
            cell = ws.cell(row=1, column=c)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="5C2D91")
        for i, r in enumerate(grouped.itertuples(), 1):
            ws.append([i, r.CleanName, r.SeasonsStr, int(r.total_eps), r.res, r.Size, r.sample])
        for col in range(1, 8): ws.column_dimensions[get_column_letter(col)].width = 42
        wb.save(out_path)
        return out_path, len(grouped)
    elif report_type == "Movies" and not movies.empty:
        movies['MovieName'] = movies['CleanName'].apply(lambda x: re.sub(r'\s*[\(\[]\d{4}[\)\]]', '', x).strip())
        grouped = movies.groupby('MovieName').agg(total_files=('File name', 'count'), total_bytes=('Size_Bytes', 'sum'), res=('Format', lambda x: ', '.join(sorted(set(x)))), sample=('Folder', 'first')).reset_index()
        grouped['Size'] = grouped['total_bytes'].apply(format_size)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Movies"
        ws.sheet_properties.tabColor = "2E7D32"
        headers = ["No.", "Movie Name", "Files", "Resolutions", "Size", "Sample Path"]
        ws.append(headers)
        for c in range(1, len(headers)+1):
            cell = ws.cell(row=1, column=c)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="2E7D32")
        for i, r in enumerate(grouped.itertuples(), 1):
            ws.append([i, r.MovieName, int(r.total_files), r.res, r.Size, r.sample])
        for col in range(1, 7): ws.column_dimensions[get_column_letter(col)].width = 42
        wb.save(out_path)
        return out_path, len(grouped)
    return None, 0

def do_rename(target, dry_run=False):
    if not target or not os.path.isdir(target):
        print("[!] مسیر معتبر نیست.")
        return 0, 0
    print("\n" + "=" * 60)
    print("تمیزکاری فولدرها (عدد اول حذف، سال داخل پرانتز حفظ)")
    print("=" * 60)
    renamed = skipped = 0
    for entry in os.listdir(target):
        full_path = os.path.join(target, entry)
        if not os.path.isdir(full_path): continue
        cleaned = clean_folder_names(full_path)
        if not cleaned or cleaned == entry: skipped += 1; continue
        new_path = os.path.join(target, cleaned)
        if os.path.exists(new_path): print(f"[SKIP] وجود دارد: {entry} → {cleaned}"); skipped += 1; continue
        if dry_run:
            print(f"[DRY] تغییر می‌کند: {entry} → {cleaned}")
        else:
            try:
                os.rename(full_path, new_path)
                print(f"[RENAMED] {entry} → {cleaned}")
                renamed += 1
            except Exception as e:
                print(f"[ERROR] {entry}: {e}")
                skipped += 1
    print(f"\nخلاصه تمیزکاری: {renamed} تغییر کرد، {skipped} رد شد")
    return renamed, skipped

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--tv")
    parser.add_argument("--movies")
    parser.add_argument("--out", default=".")
    parser.add_argument("--prefix", default="Media")
    parser.add_argument("--rename", action="store_true")
    parser.add_argument("--dry-run", action="store_true")
    args = parser.parse_args()
    target = args.tv or args.movies
    report_type = "TV" if args.tv else "Movies"
    if not target:
        parser.print_help()
        sys.exit(1)
    if args.rename or args.dry_run:
        do_rename(target, dry_run=args.dry_run)
    print("\n" + "=" * 60)
    print("تولید گزارش اکسل (با نام‌های تمیز شده)")
    print("=" * 60)
    items = scan_folder(target, "TV" if report_type == "TV" else "MOVIE")
    if items:
        out_dir = os.path.abspath(args.out)
        os.makedirs(out_dir, exist_ok=True)
        out_file = os.path.join(out_dir, f"{args.prefix}_{report_type}_Series.xlsx" if report_type == "TV" else f"{args.prefix}_Movies.xlsx")
        path, count = create_excel(items, out_file, report_type)
        if path: print(f"[OK] {count} مورد ذخیره شد → {path}")
        else: print("[!] اکسل ساخته نشد.")
    else: print("[!] هیچ فایلی پیدا نشد.")
    print("\nتمام!")

if __name__ == "__main__": main()
