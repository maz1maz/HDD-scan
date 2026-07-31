# -*- coding: utf-8 -*-
"""
Subtitle Encoding Auditor (v1.0)
--------------------------------
Scans your hard drive for all subtitle files (.srt), detects their encoding,
and counts how many have legacy encoding (Windows-1256, etc.) or Arabic letter issues (ي, ك).
Generates a clean text report listing all subtitle files with issues.

Author: Arena.ai AI Assistant
Date: 2026
"""

import os
import sys
import re

# --- AUTO-INSTALL CHARDET ---
try:
    import chardet
except ImportError:
    print("\n[!] Required library (chardet) is missing.")
    print("[-] Attempting to install it automatically using pip...")
    import subprocess
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "chardet"])
        import chardet
        print("[+] chardet installed successfully!\n")
    except Exception as e:
        print(f"[x] Auto-installation failed: {e}")
        print("[!] Please install it manually by opening command prompt/terminal and typing:")
        print("    pip install chardet")
        input("\nPress Enter to exit...")
        sys.exit(1)


def audit_subtitle_files(target_dir):
    print(f"\n[+] Starting Subtitle Encoding Audit on: {target_dir}")
    print("[+] Scanning for .SRT files and analyzing their encoding & character sets...")
    print("--------------------------------------------------------------------------------")
    
    total_subtitles = 0
    legacy_encoding_count = 0
    arabic_chars_count = 0
    total_issues_count = 0
    
    issues_list = []
    
    # Standardize path for Windows long paths bypass (\\?\ prefix)
    scan_path = os.path.abspath(target_dir)
    if os.name == 'nt' and not scan_path.startswith('\\\\?\\'):
        if scan_path.startswith('\\\\'):
            scan_path = '\\\\?\\UNC\\' + scan_path[2:]
        else:
            scan_path = '\\\\?\\' + scan_path

    # Walk through directory
    for root, dirs, files in os.walk(scan_path, followlinks=True):
        # Skip extras/bonus/samples for subtitle auditing too
        if re.search(r'\\(extras?|bonus|samples?|trailers?)\b', root, re.IGNORECASE):
            continue
            
        display_root = root[4:] if root.startswith('\\\\?\\') else root
        print(f"Auditing folder: {display_root}")
        
        for file in files:
            if file.lower().endswith('.srt') and not file.endswith('_UTF8.srt'):
                total_subtitles += 1
                file_path = os.path.join(root, file)
                
                try:
                    # Read raw bytes to detect encoding
                    with open(file_path, 'rb') as f:
                        raw_bytes = f.read()
                        
                    if not raw_bytes:
                        continue
                        
                    # Detect encoding using chardet
                    det = chardet.detect(raw_bytes)
                    encoding = det['encoding']
                    confidence = det['confidence']
                    
                    has_encoding_issue = False
                    has_char_issue = False
                    issue_types = []
                    
                    # 1. Check if encoding is NOT UTF-8/UTF-8-SIG/ASCII
                    if not encoding or encoding.lower() not in ['utf-8', 'utf-8-sig', 'ascii']:
                        has_encoding_issue = True
                        legacy_encoding_count += 1
                        issue_types.append(f"Legacy Encoding ({encoding} with {confidence:.0%} confidence)")
                    
                    # 2. Check for Arabic characters (ي, ك) even if it's UTF-8
                    # Decode text to search
                    text = None
                    if not has_encoding_issue:
                        # Decode as UTF-8
                        try:
                            text = raw_bytes.decode('utf-8-sig')
                        except UnicodeDecodeError:
                            try:
                                text = raw_bytes.decode('utf-8', errors='replace')
                            except Exception:
                                pass
                    else:
                        # Decode with detected or fallback
                        try:
                            text = raw_bytes.decode(encoding)
                        except Exception:
                            # Try Windows-1256 fallback
                            try:
                                text = raw_bytes.decode('windows-1256', errors='replace')
                            except Exception:
                                pass
                                
                    if text:
                        arabic_yeh = text.count('ي')
                        arabic_kaf = text.count('ك')
                        if arabic_yeh > 0 or arabic_kaf > 0:
                            has_char_issue = True
                            arabic_chars_count += 1
                            issue_types.append(f"Arabic characters found ({arabic_yeh} 'ي', {arabic_kaf} 'ك')")
                            
                    if has_encoding_issue or has_char_issue:
                        total_issues_count += 1
                        clean_root = root
                        if clean_root.startswith('\\\\?\\UNC\\'):
                            clean_root = '\\\\' + clean_root[8:]
                        elif clean_root.startswith('\\\\?\\'):
                            clean_root = clean_root[4:]
                            
                        issues_list.append({
                            'filename': file,
                            'encoding': encoding if encoding else "Unknown",
                            'issues': " & ".join(issue_types),
                            'folder': clean_root
                        })
                        
                except Exception as e:
                    print(f"  [x] Error reading {file}: {e}")
                    continue
                    
    print("--------------------------------------------------------------------------------")
    print(f"[+] Audit complete!")
    print(f"    - Total subtitle files scanned: {total_subtitles}")
    print(f"    - Subtitles with legacy encoding (needs UTF-8 conversion): {legacy_encoding_count}")
    print(f"    - Subtitles with Arabic characters (needs Persian repair): {arabic_chars_count}")
    print(f"    - Total subtitles with issues: {total_issues_count}")
    
    return issues_list, total_subtitles, legacy_encoding_count, arabic_chars_count

def write_report(issues_list, total, legacy, arabic, output_filename="subtitle_encoding_issues_report.txt"):
    try:
        with open(output_filename, 'w', encoding='utf-8') as f:
            f.write("==================================================================\n")
            f.write("             SUBTITLE ENCODING & CHARACTER SET AUDIT REPORT\n")
            f.write("==================================================================\n\n")
            f.write(f"Audit Summary:\n")
            f.write(f"--------------\n")
            f.write(f"Total Subtitle Files Scanned  : {total}\n")
            f.write(f"Legacy Encoding (Non-UTF8)    : {legacy}\n")
            f.write(f"Arabic Characters (Arabic k,y): {arabic}\n")
            f.write(f"Total Subtitles with Issues   : {len(issues_list)}\n\n")
            f.write("==================================================================\n")
            f.write("             LIST OF SUBTITLE FILES WITH ISSUES\n")
            f.write("==================================================================\n\n")
            
            if not issues_list:
                f.write("Amazing! All subtitle files are perfectly encoded and Persian-compliant!\n")
            else:
                for idx, item in enumerate(issues_list, 1):
                    f.write(f"{idx:3d}. FILE: {item['filename']}\n")
                    f.write(f"     [Detected Enc] : {item['encoding']}\n")
                    f.write(f"     [Issues Found] : {item['issues']}\n")
                    f.write(f"     [Folder Path]  : {item['folder']}\n")
                    f.write("-" * 80 + "\n")
                    
        print(f"\n[+] Successfully generated subtitle issues report: '{output_filename}'")
        print("    Open this file to see the list of all subtitles with encoding/Arabic issues!")
    except Exception as e:
        print(f"[x] Error writing report file: {e}")

if __name__ == "__main__":
    print("==========================================================")
    print("      Subtitle Encoding Auditor (v1.0) - Offline Tool")
    print("==========================================================")
    
    scan_path = input("Enter path of Drive H (e.g. H:\\ or H:\\Archive): ").strip()
    if not scan_path:
        scan_path = "."
        
    if not os.path.exists(scan_path):
        print(f"[x] Error: Path '{scan_path}' does not exist!")
        input("\nPress Enter to exit...")
        sys.exit(1)
        
    issues_list, total, legacy, arabic = audit_subtitle_files(scan_path)
    if issues_list:
        write_report(issues_list, total, legacy, arabic)
        
        # Print top 15 issues on screen for quick preview
        print("\n[+] Preview of first 15 subtitle files with issues:")
        print("--------------------------------------------------------------------------------")
        for i, item in enumerate(issues_list[:15], 1):
            print(f"{i:2d}. {item['filename']}  -->  [{item['issues']}]")
        print("--------------------------------------------------------------------------------")
        if len(issues_list) > 15:
            print(f"... and {len(issues_list) - 15} more files. See 'subtitle_encoding_issues_report.txt' for the full list.")
    else:
        print("\n[+] Amazing! No subtitle files with encoding issues were found!")
        
    input("\nFinished! Press Enter to exit...")
