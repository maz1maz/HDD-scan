# -*- coding: utf-8 -*-
"""
Subtitle Encoding Converter (v1.2) - Direct Overwrite
------------------------------------------------------
Automatically detects subtitle file encoding, converts it to UTF-8 with BOM (utf-8-sig),
repairs Arabic characters ('ي' and 'ك') to Persian characters ('ی' and 'ک'),
and OVERWRITES the original file to keep the exact same name, ensuring automatic player matching.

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


class SubtitleConverter:
    """Class to detect and convert subtitle encoding, overwriting the original to preserve matching names"""
    
    PERSIAN_ENCODINGS = [
        'windows-1256',  # Most common legacy encoding
        'cp1256',
        'iso-8859-6',
        'cp1252',
        'latin-1'
    ]
    
    ARABIC_TO_PERSIAN = {
        'ي': 'ی',  # Arabic Yeh → Persian Yeh
        'ك': 'ک',  # Arabic Kaf → Persian Kaf
        'ى': 'ی',  # Arabic Alef Maksura → Persian Yeh
        'ة': 'ه',  # Arabic Taa Marbuta → Persian Heh
        'ؤ': 'و',  # Arabic Waw with Hamza → Waw
        'إ': 'ا',  # Arabic Alef with Hamza Below → Alef
        'أ': 'ا',  # Arabic Alef with Hamza Above → Alef
    }
    
    def __init__(self):
        self.detected_encoding = None
        self.confidence = 0.0
    
    def detect_encoding(self, file_path):
        with open(file_path, 'rb') as f:
            raw_bytes = f.read()
        
        result = chardet.detect(raw_bytes)
        self.detected_encoding = result['encoding']
        self.confidence = result['confidence']
        return self.detected_encoding, self.confidence, raw_bytes
    
    def decode_text(self, raw_bytes, encoding=None):
        if encoding is None:
            encoding = self.detected_encoding
        
        if encoding and encoding.lower() in ['utf-8', 'utf-8-sig', 'ascii']:
            try:
                return raw_bytes.decode('utf-8-sig')
            except UnicodeDecodeError:
                return raw_bytes.decode('utf-8', errors='replace')
        
        if encoding:
            try:
                return raw_bytes.decode(encoding)
            except (UnicodeDecodeError, LookupError):
                pass
        
        for fallback_enc in self.PERSIAN_ENCODINGS:
            try:
                return raw_bytes.decode(fallback_enc)
            except (UnicodeDecodeError, LookupError):
                continue
        
        return raw_bytes.decode('utf-8', errors='replace')
    
    def fix_persian_characters(self, text):
        for arabic, persian in self.ARABIC_TO_PERSIAN.items():
            text = text.replace(arabic, persian)
        return text
    
    def convert_file(self, input_path, output_path=None):
        if not os.path.exists(input_path):
            raise FileNotFoundError(f"File not found: {input_path}")
        
        # DEFAULT: Overwrite the original file directly to preserve exact naming
        if output_path is None:
            output_path = input_path
        
        encoding, confidence, raw_bytes = self.detect_encoding(input_path)
        text = self.decode_text(raw_bytes, encoding)
        text = self.fix_persian_characters(text)
        
        # Write directly to the output_path (overwriting if needed)
        with open(output_path, 'w', encoding='utf-8-sig') as f:
            f.write(text)
        
        return {
            'input_path': input_path,
            'output_path': output_path,
            'encoding': encoding,
            'confidence': confidence,
            'size': os.path.getsize(output_path),
            'lines': len(text.split('\n')),
        }


# --- QUICK BATCH CONVERTER ---
def convert_all_subtitles_in_dir(target_dir):
    converter = SubtitleConverter()
    print(f"\n[+] Searching for subtitle files (.srt) in: {target_dir}")
    print("[+] Converting legacy encodings to UTF-8-SIG and fixing Arabic characters.")
    print("[+] All original subtitle files will be DIRECTLY OVERWRITTEN to preserve movie matching!")
    print("--------------------------------------------------------------------------------")
    
    count = 0
    # Walk through directory
    for root, dirs, files in os.walk(target_dir):
        # Skip extras/samples
        if re.search(r'\\(extras?|bonus|samples?|trailers?)\b', root, re.IGNORECASE):
            continue
            
        for file in files:
            if file.lower().endswith('.srt') and not file.endswith('_UTF8.srt'):
                file_path = os.path.join(root, file)
                try:
                    # Pass file_path as both input and output to directly overwrite it
                    result = converter.convert_file(file_path, file_path)
                    print(f"✓ Converted & Overwrote: {file}  [{result['encoding']} ({result['confidence']:.1%})]")
                    count += 1
                except Exception as e:
                    print(f"[x] Error converting {file}: {e}")
                    
    print("--------------------------------------------------------------------------------")
    print(f"[+] Subtitle Conversion Complete! Converted and updated {count} files.")
    print("[+] All files kept their exact same names and are ready to play!")


if __name__ == '__main__':
    print("==========================================================")
    print("      Subtitle Encoding Converter (v1.2) - Offline")
    print("==========================================================")
    
    print("Select run mode:")
    print(" 1. Convert a single subtitle file")
    print(" 2. Convert ALL subtitle files in a folder/drive")
    choice = input("Enter choice (1 or 2) [Default is 1]: ").strip()
    
    if choice == '2':
        scan_path = input("Enter folder or drive path to convert (e.g. H:\\): ").strip()
        if scan_path.startswith('"') and scan_path.endswith('"'):
            scan_path = scan_path[1:-1]
        if scan_path.startswith("'") and scan_path.endswith("'"):
            scan_path = scan_path[1:-1]
            
        if not scan_path:
            scan_path = "."
        if not os.path.exists(scan_path):
            print(f"[x] Error: Path '{scan_path}' does not exist!")
        else:
            convert_all_subtitles_in_dir(scan_path)
    else:
        input_file = input("Enter the path to the subtitle .srt file: ").strip()
        if input_file.startswith('"') and input_file.endswith('"'):
            input_file = input_file[1:-1]
        if input_file.startswith("'") and input_file.endswith("'"):
            input_file = input_file[1:-1]
            
        if not os.path.exists(input_file):
            print(f"[x] Error: Path '{input_file}' does not exist!")
        elif os.path.isdir(input_file):
            print(f"\n[!] Note: You entered a folder path instead of a single file.")
            print(f"[+] Automatically switching to folder-mode to convert all subtitles in: {input_file}")
            convert_all_subtitles_in_dir(input_file)
        else:
            try:
                converter = SubtitleConverter()
                # Direct overwrite of the single file
                result = converter.convert_file(input_file, input_file)
                print("\n==========================================================")
                print("✅ Subtitle converted and overwritten successfully!")
                print("==========================================================")
                print(f"📁 Subtitle Updated: {result['input_path']}")
                print(f"🔍 Original Encoding: {result['encoding']} ({result['confidence']:.1%})")
                print(f"📝 Total Lines: {result['lines']}")
                print("==========================================================")
            except Exception as e:
                print(f"[x] Error converting file: {e}")
                
    input("\nFinished! Press Enter to exit...")
