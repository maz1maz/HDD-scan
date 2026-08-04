#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
clean_folder_names.py  —  تمیزکاری اسم پوشه‌ها (ویندوز)

محدوده‌ی کار (قفل‌شده و غیرقابل تغییر از طریق سوییچ):
  ✔ فقط پوشه‌هایی که مستقیماً داخلِ مسیرِ داده‌شده هستند
  ✘ به زیرپوشه‌ها اصلاً وارد نمی‌شود
  ✘ به هیچ فایلی دست نمی‌زند

کارهایی که انجام می‌دهد:
  * حذف کد عددی ابتدای اسم:    8537Batwoman → Batwoman
  * حذف نشانه‌ی فصل از آخر:     De Dag - S01 → De Dag
  * حذف پرانتز توضیحی:         The English Game (TV Mini-Series 2020) → The English Game
  * تمیزکاری پایه: فاصله‌های اضافه، _ و . ، کاراکترهای غیرمجاز ویندوز و ...
  * انگلیسی انگلیسی می‌ماند، فارسی فارسی

پیش‌فرض فقط گزارش می‌دهد؛ برای اعمال واقعی --apply لازم است.
بعد از اعمال، لاگ CSV می‌سازد که با --undo-last همه‌چیز برمی‌گردد.

نمونه:
    python clean_folder_names.py "D:\\Series"
    python clean_folder_names.py "D:\\Series" --apply
    python clean_folder_names.py --undo-last
    python clean_folder_names.py --interactive        (حالت پرسش‌وپاسخ؛ همان چیزی که .bat صدا می‌زند)
"""

import argparse
import csv
import glob
import os
import re
import sys
import unicodedata
from collections import defaultdict
from datetime import datetime

# ───────────────────────────── تنظیمات قابل ویرایش ─────────────────────────────

STRIP_LEADING_NUMBER = True  # 8537Batwoman          →  Batwoman
STRIP_SEASON         = True  # De Dag - S01          →  De Dag
STRIP_PARENS         = True  # Name (TV Series 2020) →  Name
YEAR_STYLE           = "plain"  # سبک سال فیلم:
                                #   "plain"  →  Name (2021) → Name 2021   ← فعلی
                                #   "paren"  →  Name 2021   → Name (2021)
                                #   "keep"   →  دست نزن، هرچه هست بماند

REPLACE_UNDERSCORE   = True  # my_folder             →  my folder
REPLACE_DOTS         = True  # My.Folder.Name        →  My Folder Name  (تاریخ و اعشار حفظ می‌شود)
COLLAPSE_DASHES      = True  # Name---Other          →  Name-Other
REMOVE_EMPTY_BRACKETS= True  # Name () []            →  Name
FIX_PUNCT_SPACING    = True  # "Name , Other"        →  "Name, Other"
NORMALIZE_TEH_MARBUTA= True  # مدرسة                 →  مدرسه
SKIP_HIDDEN          = True  # پوشه‌های مخفی و نقطه‌ای (.git) دست نخورند

LEADING_NUM_DIGITS = (3, 6)  # طول کد عددی ابتدای اسم که حذف می‌شود
MAX_NAME_LEN = 240           # سقف طول اسم (ویندوز: ۲۵۵)
PREVIEW_LIMIT = 60           # در حالت تعاملی، حداکثر این تعداد روی صفحه نشان داده شود

WINDOWS_RESERVED = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}

ILLEGAL_MAP = {
    ":": " -", "/": "-", "\\": "-", "|": "-",
    "<": "", ">": "", '"': "'", "?": "", "*": "",
}

AR_TO_FA = {
    "ي": "ی", "ى": "ی", "ﻯ": "ی", "ﻱ": "ی",
    "ك": "ک", "ﻙ": "ک", "ﻚ": "ک", "ﮎ": "ک", "ﮏ": "ک",
    "ﺃ": "أ", "ﺇ": "إ",
    "٠": "۰", "١": "۱", "٢": "۲", "٣": "۳", "٤": "۴",
    "٥": "۵", "٦": "۶", "٧": "۷", "٨": "۸", "٩": "۹",
}

ARABIC_DIACRITICS = re.compile(r"[\u064B-\u0652\u0653-\u0655\u0670\u0640]")
INVISIBLES = re.compile(r"[\u200B\u200D\u200E\u200F\u202A-\u202E\uFEFF]")
ZWNJ = "\u200C"

LEADING_NUM_RE = re.compile(r"^\d{%d,%d}\s*" % LEADING_NUM_DIGITS)

SEASON_RE = re.compile(
    r"[\s._\-]+(?:season|series|فصل|s)\s*[._\-]?\s*[\d\u06F0-\u06F9]{1,3}\s*$",
    re.IGNORECASE,
)

PARENS_RE = re.compile(r"\s*[\(\[\{][^\(\)\[\]\{\}]*[\)\]\}]")

# سالِ فیلم داخل پرانتز/براکت در انتهای اسم:  «Chaos Walking (2021)»
YEAR_PAREN_RE = re.compile(r"\s*[\(\[]\s*((?:19|20)\d{2})\s*[\)\]]\s*$")
# سالِ لخت در انتهای اسم:  «The Sicilian Clan 1969»
YEAR_PLAIN_RE = re.compile(r"\s+((?:19|20)\d{2})\s*$")

SMALL_WORDS = {
    "a", "an", "and", "as", "at", "but", "by", "for", "in", "nor", "of",
    "on", "or", "the", "to", "up", "via", "vs", "with", "from",
}

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

# ────────────────────────── پیام‌های دوزبانه ──────────────────────────
# کنسول قدیمی ویندوز (conhost + Consolas) فارسی را مربع نشان می‌دهد،
# پس اگر ترمینال مدرن نبود، خودکار به انگلیسی سوییچ می‌کنیم.

LANG = "fa"


def detect_lang() -> str:
    if os.name != "nt":
        return "fa"
    if os.environ.get("CLEANFOLDERS_LANG"):
        return os.environ["CLEANFOLDERS_LANG"]
    # Windows Terminal / VS Code فارسی را درست رندر می‌کنند
    if os.environ.get("WT_SESSION") or os.environ.get("TERM_PROGRAM"):
        return "fa"
    return "en"


MSG = {
 "title":        ("تمیزکاری اسم پوشه‌ها", "Folder Name Cleaner"),
 "scope1":       ("فقط پوشه‌های داخل همان مسیری که می‌دهی",
                  "Only folders directly inside the path you give"),
 "scope2":       ("وارد زیرپوشه‌ها نمی‌شود",
                  "Never goes into subfolders"),
 "scope3":       ("به هیچ فایلی دست نمی‌زند",
                  "Never touches any file"),
 "drop1":        ("پوشه را بکش و روی همین پنجره رها کن (یا مسیرش را تایپ کن)،",
                  "Drag a folder onto this window (or type its path),"),
 "drop2":        ("بعد Enter بزن.   [ برای خروج، خالی Enter بزن ]",
                  "then press Enter.   [ empty Enter = quit ]"),
 "prompt_path":  ("مسیر:  ", "Path:  "),
 "bye":          ("خروج.", "Bye."),
 "not_dir":      ("این مسیر پیدا نشد یا پوشه نیست:",
                  "Not found, or not a folder:"),
 "scanning":     ("در حال بررسی…", "Scanning..."),
 "all_clean":    ("هر {0} پوشه از قبل تمیز است؛ چیزی برای تغییر نیست.",
                  "All {0} folders are already clean; nothing to change."),
 "preview_hdr":  ("پیش‌نمایش  —  {0} تغییر از {1} پوشه",
                  "Preview  -  {0} changes out of {1} folders"),
 "and_more":     ("… و {0} مورد دیگر", "... and {0} more"),
 "full_list":    ("لیست کامل در این فایل ذخیره شد:", "Full list saved to:"),
 "no_safe":      ("فقط تداخل داریم و تغییر امنی وجود ندارد.",
                  "Only conflicts; no safe changes."),
 "not_yet":      ("⚠️  تا اینجا هیچ چیزی روی هارد تغییر نکرده.",
                  "[!] Nothing has been changed on disk yet."),
 "confirm":      ("این {0} تغییر اعمال شود؟  (y = بله / Enter = نه):  ",
                  "Apply these {0} changes?  (y = yes / Enter = no):  "),
 "cancelled":    ("لغو شد. هیچ چیزی تغییر نکرد.",
                  "Cancelled. Nothing was changed."),
 "applying":     ("در حال اعمال…", "Applying..."),
 "renamed":      ("{0} پوشه تغییر نام داده شد.", "{0} folders renamed."),
 "errs":         ("({0} خطا)", "({0} errors)"),
 "log_at":       ("لاگ: {0}", "Log: {0}"),
 "undo_hint1":   ("اگر نتیجه را نپسندیدی، فایل  Undo.bat  را اجرا کن",
                  "Not happy with the result? Run  Undo.bat"),
 "undo_hint2":   ("تا همه‌چیز دقیقاً به حالت قبل برگردد.",
                  "to restore everything exactly as it was."),
 "again":        ("یک پوشه‌ی دیگر؟  (y = بله / Enter = خروج):  ",
                  "Another folder?  (y = yes / Enter = quit):  "),
 "cfl_hdr":      ("{0} تداخل — این‌ها دست‌نخورده ماندند:",
                  "{0} conflicts - these were left untouched:"),
 "cfl_dup":      ("چند پوشه به یک اسم می‌رسند",
                  "several folders end up with the same name"),
 "cfl_exists":   ("اسم مقصد از قبل وجود دارد",
                  "target name already exists"),
 "cfl_tip1":     ("این‌ها را دستی سر و سامان بده، یا با گزینه‌ی «شماره‌گذاری خودکار»",
                  "Sort these out manually, or use the auto-number option"),
 "cfl_tip2":     ("اجازه بده خودکار (2) و (3) به آخرشان اضافه شود.",
                  "to append (2), (3) automatically."),
 "dry":          ("🔍 حالت تست: {0} پوشه از {1} پوشه آماده‌ی اصلاح است. هیچ چیزی تغییر نکرد.",
                  "[DRY RUN] {0} of {1} folders ready to fix. Nothing was changed."),
 "dry_tip":      ("برای اعمال واقعی، همین دستور را با --apply اجرا کن.",
                  "Run the same command with --apply to actually do it."),
 "undo_from":    ("برگرداندن از روی: {0}", "Restoring from: {0}"),
 "undo_none":    ("فایل لاگی برای برگرداندن پیدا نشد.",
                  "No log file found to restore from."),
 "undo_skip":    ("[رد شد] پیدا نشد: {0}", "[skipped] not found: {0}"),
 "undo_done":    ("{0} مورد برگردانده شد.", "{0} items restored."),
 "undo_fail":    ("({0} ناموفق)", "({0} failed)"),
 "failed_on":    ("ناموفق «{0}»: {1}", "failed on \"{0}\": {1}"),
 "path_label":   ("مسیر", "Path"),
 "stopped":      ("متوقف شد.", "Stopped."),
 "preview_file": ("پیش‌نمایش تغییرات (هنوز چیزی اعمال نشده)",
                  "Preview of changes (nothing applied yet)"),
 "cfl_file_hdr": ("تداخل‌ها (دست‌نخورده می‌مانند)",
                  "Conflicts (left untouched)"),
 "logs_hdr":     ("فایل‌های لاگ موجود:", "Available log files:"),
 "logs_none":    ("هیچ فایل لاگی پیدا نشد.", "No log files found."),
 "log_line":     ("{0}  —  {1} مورد  —  {2}", "{0}  -  {1} items  -  {2}"),
 "undo_all_hdr": ("برگرداندن کاملِ همه‌ی اجراها ({0} لاگ)",
                  "Full rollback of all runs ({0} logs)"),
 "rn_hdr":       ("برگرداندن فقط عددها (بقیه‌ی تمیزکاری حفظ می‌شود)",
                  "Restoring numbers only (other cleanups are kept)"),
 "rn_none":      ("هیچ عددی برای برگرداندن پیدا نشد.",
                  "No numbers found to restore."),
 "rn_missing":   ("[رد شد] این پوشه الان وجود ندارد: {0}",
                  "[skipped] folder no longer exists: {0}"),
 "rn_done":      ("عدد {0} پوشه برگردانده شد.", "Numbers restored on {0} folders."),
 "rn_preview":   ("پیش‌نمایش — {0} پوشه عددشان برمی‌گردد",
                  "Preview - numbers will be restored on {0} folders"),
 "confirm_go":   ("ادامه بدهم؟  (y = بله / Enter = نه):  ",
                  "Proceed?  (y = yes / Enter = no):  "),
 "menu_title":   ("بازیابی و برگرداندن", "Undo / Restore"),
 "menu_1":       ("برگرداندن یک مسیر مشخص  (پوشه را بکش اینجا)",
                  "Undo one specific path  (drag the folder here)"),
 "menu_2":       ("برگرداندن آخرین اجرا", "Undo the last run"),
 "menu_3":       ("فقط عددها را برگردان (بقیه‌ی تمیزکاری بماند)",
                  "Restore numbers only (keep other cleanups)"),
 "menu_4":       ("فهرست همه‌ی اجراهای ثبت‌شده", "List all recorded runs"),
 "menu_0":       ("خروج", "Quit"),
 "menu_pick":    ("انتخاب:  ", "Choice:  "),
 "menu_bad":     ("گزینه‌ی نامعتبر.", "Invalid choice."),
 "up_drop":      ("مسیری که اشتباهی رویش اجرا کردی را بکش اینجا (یا تایپ کن):",
                  "Drag the path you ran it on by mistake (or type it):"),
 "up_hdr":       ("برگرداندن مسیر:  {0}", "Undoing path:  {0}"),
 "up_none":      ("برای این مسیر هیچ تغییر ثبت‌شده‌ای پیدا نشد.",
                  "No recorded changes found for this path."),
 "up_hint":      ("مطمئن شو مسیر دقیقاً همان است. با گزینه‌ی [4] می‌توانی",
                  "Make sure the path is exact. Use option [4] to see"),
 "up_hint2":     ("ببینی روی چه مسیرهایی اجرا شده.",
                  "which paths were actually affected."),
 "up_found":     ("{0} تغییر برای این مسیر پیدا شد:",
                  "{0} changes found for this path:"),
 "up_already":   ("{0} مورد از قبل برگردانده شده بود.",
                  "{0} items were already restored."),
 "up_gone":      ("{0} مورد پیدا نشد (شاید دستی جابه‌جا شده).",
                  "{0} items not found (maybe moved manually)."),
 "up_done":      ("{0} پوشه به اسم اولش برگشت.",
                  "{0} folders restored to their original names."),
 "logs_paths":   ("مسیرهای تحت تأثیر:", "Affected paths:"),
 "log_entry":    ("[{0}]  {1}  —  {2} پوشه  —  {3}",
                  "[{0}]  {1}  -  {2} folders  -  {3}"),
 "st_active":    ("برگردانده‌نشده", "not undone"),
 "st_done":      ("برگردانده‌شده", "undone"),
 "menu_back":    ("Enter بزن تا به منو برگردی…", "Press Enter to go back to the menu..."),
 "menu_5":       ("پیدا کردن فایل‌های لاگ در کامپیوتر",
                  "Find log files on this computer"),
 "find_hdr":     ("جست‌وجوی فایل‌های لاگ…", "Searching for log files..."),
 "find_where":   ("جست‌وجو در: {0}", "Searching in: {0}"),
 "find_none":    ("هیچ فایل لاگی پیدا نشد.", "No log files found."),
 "find_none2":   ("اگر می‌دانی لاگ کجاست، فایلش را کنار همین اسکریپت کپی کن.",
                  "If you know where it is, copy it next to this script."),
 "find_got":     ("{0} فایل لاگ پیدا شد:", "Found {0} log file(s):"),
 "find_here":    ("(کنار اسکریپت — آماده‌ی استفاده)",
                  "(next to the script - ready to use)"),
 "find_else":    ("(جای دیگر — برای استفاده باید کپی شود)",
                  "(elsewhere - copy it next to the script to use)"),
 "find_copy":    ("این {0} فایل کنار اسکریپت کپی شود؟  (y/Enter):  ",
                  "Copy these {0} file(s) next to the script?  (y/Enter):  "),
 "find_copied":  ("{0} فایل کپی شد. حالا گزینه‌ی [1] را بزن.",
                  "{0} file(s) copied. Now use option [1]."),
 "log_where":    ("محل لاگ‌ها: {0}", "Log location: {0}"),
 "no_logs_tip":  ("با گزینه‌ی [5] می‌توانی در کل کامپیوتر دنبالشان بگردی.",
                  "Use option [5] to search the whole computer for them."),
 "menu_6":       ("ساختن لاگ از روی فایل preview  (وقتی لاگ گم شده)",
                  "Build a log from a preview file  (when the log is lost)"),
 "menu_7":       ("حل پوشه‌های تکراری  (آنهایی که بعد از تمیزکاری ماندند)",
                  "Resolve duplicate folders  (the leftovers)"),
 "pv_ask_file":  ("فایل preview را بکش اینجا (یا اسمش را تایپ کن):",
                  "Drag the preview file here (or type its name):"),
 "pv_ask_root":  ("مسیر پوشه‌ای که رویش اجرا شده بود را بکش اینجا:",
                  "Drag the folder it was run on:"),
 "pv_bad":       ("این فایل خوانده نشد یا preview نیست.",
                  "Could not read that file, or it is not a preview."),
 "pv_read":      ("{0} تغییر در فایل preview پیدا شد.",
                  "{0} changes found in the preview file."),
 "pv_match":     ("{0} پوشه با اسم جدید روی دیسک پیدا شد (قابل برگرداندن).",
                  "{0} folders found on disk with the new name (restorable)."),
 "pv_nomatch":   ("{0} مورد روی دیسک نبود (یا اعمال نشده، یا قبلا برگشته).",
                  "{0} not found on disk (never applied, or already restored)."),
 "pv_none":      ("هیچ پوشه‌ای برای برگرداندن پیدا نشد.",
                  "No folders found to restore."),
 "pv_none2":     ("یعنی این preview هرگز اعمال نشده — هاردت دست‌نخورده است.",
                  "So this preview was never applied - your drive is untouched."),
 "pv_built":     ("لاگ ساخته شد: {0}", "Log created: {0}"),
 "pv_next":      ("حالا گزینه‌ی [1] را بزن و همان مسیر را بده.",
                  "Now use option [1] and give it the same path."),
 "dup_hdr":      ("پوشه‌های تکراری (به یک اسم می‌رسند)",
                  "Duplicate folders (they map to one name)"),
 "dup_found":    ("{0} گروه تکراری پیدا شد — مجموعاً {1} پوشه.",
                  "{0} duplicate groups found - {1} folders in total."),
 "dup_none":     ("هیچ گروه تکراری‌ای پیدا نشد.", "No duplicate groups found."),
 "dup_keep":     ("نگه‌داشتن: {0}", "Keeping: {0}"),
 "dup_num":      ("شماره‌گذاری: {0}", "Numbering: {0}"),
 "dup_sz":       ("{0} فایل، {1}", "{0} files, {1}"),
 "dup_how":      ("چطور حل شود؟", "How should they be resolved?"),
 "dup_o1":       ("[1] شماره‌گذاری  →  Ghost 1990 و Ghost 1990 (2)",
                  "[1] Number them  ->  Ghost 1990 and Ghost 1990 (2)"),
 "dup_o2":       ("[2] فقط بزرگ‌ترین را نگه دار، بقیه با پسوند DUPLICATE",
                  "[2] Keep the largest, tag the rest as DUPLICATE"),
 "dup_o3":       ("[3] فقط گزارش بده، دست نزن",
                  "[3] Just report, change nothing"),
 "dup_tagged":   ("{0} پوشه با پسوند DUPLICATE علامت خورد.",
                  "{0} folders tagged as DUPLICATE."),
 "dup_tip":      ("حالا می‌توانی در ویندوز مرتب کنی و تکراری‌ها را پاک کنی.",
                  "Now you can sort in Explorer and delete the duplicates."),



}


def T(key, *args):
    s = MSG[key][0 if LANG == "fa" else 1]
    return s.format(*args) if args else s


# ────────────────────────────── منطق تمیزکاری ──────────────────────────────


def has_letter(s: str) -> bool:
    return any(ch.isalpha() for ch in s)


def extract_year(name: str):
    """
    سالِ انتهای اسم را جدا می‌کند (چه داخل پرانتز، چه لخت).
    خروجی: (اسم بدون سال، سال یا None)
    """
    m = YEAR_PAREN_RE.search(name)
    if m:
        return name[:m.start()].rstrip(" -_.,"), m.group(1)
    m = YEAR_PLAIN_RE.search(name)
    if m:
        stem = name[:m.start()].rstrip(" -_.,")
        # «1917» یا «2012» که خودشان کلِ اسم‌اند سال نیستند
        if has_letter(stem):
            return stem, m.group(1)
    return name, None


def strip_leading_number(name: str) -> str:
    """
    کد عددی ابتدای اسم را حذف می‌کند — ولی فقط وقتی واقعاً «کد» باشد.

    محافظ‌ها (که عنوان فیلم را نجات می‌دهند):
      • «1917 (2019)»  → دست نخورده؛ 1917 خودش عنوان است، نه کد
      • «365 Days»     → دست نخورده؛ 365 بخشی از عنوان است
      • «100»          → دست نخورده؛ چیزی جز عدد باقی نمی‌ماند
      • «8473 1917»    → «1917»؛ اینجا 8473 واقعاً کد است
      • «8537Batwoman» → «Batwoman»؛ عدد به حرف چسبیده = کد
    """
    m = LEADING_NUM_RE.match(name)
    if not m:
        return name

    num = name[:m.end()].strip()
    rest = name[m.end():].strip(" -_.")
    if not rest:
        return name                       # فقط عدد بود → دست نزن

    glued = not name[len(num)].isspace() if len(name) > len(num) else False

    # اگر عدد به حرف چسبیده باشد (8537Batwoman) قطعاً کد است
    if glued:
        return rest

    # عددِ جدا که خودش شبیه سال است («1917 (2019)») عنوان است، نه کد.
    # کدهای این کتابخانه در بازه‌ی سال‌های فیلم نیستند.
    if re.fullmatch(r"(?:18|19|20)\d{2}", num):
        return name

    # عدد با فاصله جدا شده — حالا باید تصمیم بگیریم کد است یا بخشی از عنوان.
    stem_wo_year, year = extract_year(rest)

    # حالت «8473 1917»: بعد از عدد، فقط یک عدد دیگر مانده که خودش عنوان است.
    # اگر عددِ اول بلندتر یا مساوی ۴ رقم باشد و بقیه هم عدد خالی باشد → کد است.
    if not has_letter(rest):
        return rest if len(num) >= 4 else name

    # «1917 (2019)» → rest = «(2019)» → حرف ندارد ولی بالا گرفته شد.
    # اینجا rest حرف دارد. حالا کدهای واقعی ۴ رقم به بالا هستند.
    # عددهای ۱ تا ۳ رقمی تقریباً همیشه بخشی از عنوان‌اند («365 Days», «13 Tzameti»).
    if len(num) < 4:
        return name

    return rest


def strip_season(name: str) -> str:
    """نشانه‌ی فصل انتهای اسم را حذف می‌کند."""
    for _ in range(3):
        new = SEASON_RE.sub("", name).rstrip(" -_.")
        if new == name:
            break
        if not has_letter(new):     # اسم کلاً محو شد → بی‌خیال
            return name
        name = new
    return name


def strip_parens(name: str) -> str:
    """
    پرانتزهای توضیحی را حذف می‌کند، ولی سالِ فیلم را هرگز از دست نمی‌دهد.
        Chaos Walking (2021)                  →  Chaos Walking 2021
        The English Game (TV Mini-Series 2020)→  The English Game 2020
        Some Movie (BluRay) (1999)            →  Some Movie 1999
    """
    stem, year = extract_year(name)

    # اگر سال نداشتیم، شاید داخل یک پرانتزِ توضیحی پنهان باشد
    if year is None:
        for m in PARENS_RE.finditer(name):
            ym = re.search(r"(?:19|20)\d{2}", m.group(0))
            if ym:
                year = ym.group(0)
                break

    cleaned = PARENS_RE.sub("", stem).strip(" -_.,")
    # عنوان می‌تواند خودش عدد باشد («1917», «13», «300»)، پس فقط خالی‌بودن مهم است
    if not cleaned:
        return name                       # چیزی معنادار نماند → دست نزن

    if year and YEAR_STYLE != "keep":
        return f"{cleaned} ({year})" if YEAR_STYLE == "paren" else f"{cleaned} {year}"
    if year:
        return f"{cleaned} {year}"
    return cleaned


def normalize_year_style(name: str) -> str:
    """
    وقتی قانون پرانتز خاموش است، باز هم سبک سال را یکدست می‌کند.
        The Sicilian Clan 1969  →  The Sicilian Clan (1969)   [paren]
        Chaos Walking (2021)    →  Chaos Walking 2021         [plain]
    """
    if YEAR_STYLE == "keep":
        return name
    stem, year = extract_year(name)
    if not year or not has_letter(stem):
        return name
    return f"{stem} ({year})" if YEAR_STYLE == "paren" else f"{stem} {year}"


def normalize_persian(name: str) -> str:
    """اصلاحات متن فارسی/عربی. روی متن لاتین اثری ندارد."""
    name = "".join(AR_TO_FA.get(ch, ch) for ch in name)
    if NORMALIZE_TEH_MARBUTA:
        name = name.replace("ة", "ه")
    name = ARABIC_DIACRITICS.sub("", name)
    name = re.sub(ZWNJ + r"{2,}", ZWNJ, name)
    name = re.sub(r"\s+" + ZWNJ + r"|" + ZWNJ + r"\s+", " ", name)
    return name


def to_title_case(name: str) -> str:
    """Title Case فقط برای بخش‌های لاتین؛ کلمات فارسی دست‌نخورده."""
    words = name.split(" ")
    out = []
    for i, w in enumerate(words):
        if not w or not re.search(r"[A-Za-z]", w):
            out.append(w)
            continue
        if w.isupper() and len(w) <= 5:          # مخفف‌ها: USA, HDR, SMILF
            out.append(w)
            continue
        low = w.lower()
        if 0 < i < len(words) - 1 and low.strip(".,") in SMALL_WORDS:
            out.append(low)
        else:
            out.append(low[0].upper() + low[1:])
    return " ".join(out)


def clean_name(name: str, opts) -> str:
    """اسم خام پوشه → اسم تمیز."""
    original = name

    # ۱) یکدست‌سازی یونیکد و حذف کاراکترهای نامرئی/کنترلی
    name = unicodedata.normalize("NFC", name)
    name = INVISIBLES.sub("", name)
    name = "".join(ch for ch in name if ord(ch) >= 32)

    # ۲) فاصله‌های عجیب (NBSP و...) → فاصله‌ی معمولی
    name = re.sub(r"[\u00A0\u2000-\u200A\u202F\u205F\u3000\t]+", " ", name)

    # ۳) کاراکترهای غیرمجاز ویندوز
    for bad, good in ILLEGAL_MAP.items():
        name = name.replace(bad, good)

    # ۴) آندرلاین و نقطه → فاصله
    if REPLACE_UNDERSCORE:
        name = name.replace("_", " ")
    if REPLACE_DOTS:
        KEEP = "\x00"                                     # نگهدارنده‌ی موقت نقطه
        name = re.sub(r"(?<!\d)(\d{4})\.(\d{1,2})\.(\d{1,2})(?!\d)",
                      "\\1" + KEEP + "\\2" + KEEP + "\\3", name)
        name = re.sub(r"(?<!\d)(\d{1,2})\.(\d{1,2})\.(\d{4})(?!\d)",
                      "\\1" + KEEP + "\\2" + KEEP + "\\3", name)
        name = re.sub(r"(?<!\d)(\d{1,3})\.(\d{1,2})(?!\d)",
                      "\\1" + KEEP + "\\2", name)
        name = name.replace(".", " ")
        name = name.replace(KEEP, ".")
    name = re.sub(r" {2,}", " ", name).strip()

    # ۵) کد عددی ابتدای اسم
    if opts.strip_number:
        name = strip_leading_number(name)

    # ۶) پرانتز/براکت توضیحی (سالِ فیلم همیشه حفظ می‌شود)
    if opts.strip_parens:
        name = strip_parens(name)
    else:
        name = normalize_year_style(name)

    # ۷) نشانه‌ی فصل
    if opts.strip_season:
        name = strip_season(name)

    # ۸) اصلاحات فارسی
    name = normalize_persian(name)

    # ۹) خط تیره‌های تکراری و براکت‌های خالی
    if COLLAPSE_DASHES:
        name = re.sub(r"-{2,}", "-", name)
        name = re.sub(r"\s*-\s*-\s*", " - ", name)
    if REMOVE_EMPTY_BRACKETS:
        name = re.sub(r"\(\s*\)|\[\s*\]|\{\s*\}", " ", name)

    # ۱۰) فاصله‌گذاری نشانه‌ها
    if FIX_PUNCT_SPACING:
        name = re.sub(r"\s+([,;!؟?،])", r"\1", name)
        name = re.sub(r"\(\s+", "(", name)
        name = re.sub(r"\s+\)", ")", name)
        name = re.sub(r"\[\s+", "[", name)
        name = re.sub(r"\s+\]", "]", name)

    # ۱۱) فاصله‌های تکراری
    name = re.sub(r" {2,}", " ", name)

    # ۱۲) Title Case (اختیاری)
    if opts.title_case:
        name = to_title_case(name)

    # ۱۳) پاکسازی دو سرِ اسم
    name = name.strip(" .-_,")

    # ۱۴) طول بیش از حد
    if len(name) > MAX_NAME_LEN:
        name = name[:MAX_NAME_LEN].rstrip(" .-_,")

    # ۱۵) اسم‌های رزروشده‌ی ویندوز
    if name.split(".")[0].upper() in WINDOWS_RESERVED:
        name += "_"

    return name or original


# ────────────────────────────── کار با فایل‌سیستم ──────────────────────────────


def is_hidden(path: str) -> bool:
    if os.path.basename(path).startswith("."):
        return True
    if os.name == "nt":
        try:
            import ctypes
            attrs = ctypes.windll.kernel32.GetFileAttributesW(str(path))
            if attrs != -1 and attrs & 0x2:      # FILE_ATTRIBUTE_HIDDEN
                return True
        except Exception:
            pass
    return False


def list_folders(root: str):
    """
    فقط پوشه‌های سطح اولِ root.
    هیچ‌وقت وارد زیرپوشه نمی‌شود و فایل‌ها را کاملاً نادیده می‌گیرد.
    """
    try:
        entries = sorted(os.listdir(root))
    except OSError as e:
        print(f"  !! خطا در خواندن مسیر: {e}")
        return
    for name in entries:
        full = os.path.join(root, name)
        if os.path.isdir(full) and not os.path.islink(full):
            yield full


def do_rename(old_path: str, new_path: str) -> None:
    """rename با پشتیبانی از تغییرِ فقط حروف بزرگ/کوچک در ویندوز."""
    if old_path.lower() == new_path.lower() and old_path != new_path:
        tmp = old_path + ".__tmp_rename__"
        os.rename(old_path, tmp)
        os.rename(tmp, new_path)
    else:
        os.rename(old_path, new_path)


DUP_TAG_RE = re.compile(r"\s*\[DUPLICATE(?:\s+\d+)?\]\s*$", re.IGNORECASE)


def build_plan(root, opts):
    """فهرست (مسیر قدیم، اسم جدید) + شمارش پوشه‌های اسکن‌شده."""
    plan, scanned = [], 0
    for old_path in list_folders(root):
        scanned += 1
        old_name = os.path.basename(old_path)
        if SKIP_HIDDEN and not opts.include_hidden and is_hidden(old_path):
            continue
        # پوشه‌ای که قبلا با DUPLICATE علامت خورده، عمدا همان‌طور می‌ماند
        if DUP_TAG_RE.search(old_name):
            continue
        new_name = clean_name(old_name, opts)
        if new_name != old_name:
            plan.append((old_path, new_name))
    return plan, scanned


def detect_conflicts(plan, auto_number):
    """
    تداخل‌ها را پیدا می‌کند:
      الف) چند پوشه به یک اسم یکسان برسند (مثلاً بعد از حذف فصل)
      ب) اسم مقصد از قبل روی دیسک وجود داشته باشد
    خروجی: (طرح_امن، فهرست_تداخل‌ها)
    """
    by_parent = defaultdict(lambda: defaultdict(list))
    for old_path, new_name in plan:
        by_parent[os.path.dirname(old_path)][new_name.lower()].append(
            (old_path, new_name))

    safe, conflicts = [], []

    for parent, groups in by_parent.items():
        try:
            on_disk = {n.lower() for n in os.listdir(parent)}
        except OSError:
            on_disk = set()
        being_renamed = {os.path.basename(p).lower() for p, _ in plan
                         if os.path.dirname(p) == parent}
        occupied = on_disk - being_renamed      # اسم‌هایی که سر جایشان می‌مانند

        for key, items in groups.items():
            if len(items) > 1:                  # الف) چند مبدأ، یک مقصد
                conflicts.append((items, "cfl_dup"))
                continue
            old_path, new_name = items[0]
            if key in occupied:                 # ب) مقصد از قبل موجود است
                if auto_number:
                    i = 2
                    while f"{new_name} ({i})".lower() in occupied | set(groups):
                        i += 1
                    new_name = f"{new_name} ({i})"
                else:
                    conflicts.append((items, "cfl_exists"))
                    continue
            safe.append((old_path, os.path.join(parent, new_name)))

    safe.sort(key=lambda x: x[0].lower())
    return safe, conflicts


def print_preview(safe, limit=None):
    shown = safe if limit is None else safe[:limit]
    for old_path, new_path in shown:
        print(f"  {os.path.basename(old_path)}")
        print(f"    ->  {os.path.basename(new_path)}")
    if limit is not None and len(safe) > limit:
        print("\n  " + T("and_more", len(safe) - limit))


def print_conflicts(conflicts):
    if not conflicts:
        return
    print("\n" + "!" * 62)
    print("  " + T("cfl_hdr", len(conflicts)) + "\n")
    for items, reason_key in conflicts:
        print(f"  [{T(reason_key)}]  ->  \"{items[0][1]}\"")
        for old_path, _ in items:
            print(f"      - {os.path.basename(old_path)}")
    print("\n  " + T("cfl_tip1"))
    print("  " + T("cfl_tip2"))


def scan(roots, opts):
    """اسکن همه‌ی مسیرها → (safe, conflicts, scanned)"""
    all_plan, scanned = [], 0
    for root in roots:
        root = os.path.abspath(root)
        if not os.path.isdir(root):
            print("\n  [!] " + T("not_dir") + f"\n      {root}")
            continue
        plan, n = build_plan(root, opts)
        all_plan.extend(plan)
        scanned += n
    safe, conflicts = detect_conflicts(all_plan, opts.auto_number)
    return safe, conflicts, scanned


def apply_renames(safe):
    done, errors = [], 0
    for old_path, new_path in safe:
        try:
            do_rename(old_path, new_path)
            done.append((old_path, new_path))
        except OSError as e:
            print("  !! " + T("failed_on", os.path.basename(old_path), e))
            errors += 1
    return done, errors


def write_log(pairs):
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = os.path.join(SCRIPT_DIR, f"rename_log_{stamp}.csv")
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["old_path", "new_path"])
        w.writerows(pairs)
    return path


def write_preview_file(safe, conflicts):
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = os.path.join(SCRIPT_DIR, f"preview_{stamp}.txt")
    with open(path, "w", encoding="utf-8-sig") as f:
        f.write(T("preview_file") + "\n")
        f.write("=" * 60 + "\n\n")
        for old_path, new_path in safe:
            f.write(f"{os.path.basename(old_path)}\n")
            f.write(f"    ->  {os.path.basename(new_path)}\n\n")
        if conflicts:
            f.write("\n" + T("cfl_file_hdr") + "\n")
            f.write("=" * 60 + "\n\n")
            for items, reason_key in conflicts:
                f.write(f"[{T(reason_key)}]  ->  \"{items[0][1]}\"\n")
                for old_path, _ in items:
                    f.write(f"    - {os.path.basename(old_path)}\n")
                f.write("\n")
    return path


def latest_log():
    logs = sorted(glob.glob(os.path.join(SCRIPT_DIR, "rename_log_*.csv")))
    return logs[-1] if logs else None



def all_logs(include_done=False):
    """همه‌ی لاگ‌ها، از قدیم به جدید."""
    pat = os.path.join(SCRIPT_DIR, "rename_log_*.csv")
    logs = [p for p in glob.glob(pat) if not p.endswith(".done")]
    if include_done:
        logs += glob.glob(pat + ".done")
    return sorted(logs)


def read_log(path):
    with open(path, "r", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def undo_all():
    """همه‌ی لاگ‌های فعال را از جدید به قدیم برمی‌گرداند."""
    logs = all_logs()
    if not logs:
        print("\n  [!] " + T("undo_none") + "\n")
        return 1
    print("\n  " + T("undo_all_hdr", len(logs)))
    rc = 0
    for p in reversed(logs):
        rc |= undo(p)
    return rc


def restore_numbers(dry_run=True):
    """
    عددِ ابتدای اسم را از روی لاگ‌ها برمی‌گرداند،
    ولی بقیه‌ی تمیزکاری (فصل، پرانتز، فاصله) را دست نمی‌زند.
        8537Batwoman → Batwoman   ==>  8537 Batwoman
    """
    logs = all_logs(include_done=True)
    if not logs:
        print("\n  [!] " + T("undo_none") + "\n")
        return 1

    # آخرین وضعیتِ هر پوشه: مسیر فعلی → عددی که داشت
    plan = {}
    for p in logs:
        for row in read_log(p):
            old_name = os.path.basename(row["old_path"])
            new_path = row["new_path"]
            m = LEADING_NUM_RE.match(old_name)
            if not m:
                continue
            num = old_name[:m.end()].strip()
            cur_name = os.path.basename(new_path)
            if cur_name.startswith(num):        # عدد هنوز سر جایش است
                continue
            plan[new_path] = (num, cur_name)

    # فقط پوشه‌هایی که واقعاً روی دیسک هستند
    live, missing = [], []
    for cur_path, (num, cur_name) in sorted(plan.items()):
        if os.path.isdir(cur_path):
            target = os.path.join(os.path.dirname(cur_path), f"{num} {cur_name}")
            if not os.path.exists(target):
                live.append((cur_path, target))
        else:
            missing.append(cur_path)

    if not live:
        print("\n  " + T("rn_none") + "\n")
        for m in missing[:10]:
            print("  " + T("rn_missing", os.path.basename(m)))
        return 0

    print("\n  " + T("rn_hdr"))
    print("  " + "-" * 58)
    print("  " + T("rn_preview", len(live)))
    print("  " + "-" * 58 + "\n")
    for cur_path, target in live[:PREVIEW_LIMIT]:
        print(f"  {os.path.basename(cur_path)}")
        print(f"    ->  {os.path.basename(target)}")
    if len(live) > PREVIEW_LIMIT:
        print("\n  " + T("and_more", len(live) - PREVIEW_LIMIT))

    if dry_run:
        print("\n" + "=" * 62)
        print("  " + T("not_yet"))
        print("=" * 62)
        if not yes(ask("\n  " + T("confirm_go"))):
            print("\n  " + T("cancelled") + "\n")
            return 0

    print("\n  " + T("applying") + "\n")
    done, errors = [], 0
    for cur_path, target in live:
        try:
            do_rename(cur_path, target)
            print(f"  <- {os.path.basename(target)}")
            done.append((target, cur_path))     # برعکس، تا undo بعدی درست کار کند
            errors += 0
        except OSError as e:
            print(f"  !! {e}")
            errors += 1
    print("\n" + "=" * 62)
    print("  " + T("rn_done", len(done)) + (("   " + T("errs", errors)) if errors else ""))
    if done:
        log = write_log(done)
        print("  " + T("log_at", os.path.basename(log)))
    print("=" * 62 + "\n")
    return 1 if errors else 0



def _nc(p):
    """مسیر را برای مقایسه‌ی امن (ویندوز = بی‌توجه به بزرگی/کوچکی) یکدست می‌کند."""
    return os.path.normcase(os.path.abspath(p)).rstrip("\\/")


def is_under(path, root):
    """آیا path داخل root است (یا خودِ root)؟"""
    p, r = _nc(path), _nc(root)
    return p == r or p.startswith(r + os.sep)


def log_roots(rows):
    """مسیرهای والدی که در این لاگ تحت تأثیر قرار گرفته‌اند."""
    return sorted({os.path.dirname(r["old_path"]) for r in rows})


def list_logs():
    logs = all_logs(include_done=True)
    if not logs:
        print("\n  " + T("logs_none"))
        print("  " + T("log_where", SCRIPT_DIR))
        print("  " + T("no_logs_tip") + "\n")
        return 0
    print("\n  " + T("logs_hdr"))
    print("  " + T("log_where", SCRIPT_DIR))
    print("  " + "-" * 58)
    for i, p in enumerate(logs, 1):
        rows = read_log(p)
        state = T("st_done") if p.endswith(".done") else T("st_active")
        name = os.path.basename(p).replace(".csv.done", ".csv")
        print("\n  " + T("log_entry", i, name, len(rows), state))
        for root in log_roots(rows):
            print(f"        {root}")
    print()
    return 0


def undo_path(target, dry_run=True):
    """
    فقط تغییرهای مربوط به یک مسیر مشخص را برمی‌گرداند.
    به هیچ مسیر دیگری دست نمی‌زند، حتی اگر در همان لاگ باشد.
    """
    target = normalize_input_path(str(target))
    if not target:
        return 1
    target_abs = os.path.abspath(target)

    print("\n  " + T("up_hdr", target_abs))
    print("  " + "-" * 58)

    logs = all_logs(include_done=True)
    matches = []
    for p in logs:                       # از قدیم به جدید
        for row in read_log(p):
            if is_under(row["old_path"], target_abs):
                matches.append(row)

    if not matches:
        print("\n  " + T("up_none"))
        print("  " + T("up_hint"))
        print("  " + T("up_hint2") + "\n")
        return 0

    plan, already, gone = [], 0, []
    seen = set()
    for row in reversed(matches):        # از جدید به قدیم (زنجیره درست باز شود)
        old_path, new_path = row["old_path"], row["new_path"]
        key = _nc(new_path)
        if key in seen:
            continue
        seen.add(key)
        if os.path.isdir(new_path):
            plan.append((new_path, old_path))
        elif os.path.isdir(old_path):
            already += 1
        else:
            gone.append(new_path)

    if already:
        print("\n  " + T("up_already", already))
    if gone:
        print("  " + T("up_gone", len(gone)))
        for g in gone[:5]:
            print(f"      - {os.path.basename(g)}")

    if not plan:
        print("\n  " + T("up_none") + "\n")
        return 0

    print("\n  " + T("up_found", len(plan)) + "\n")
    for new_path, old_path in plan[:PREVIEW_LIMIT]:
        print(f"  {os.path.basename(new_path)}")
        print(f"    ->  {os.path.basename(old_path)}")
    if len(plan) > PREVIEW_LIMIT:
        print("\n  " + T("and_more", len(plan) - PREVIEW_LIMIT))

    if dry_run:
        print("\n" + "=" * 62)
        print("  " + T("not_yet"))
        print("=" * 62)
        if not yes(ask("\n  " + T("confirm_go"))):
            print("\n  " + T("cancelled") + "\n")
            return 0

    print("\n  " + T("applying") + "\n")
    ok = errors = 0
    for new_path, old_path in plan:
        if os.path.exists(old_path):
            continue
        try:
            do_rename(new_path, old_path)
            print(f"  <- {os.path.basename(old_path)}")
            ok += 1
        except OSError as e:
            print(f"  !! {e}")
            errors += 1

    print("\n" + "=" * 62)
    print("  " + T("up_done", ok) + (("   " + T("errs", errors)) if errors else ""))
    print("=" * 62 + "\n")
    return 1 if errors else 0


def run_undo_menu(argv_paths, opts):
    """منوی تعاملی بازیابی — همان چیزی که Undo.bat صدا می‌زند."""
    # اگر پوشه‌ای روی .bat کشیده شده، مستقیم سراغ همان برو
    if argv_paths:
        return undo_path(argv_paths[0])

    while True:
        print()
        print("  " + "=" * 58)
        print("  " + T("menu_title").center(58))
        print("  " + "=" * 58)
        print()
        print("   [1] " + T("menu_1"))
        print("   [2] " + T("menu_2"))
        print("   [3] " + T("menu_3"))
        print("   [4] " + T("menu_4"))
        print("   [5] " + T("menu_5"))
        print("   [6] " + T("menu_6"))
        print("   [7] " + T("menu_7"))
        print("   [0] " + T("menu_0"))
        print()
        c = ask("  " + T("menu_pick"))

        if c == "1":
            print("\n  " + T("up_drop"))
            raw = ask("\n  " + T("prompt_path"))
            if raw:
                undo_path(raw)
        elif c == "2":
            undo(latest_log())
        elif c == "3":
            restore_numbers()
        elif c == "4":
            list_logs()
        elif c == "5":
            find_logs_everywhere()
        elif c == "7":
            print("\n  " + T("drop1"))
            rt = ask("\n  " + T("prompt_path"))
            if rt:
                resolve_duplicates([rt], opts)
        elif c == "6":
            print("\n  " + T("pv_ask_file"))
            pv = ask("\n  > ")
            if pv:
                print("\n  " + T("pv_ask_root"))
                rt = ask("\n  > ")
                if rt:
                    log_from_preview(pv, rt)
        elif c in ("0", ""):
            print("\n  " + T("bye") + "\n")
            return 0
        else:
            print("\n  " + T("menu_bad"))

        ask("\n  " + T("menu_back"))



def find_logs_everywhere():
    """
    دنبال rename_log_*.csv در جاهای محتمل می‌گردد:
    کنار اسکریپت، پوشه‌ی والد، دسکتاپ، Downloads، Documents و ریشه‌ی درایوها.
    """
    import string

    spots = [SCRIPT_DIR, os.path.dirname(SCRIPT_DIR), os.getcwd()]

    home = os.path.expanduser("~")
    for sub in ("Desktop", "Downloads", "Documents", "OneDrive/Desktop"):
        spots.append(os.path.join(home, sub))
    spots.append(home)

    if os.name == "nt":
        for letter in string.ascii_uppercase:
            drive = f"{letter}:\\"
            if os.path.isdir(drive):
                spots.append(drive)

    seen_dirs, found = set(), []
    print("\n  " + T("find_hdr"))
    for spot in spots:
        if not spot or not os.path.isdir(spot):
            continue
        key = _nc(spot)
        if key in seen_dirs:
            continue
        seen_dirs.add(key)
        try:
            for f in os.listdir(spot):
                if f.startswith("rename_log_") and ".csv" in f:
                    full = os.path.join(spot, f)
                    if os.path.isfile(full):
                        found.append(full)
        except OSError:
            continue

    # حذف تکراری‌ها
    uniq, seen_files = [], set()
    for f in found:
        k = _nc(f)
        if k not in seen_files:
            seen_files.add(k)
            uniq.append(f)

    if not uniq:
        print("\n  " + T("find_none"))
        print("  " + T("find_none2") + "\n")
        return 0

    here, elsewhere = [], []
    for f in uniq:
        (here if _nc(os.path.dirname(f)) == _nc(SCRIPT_DIR) else elsewhere).append(f)

    print("\n  " + T("find_got", len(uniq)))
    print("  " + "-" * 58)

    for f in here:
        try:
            n = len(read_log(f))
        except Exception:
            n = "?"
        print(f"\n  {os.path.basename(f)}  -  {n}")
        print("      " + T("find_here"))

    for f in elsewhere:
        try:
            n = len(read_log(f))
        except Exception:
            n = "?"
        print(f"\n  {os.path.basename(f)}  -  {n}")
        print(f"      {os.path.dirname(f)}")
        print("      " + T("find_else"))

    if elsewhere:
        print()
        if yes(ask("\n  " + T("find_copy", len(elsewhere)))):
            import shutil
            n = 0
            for f in elsewhere:
                dest = os.path.join(SCRIPT_DIR, os.path.basename(f))
                if os.path.exists(dest):
                    base, ext = os.path.splitext(os.path.basename(f))
                    dest = os.path.join(SCRIPT_DIR, f"{base}_copy{ext}")
                try:
                    shutil.copy2(f, dest)
                    n += 1
                except OSError as e:
                    print(f"  !! {e}")
            print("\n  " + T("find_copied", n) + "\n")
    else:
        print()
    return 0




def folder_size(path):
    """حجم و تعداد فایل‌های یک پوشه (بازگشتی، فقط برای گزارش)."""
    total = count = 0
    for dirpath, _, files in os.walk(path):
        for f in files:
            try:
                total += os.path.getsize(os.path.join(dirpath, f))
                count += 1
            except OSError:
                pass
    return total, count


def human(n):
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if n < 1024:
            return f"{n:.0f} {unit}"
        n /= 1024
    return f"{n:.1f} PB"


def resolve_duplicates(roots, opts, mode=None):
    """
    پوشه‌هایی که بعد از تمیزکاری به یک اسم می‌رسند را مدیریت می‌کند.
    سه حالت:  number (شماره‌گذاری)  |  tag (علامت‌زدن)  |  report (فقط گزارش)
    """
    all_plan = []
    for root in roots:
        root = os.path.abspath(normalize_input_path(str(root)))
        if not os.path.isdir(root):
            print("\n  [!] " + T("not_dir") + f"\n      {root}\n")
            return 1
        plan, _ = build_plan(root, opts)
        all_plan.extend(plan)

    # گروه‌بندی بر اساس اسم مقصد
    groups = defaultdict(list)
    for old_path, new_name in all_plan:
        groups[(os.path.dirname(old_path), new_name.lower())].append((old_path, new_name))

    dupes = {k: v for k, v in groups.items() if len(v) > 1}
    if not dupes:
        print("\n  " + T("dup_none") + "\n")
        return 0

    n_folders = sum(len(v) for v in dupes.values())
    print("\n  " + T("dup_hdr"))
    print("  " + "-" * 58)
    print("  " + T("dup_found", len(dupes), n_folders) + "\n")

    # نمایش با حجم، بزرگ‌ترین اول
    detailed = {}
    for key, items in sorted(dupes.items()):
        infos = []
        for old_path, new_name in items:
            size, cnt = folder_size(old_path)
            infos.append((old_path, new_name, size, cnt))
        infos.sort(key=lambda x: -x[2])
        detailed[key] = infos
        print(f"  \"{items[0][1]}\"")
        for old_path, _, size, cnt in infos:
            print(f"      {os.path.basename(old_path)}")
            print(f"          {T('dup_sz', cnt, human(size))}")
        print()

    if mode is None:
        print("  " + T("dup_how"))
        print("   " + T("dup_o1"))
        print("   " + T("dup_o2"))
        print("   " + T("dup_o3"))
        c = ask("\n  " + T("menu_pick"))
        mode = {"1": "number", "2": "tag", "3": "report"}.get(c, "report")

    if mode == "report":
        print("\n  " + T("dup_tip") + "\n")
        return 0

    renames = []
    for key, infos in detailed.items():
        parent = key[0]
        if mode == "number":
            for i, (old_path, new_name, _, _) in enumerate(infos):
                target = new_name if i == 0 else f"{new_name} ({i + 1})"
                renames.append((old_path, os.path.join(parent, target)))
        else:                                    # tag
            for i, (old_path, new_name, _, _) in enumerate(infos):
                target = new_name if i == 0 else f"{new_name} [DUPLICATE {i}]"
                renames.append((old_path, os.path.join(parent, target)))

    print("\n  " + "-" * 58)
    for old_path, new_path in renames[:PREVIEW_LIMIT]:
        print(f"  {os.path.basename(old_path)}")
        print(f"    ->  {os.path.basename(new_path)}")
    if len(renames) > PREVIEW_LIMIT:
        print("\n  " + T("and_more", len(renames) - PREVIEW_LIMIT))

    print("\n" + "=" * 62)
    print("  " + T("not_yet"))
    print("=" * 62)
    if not yes(ask("\n  " + T("confirm_go"))):
        print("\n  " + T("cancelled") + "\n")
        return 0

    print("\n  " + T("applying") + "\n")
    done, errors = apply_renames(renames)
    print("\n" + "=" * 62)
    if mode == "tag":
        print("  " + T("dup_tagged", len(done)))
        print("  " + T("dup_tip"))
    else:
        print("  " + T("renamed", len(done)))
    if errors:
        print("  " + T("errs", errors))
    if done:
        log = write_log(done)
        print("  " + T("log_at", os.path.basename(log)))
    print("=" * 62 + "\n")
    return 1 if errors else 0


def parse_preview(path):
    """
    فایل preview را می‌خواند و زوج‌های (اسم قدیم، اسم جدید) را برمی‌گرداند.
    ساختار فایل:   اسم قدیم \n "    ->  اسم جدید" \n خط خالی
    بخش تداخل‌ها نادیده گرفته می‌شود (چون اصلا اعمال نشده‌اند).
    """
    try:
        raw = open(path, encoding="utf-8-sig").read()
    except OSError:
        return None

    lines = raw.replace("\r\n", "\n").split("\n")

    # هرچه بعد از سرفصل تداخل‌هاست را دور بریز
    cut = len(lines)
    for i, l in enumerate(lines):
        if l.startswith("Conflicts") or l.startswith("تداخل‌ها"):
            cut = i
            break
    body = lines[:cut]

    pairs, i = [], 0
    while i < len(body):
        line = body[i]
        nxt = body[i + 1] if i + 1 < len(body) else ""
        if nxt.startswith("    ->  "):
            old = line.strip()
            new = nxt[8:].strip()
            if old and new and not old.startswith("=") and not old.startswith("-"):
                pairs.append((old, new))
            i += 2
        else:
            i += 1
    return pairs


def log_from_preview(preview_path, root, dry_run=True):
    """
    از روی preview + مسیر ریشه، یک فایل لاگ می‌سازد
    تا بتوان با گزینه‌ی [1] یا --undo-path برگرداند.
    فقط پوشه‌هایی وارد لاگ می‌شوند که واقعا با اسم جدید روی دیسک‌اند.
    """
    preview_path = normalize_input_path(str(preview_path))
    root = os.path.abspath(normalize_input_path(str(root)))

    if not os.path.isfile(preview_path):
        print("\n  [!] " + T("pv_bad") + "\n")
        return 1
    if not os.path.isdir(root):
        print("\n  [!] " + T("not_dir") + f"\n      {root}\n")
        return 1

    pairs = parse_preview(preview_path)
    if not pairs:
        print("\n  [!] " + T("pv_bad") + "\n")
        return 1

    print("\n  " + T("pv_read", len(pairs)))

    rows, missing = [], 0
    for old_name, new_name in pairs:
        new_path = os.path.join(root, new_name)
        old_path = os.path.join(root, old_name)
        # فقط اگر اسم جدید هست و اسم قدیم نیست → یعنی واقعا اعمال شده
        if os.path.isdir(new_path) and not os.path.exists(old_path):
            rows.append((old_path, new_path))
        else:
            missing += 1

    print("  " + T("pv_match", len(rows)))
    if missing:
        print("  " + T("pv_nomatch", missing))

    if not rows:
        print("\n  " + T("pv_none"))
        print("  " + T("pv_none2") + "\n")
        return 0

    print("\n  " + "-" * 58)
    for old_path, new_path in rows[:PREVIEW_LIMIT]:
        print(f"  {os.path.basename(new_path)}")
        print(f"    ->  {os.path.basename(old_path)}")
    if len(rows) > PREVIEW_LIMIT:
        print("\n  " + T("and_more", len(rows) - PREVIEW_LIMIT))

    if dry_run:
        print("\n" + "=" * 62)
        print("  " + T("not_yet"))
        print("=" * 62)
        if not yes(ask("\n  " + T("confirm_go"))):
            print("\n  " + T("cancelled") + "\n")
            return 0

    log = write_log(rows)
    print("\n" + "=" * 62)
    print("  " + T("pv_built", os.path.basename(log)))
    print("  " + T("pv_next"))
    print("=" * 62 + "\n")
    return 0


def undo(log_path: str):
    if not log_path or not os.path.isfile(log_path):
        print("\n  [!] " + T("undo_none"))
        return 1
    print("\n  " + T("undo_from", os.path.basename(log_path)) + "\n")
    with open(log_path, "r", encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    ok = fail = 0
    for row in reversed(rows):
        old_path, new_path = row["old_path"], row["new_path"]
        if not os.path.isdir(new_path):
            print("  " + T("undo_skip", os.path.basename(new_path)))
            fail += 1
            continue
        try:
            do_rename(new_path, old_path)
            print(f"  <- {os.path.basename(new_path)}  ->  {os.path.basename(old_path)}")
            ok += 1
        except OSError as e:
            print(f"  !! {e}")
            fail += 1
    print("\n  " + T("undo_done", ok) + (("   " + T("undo_fail", fail)) if fail else ""))
    if ok and not fail:
        try:
            os.rename(log_path, log_path + ".done")
        except OSError:
            pass
    return 1 if fail else 0


# ────────────────────────────── حالت خط فرمان ──────────────────────────────


def run_cli(roots, opts):
    for root in roots:
        print(f"\n  {T('path_label')}: {os.path.abspath(root)}")
    print("-" * 72)

    safe, conflicts, scanned = scan(roots, opts)
    print_preview(safe)
    print_conflicts(conflicts)

    print("\n" + "=" * 72)
    if opts.apply:
        done, errors = apply_renames(safe)
        print("  " + T("renamed", len(done)) + (("   " + T("errs", errors)) if errors else ""))
        if done:
            log = write_log(done)
            print("  " + T("log_at", log))
            print("  Undo.bat   /   --undo-last")
        return 1 if errors else 0

    if safe:
        print("  " + T("dry", len(safe), scanned))
        print("  " + T("dry_tip"))
    elif not conflicts:
        print("  " + T("all_clean", scanned))
    return 0


# ────────────────────────────── حالت تعاملی (.bat) ──────────────────────────────


def ask(prompt, default=""):
    try:
        return input(prompt).strip()
    except (EOFError, KeyboardInterrupt):
        print()
        return default


def yes(answer):
    return answer.lower() in {"y", "yes", "بله", "ب", "آره", "1"}


def normalize_input_path(raw: str) -> str:
    p = raw.strip().strip('"').strip("'").strip()
    if len(p) > 3 and p.endswith(("\\", "/")):
        p = p.rstrip("\\/")
    return p


def banner():
    print()
    print("  " + "=" * 58)
    print("  " + T("title").center(58))
    print("  " + "=" * 58)
    print()
    print("   [+] " + T("scope1"))
    print("   [-] " + T("scope2"))
    print("   [-] " + T("scope3"))
    print()


def run_once(roots, opts):
    """یک دور کامل: اسکن → پیش‌نمایش → تأیید → اعمال."""
    bad = [r for r in roots if not os.path.isdir(r)]
    if bad:
        for b in bad:
            print("\n  [!] " + T("not_dir") + f"\n      {b}")
        return 1

    for r in roots:
        print(f"\n  {T('path_label')}: {os.path.abspath(r)}")

    print("\n  " + T("scanning"))
    safe, conflicts, scanned = scan(roots, opts)

    print("\n" + "-" * 62)
    if not safe and not conflicts:
        print("\n  " + T("all_clean", scanned) + "\n")
        return 0

    print("  " + T("preview_hdr", len(safe), scanned))
    print("-" * 62 + "\n")
    print_preview(safe, limit=PREVIEW_LIMIT)
    print_conflicts(conflicts)

    if len(safe) > PREVIEW_LIMIT:
        pv = write_preview_file(safe, conflicts)
        print("\n  " + T("full_list") + f"\n     {os.path.basename(pv)}")

    if not safe:
        print("\n  " + T("no_safe") + "\n")
        return 0

    print("\n" + "=" * 62)
    print("  " + T("not_yet"))
    print("=" * 62)
    ans = ask("\n  " + T("confirm", len(safe)))

    if not yes(ans):
        print("\n  " + T("cancelled") + "\n")
        return 0

    print("\n  " + T("applying") + "\n")
    done, errors = apply_renames(safe)
    print("\n" + "=" * 62)
    print("  " + T("renamed", len(done)) + (("   " + T("errs", errors)) if errors else ""))
    if done:
        log = write_log(done)
        print("  " + T("log_at", os.path.basename(log)))
        print("\n  " + T("undo_hint1"))
        print("  " + T("undo_hint2"))
    print("=" * 62 + "\n")
    return 1 if errors else 0


def run_interactive(argv_paths, opts):
    """حلقه‌ی تعاملی: مسیر بگیر، کار کن، بپرس دوباره یا خروج."""
    banner()

    roots = [normalize_input_path(p) for p in argv_paths] if argv_paths else []
    rc = 0

    while True:
        if not roots:
            print("-" * 62)
            print("  " + T("drop1"))
            print("  " + T("drop2"))
            print("-" * 62)
            raw = ask("\n  " + T("prompt_path"))
            if not raw:
                print("\n  " + T("bye") + "\n")
                return rc
            roots = [normalize_input_path(raw)]

        rc = run_once(roots, opts)
        roots = []                                    # دور بعد دوباره بپرس

        again = ask("  " + T("again"))
        if not yes(again):
            print("\n  " + T("bye") + "\n")
            return rc
        print("\n" + "=" * 62)


# ────────────────────────────── ورودی برنامه ──────────────────────────────


def main():
    p = argparse.ArgumentParser(
        description="تمیزکاری اسم پوشه‌ها — فقط یک سطح، فقط پوشه‌ها، پیش‌فرض گزارش.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    p.add_argument("paths", nargs="*", help='یک یا چند مسیر، مثل "D:\\Series"')
    p.add_argument("--apply", action="store_true", help="اعمال واقعی (بدون این، فقط گزارش)")
    p.add_argument("--interactive", action="store_true", help="حالت پرسش‌وپاسخ (برای .bat)")
    p.add_argument("--title-case", action="store_true", help="اسم‌های لاتین را Title Case کن")
    p.add_argument("--include-hidden", action="store_true", help="پوشه‌های مخفی را هم تغییر بده")
    p.add_argument("--auto-number", action="store_true",
                   help="در تداخل، به‌جای رد کردن، (2) و (3) اضافه کن")
    p.add_argument("--fix-duplicates", choices=["number", "tag", "report"],
                   nargs="?", const=None,
                   help="حل پوشه‌های تکراری: number / tag / report")
    p.add_argument("--keep-numbers", action="store_true", help="کد عددی ابتدای اسم را نگه دار")
    p.add_argument("--keep-seasons", action="store_true", help="نشانه‌ی فصل را نگه دار")
    p.add_argument("--keep-parens", action="store_true", help="پرانتزها را نگه دار")
    p.add_argument("--year-style", choices=["plain", "paren", "keep"],
                   help="سبک سال فیلم: plain=«Name 2021» / paren=«Name (2021)» / keep=دست نزن")
    p.add_argument("--undo", metavar="LOG.csv", help="برگرداندن از روی یک فایل لاگ مشخص")
    p.add_argument("--undo-last", action="store_true", help="برگرداندن آخرین اجرا")
    p.add_argument("--undo-all", action="store_true",
                   help="برگرداندن کاملِ همه‌ی اجراها")
    p.add_argument("--restore-numbers", action="store_true",
                   help="فقط عددها را برگردان، بقیه‌ی تمیزکاری بماند")
    p.add_argument("--list-logs", action="store_true", help="فهرست لاگ‌ها")
    p.add_argument("--find-logs", action="store_true",
                   help="جست‌وجوی لاگ در کل کامپیوتر")
    p.add_argument("--log-from-preview", metavar="PREVIEW.txt",
                   help="ساختن لاگ از روی فایل preview (نیاز به --root)")
    p.add_argument("--root", metavar="PATH",
                   help="مسیر پوشه‌ای که preview رویش اجرا شده بود")
    p.add_argument("--undo-path", metavar="PATH",
                   help="فقط تغییرهای همین مسیر را برگردان")
    p.add_argument("--undo-menu", action="store_true",
                   help="منوی تعاملی بازیابی (برای Undo.bat)")
    p.add_argument("--lang", choices=["fa", "en"],
                   help="زبان پیام‌ها (پیش‌فرض: تشخیص خودکار)")
    args = p.parse_args()

    global LANG, YEAR_STYLE
    LANG = args.lang if args.lang else detect_lang()
    if args.year_style:
        YEAR_STYLE = args.year_style

    args.strip_number = STRIP_LEADING_NUMBER and not args.keep_numbers
    args.strip_season = STRIP_SEASON and not args.keep_seasons
    args.strip_parens = STRIP_PARENS and not args.keep_parens

    for stream in ("stdout", "stderr", "stdin"):     # فارسی در کنسول ویندوز
        try:
            getattr(sys, stream).reconfigure(encoding="utf-8")
        except Exception:
            pass

    if args.fix_duplicates is not None or (
            "--fix-duplicates" in sys.argv and args.paths):
        return resolve_duplicates(args.paths, args, args.fix_duplicates)
    if args.undo_menu:
        return run_undo_menu(args.paths, args)
    if args.undo_path:
        return undo_path(args.undo_path)
    if args.log_from_preview:
        if not args.root:
            print("\n  [!] --root لازم است.  مثال:")
            print('      --log-from-preview preview.txt --root "D:\\Movies"\n')
            return 1
        return log_from_preview(args.log_from_preview, args.root)
    if args.find_logs:
        return find_logs_everywhere()
    if args.list_logs:
        return list_logs()
    if args.restore_numbers:
        return restore_numbers()
    if args.undo_all:
        return undo_all()
    if args.undo_last:
        return undo(latest_log())
    if args.undo:
        return undo(args.undo)
    if args.interactive:
        return run_interactive(args.paths, args)
    if not args.paths:
        p.print_help()
        return 0
    return run_cli(args.paths, args)


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print("\n\n  " + T("stopped") + "\n")
        sys.exit(130)
