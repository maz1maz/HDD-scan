# HDD-scan

**HDD Media Cleaner CLI**

## Main Files
- `hdd_cleaner_cli.py`
- `clean_folder_names.py`

## Cleaning Rule
- Remove **only** leading catalog number (e.g. 1674, 00469)
- **Preserve** years in parentheses: (2010), (2008)

## Usage (CMD)
```cmd
python hdd_cleaner_cli.py --movies "G:\Movies" --dry-run
python hdd_cleaner_cli.py --movies "G:\Movies" --rename

python hdd_cleaner_cli.py --tv "G:\TV Series" --dry-run
python hdd_cleaner_cli.py --tv "G:\TV Series" --rename
```

First run with `--dry-run`, then `--rename`.

**Final version - 2026**
