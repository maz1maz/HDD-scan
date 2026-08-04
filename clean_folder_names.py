#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import re
def clean_folder_names(path: str) -> str:
    if not isinstance(path, str) or not path.strip():
        return ""
    norm = path.replace('\\', '/').strip('/')
    parts = [p.strip() for p in norm.split('/') if p.strip()]
    if not parts:
        return ""
    root_keywords = ['TV SERIES', 'TVSERIES', 'MOVIES', 'MOVIE', 'FILMS', 'FILM']
    root_idx = -1
    for i, p in enumerate(parts):
        if p.upper() in root_keywords:
            root_idx = i
            break
    core = parts[root_idx + 1] if root_idx != -1 and root_idx + 1 < len(parts) else parts[-1]
    core = re.sub(r'^\d{3,6}\s*', '', core.lstrip('\\/ '))
    core = re.sub(r'\s*[-–—]?\s*Season.*$', '', core, flags=re.IGNORECASE)
    core = re.sub(r'\s*\[.*?\]', '', core, flags=re.IGNORECASE)
    core = core.strip(' -_[]/\\')
    core = re.sub(r'([a-z0-9])([A-Z])', r'\1 \2', core).strip()
    if not core or len(core) < 2:
        return ""
    bad = core.upper()
    if bad in ('TV SERIES', 'TVSERIES', 'TV', 'SERIES') or (bad.startswith('TV') and len(bad) <= 10):
        return ""
    return core
