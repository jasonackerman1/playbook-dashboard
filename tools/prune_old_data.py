"""Keep only the newest file of each report in a data folder; delete the older copies.

Usage:  python tools/prune_old_data.py cert-data [onboarding-data ...]
        add --dry-run to only list what would be deleted.

Runs in each GitHub Actions workflow right before the dashboards are rebuilt
(2026-12-21, per Jason), so each folder holds just the current files. Older copies
are still in the git history if ever needed.

Rules:
- A "report" is the file name with its MM.DD.YYYY date taken out, e.g.
  Healthcare-Certification-Report-12.15.2026.xlsx -> Healthcare-Certification-Report-.xlsx.
  The newest date (a real date, not alphabetical) is kept, the rest are deleted.
- Accelerate-Cert-Journey-* and Accelerate-Certification-Journey-Report-* are the same
  report under an old and a new name.
- Old fallback files with no date are deleted only once their newer replacements exist
  (the scripts never read them then): "Accelerate Leaderboard Curriculum Report *.xlsx"
  and the Salesforce "report*.xls" files.
- Only .xlsx / .xls / .csv files are touched. JSON lists, the data/ folder (Playbook
  Traffic needs every weekly file) and anything else are never deleted.
"""
import os
import re
import sys

DATA_EXT = ('.xlsx', '.xls', '.csv')
DATE_RE = re.compile(r'(\d{2})\.(\d{2})\.(\d{4})')
ALIASES = {'Accelerate-Cert-Journey-': 'Accelerate-Certification-Journey-Report-'}
NEVER_PRUNE = {'data'}


def report_key(name):
    key = DATE_RE.sub('', name)
    for old, new in ALIASES.items():
        if key.startswith(old):
            key = new + key[len(old):]
    return key


def file_date(name):
    m = DATE_RE.search(name)
    return (m.group(3), m.group(1), m.group(2)) if m else None


def old_fallbacks(names):
    """Undated legacy files that are safe to delete because a newer replacement exists."""
    out = []
    has = lambda prefix: any(n.startswith(prefix) and file_date(n) for n in names)
    for n in names:
        if file_date(n):
            continue
        if n.startswith('Accelerate Leaderboard Curriculum Report') and has('Accelerate-Curriculum-Report-'):
            out.append(n)
        elif re.fullmatch(r'report\d+\.xls', n) and has('New-Opportunities-Report-') \
                and has('New-Opportunity-History-Report-'):
            out.append(n)
    return out


def prune(folder, dry_run=False):
    if os.path.basename(os.path.normpath(folder)) in NEVER_PRUNE:
        print(f'{folder}: skipped (every file is needed)')
        return []
    if not os.path.isdir(folder):
        print(f'{folder}: not found, skipped')
        return []
    names = sorted(n for n in os.listdir(folder) if n.lower().endswith(DATA_EXT))
    groups = {}
    for n in names:
        if file_date(n):
            groups.setdefault(report_key(n), []).append(n)
    doomed = []
    for key, files in groups.items():
        files.sort(key=file_date)
        doomed += files[:-1]
    doomed += old_fallbacks(names)
    for n in sorted(doomed):
        print(f'{folder}: {"would delete" if dry_run else "deleted"} {n}')
        if not dry_run:
            os.remove(os.path.join(folder, n))
    kept = len(names) - len(doomed)
    print(f'{folder}: {len(doomed)} older file(s) {"to delete" if dry_run else "deleted"}, {kept} kept')
    return doomed


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if a != '--dry-run']
    if not args:
        sys.exit(__doc__)
    for f in args:
        prune(f, dry_run='--dry-run' in sys.argv)
