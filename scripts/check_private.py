"""Look for private details in the files git tracks or would add.

Run before every push: python scripts/check_private.py
Finds API keys, emails, laptop paths, and your git and Windows user names, also inside Excel, Word
and zip files. Ignored files are skipped. Matches are masked. Exit code is 1 if anything is found.
"""
# %%
import getpass
import io
import re
import subprocess
import sys
import zipfile
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
PATTERNS = {
    "API key": rb"sk-[A-Za-z0-9_-]{20,}|AIza[0-9A-Za-z_-]{30,}|AKIA[0-9A-Z]{16}|gh[pousr]_[A-Za-z0-9]{30,}",
    "email": rb"[\w.+-]+@[\w-]+\.(?:com|edu|org|net)\b",
    "laptop path": rb"(?<![A-Za-z])[A-Za-z]:(?:\\\\|\\|/(?!/))(?!ProgramData)\w[\w-]{2,}|/(?:Users|home)/\w+",
}
SKIP = (".png", ".jpg", ".jpeg", ".pdf")
DATA = (".jsonl", "sheet1.xml", "sharedStrings.xml")

# %% Your own names, read from this computer so they are not written in this file
git_name = subprocess.run(["git", "config", "user.name"], cwd=REPO, capture_output=True, text=True).stdout
names = sorted({n.lower() for n in git_name.split() + [getpass.getuser()] if len(n) > 3})
if names:
    PATTERNS["name"] = "|".join(re.escape(n) for n in names).encode()

# %% Files git tracks or would add
command = ["git", "ls-files", "-z", "--cached", "--others", "--exclude-standard"]
listed = subprocess.run(command, cwd=REPO, capture_output=True, check=True).stdout.decode("utf-8")
files = [f for f in listed.split("\0") if f and (REPO / f).is_file()]

# %%
found = 0
for file in files:
    if file.lower().endswith(SKIP):
        continue
    content = (REPO / file).read_bytes()
    parts = {file: content}
    if zipfile.is_zipfile(io.BytesIO(content)):
        archive = zipfile.ZipFile(io.BytesIO(content))
        parts = {}
        for member in archive.namelist():
            if not member.lower().endswith(SKIP):
                parts[f"{file} > {member}"] = archive.read(member)
    for place, text in parts.items():
        for kind, pattern in PATTERNS.items():
            if kind == "name" and place.endswith(DATA):
                continue    # Turkish place and project names can contain the same letters
            matches = re.findall(pattern, text, flags=re.IGNORECASE if kind == "name" else 0)
            if matches:
                found += 1
                example = matches[0].decode("utf-8", "replace")
                print(f"{kind:12} {len(matches):5}x  {place}   {example[:6]}...")

print(f"\n{len(files)} files checked, {found} problem(s)" if found else f"{len(files)} files checked, nothing private found")
sys.exit(1 if found else 0)
