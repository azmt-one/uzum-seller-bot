from __future__ import annotations

from pathlib import Path


path = Path("main.py")
source = path.read_text(encoding="utf-8")
helper_name = "_legacy_nonsecurity_sha1"

if helper_name not in source:
    occurrences = source.count("hashlib.sha1(")
    if occurrences != 10:
        raise RuntimeError(f"Expected 10 legacy SHA1 call sites, found {occurrences}")
    source = source.replace("hashlib.sha1(", f"{helper_name}(")
    anchor = "FULL_TRIAL_R47_LOADED = True\n"
    helper = '''FULL_TRIAL_R47_LOADED = True


def _legacy_nonsecurity_sha1(data: bytes):
    """Preserve historical deterministic fingerprints; never use for auth/signing."""
    return hashlib.sha1(data, usedforsecurity=False)
'''
    if anchor not in source:
        raise RuntimeError("full-trial marker anchor not found")
    source = source.replace(anchor, helper, 1)
    path.write_text(source, encoding="utf-8")
    print(f"Marked {occurrences} legacy SHA1 fingerprints as non-security")
else:
    print("legacy SHA1 helper already applied")
