#!/usr/bin/env python3
"""allin: declare output files for the driver (size and SHA-256 are computed here, not written by hand).

Usage (inside the Copilot sandbox):
  python3 allin_out.py <STAGE> <file> [<file> ...]      copy each file to /mnt/user-data/outputs, print ALLIN-<STAGE>-DONE
  python3 allin_out.py <STAGE> --fail <reason>          print ALLIN-<STAGE>-FAIL {"reason": ...}

STAGE is one of T, A, S, X. File names must be ASCII (letters, digits, dot, underscore, hyphen).
Paste the printed ALLIN-... line as is, alone in a code block, at the very end of the reply,
and attach every listed file so that it can be downloaded.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import sys

OUT_DIR = "/mnt/user-data/outputs"
NAME_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{0,120}$")


def main():
    a = sys.argv[1:]
    if len(a) < 2 or a[0] not in ("T", "A", "S", "X", "Z"):
        print(__doc__)
        sys.exit(2)
    stage = a[0]
    if a[1] == "--fail":
        reason = re.sub(r"[^A-Za-z0-9_.:-]", "_", a[2] if len(a) > 2 else "unknown")[:60]
        print(f"ALLIN-{stage}-FAIL " + json.dumps({"reason": reason}, ensure_ascii=True))
        return
    out_dir = OUT_DIR if os.path.isdir(os.path.dirname(OUT_DIR)) else os.getcwd()
    os.makedirs(out_dir, exist_ok=True)
    outs = []
    for src in a[1:]:
        name = os.path.basename(src)
        if not NAME_RE.match(name) or ".." in name:
            print(f"ALLIN-{stage}-FAIL " + json.dumps({"reason": "bad_name"}, ensure_ascii=True))
            sys.exit(1)
        dst = os.path.join(out_dir, name)
        if os.path.abspath(src) != os.path.abspath(dst):
            shutil.copyfile(src, dst)
        with open(dst, "rb") as f:
            data = f.read()
        outs.append({"name": name, "bytes": len(data), "sha256": hashlib.sha256(data).hexdigest()})
    print(f"ALLIN-{stage}-DONE " + json.dumps({"outputs": outs}, ensure_ascii=True))


if __name__ == "__main__":
    main()
