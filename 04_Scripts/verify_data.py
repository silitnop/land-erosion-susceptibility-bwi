#!/usr/bin/env python
"""Verifikasi bahwa isi Data Tugas/ tidak berubah.

Bandingkan hash SHA256 dengan baseline di 04_Scripts/data_checksums.sha256.
Jalankan dari mana saja:
    python 04_Scripts/verify_data.py
"""
from __future__ import annotations

import hashlib
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MANIFEST = ROOT / "04_Scripts" / "data_checksums.sha256"


def sha256(path: Path, chunk_size: int = 1024 * 1024) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(chunk_size), b""):
            digest.update(chunk)
    return digest.hexdigest()


def main() -> int:
    if not MANIFEST.exists():
        print(f"Manifest tidak ditemukan: {MANIFEST}")
        return 1

    ok = changed = missing = 0
    for line in MANIFEST.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        expected, rel = line.split("  ", 1)
        path = ROOT / Path(rel)
        if not path.exists():
            print(f"HILANG   {rel}")
            missing += 1
            continue
        if sha256(path) == expected:
            ok += 1
        else:
            print(f"BERUBAH  {rel}")
            changed += 1

    print(f"OK: {ok} | berubah: {changed} | hilang: {missing}")
    return 0 if changed == 0 and missing == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
