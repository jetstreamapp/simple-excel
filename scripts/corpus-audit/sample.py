#!/usr/bin/env python3
"""Seeded random sample of the .xlsx members of a (gzipped) tar archive, streamed twice: once to list, once to extract.

Members are written under their sha256 (flat, never the archive path) so a hostile member name cannot escape the output
directory, and a manifest records the original name, size and sha256 of each one. The sample is of member positions,
not names, so a name the archive repeats is one draw per occurrence and --count is the most files written. The archive
is not trusted to be reasonable: more than MAX_MEMBERS spreadsheet members, or more than MAX_TOTAL_BYTES extracted,
ends the run, and a member over MAX_MEMBER_BYTES is skipped (and listed in the manifest's "skipped").

    python3 -I scripts/corpus-audit/sample.py <archive.tar.gz> <out-dir> [--count 3000] [--seed 20261111]
"""
import argparse
import hashlib
import json
import os
import random
import sys
import tarfile

MAX_MEMBERS = 2_000_000
MAX_MEMBER_BYTES = 512 * 1024 * 1024
MAX_TOTAL_BYTES = 64 * 1024 * 1024 * 1024
COPY_CHUNK = 1024 * 1024


def is_spreadsheet(member):
    name = member.name
    return member.isfile() and name.lower().endswith((".xlsx", ".xlsm")) and not os.path.basename(name).startswith("._")


def extract(archive, member, out_dir):
    """Copy a member to out_dir under its sha256, in chunks through a temporary file; returns (file name, bytes), or
    None when the member is longer than MAX_MEMBER_BYTES (the header's size is checked first, the bytes read after)."""
    if member.size > MAX_MEMBER_BYTES:
        return None
    digest = hashlib.sha256()
    written = 0
    partial = os.path.join(out_dir, ".partial")
    source = archive.extractfile(member)
    try:
        with open(partial, "wb") as handle:
            while True:
                chunk = source.read(COPY_CHUNK)
                if not chunk:
                    break
                written += len(chunk)
                if written > MAX_MEMBER_BYTES:
                    return None
                digest.update(chunk)
                handle.write(chunk)
        extension = ".xlsm" if member.name.lower().endswith(".xlsm") else ".xlsx"
        name = digest.hexdigest() + extension
        os.replace(partial, os.path.join(out_dir, name))
        return name, written
    finally:
        if os.path.exists(partial):
            os.remove(partial)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("archive")
    parser.add_argument("out")
    parser.add_argument("--count", type=int, default=3000)
    parser.add_argument("--seed", type=int, default=20261111)
    args = parser.parse_args()

    # Positions among the spreadsheet members, in archive order: the second pass counts the same way.
    population = 0
    with tarfile.open(args.archive, "r|gz") as archive:
        for member in archive:
            if is_spreadsheet(member):
                population += 1
                if population > MAX_MEMBERS:
                    sys.exit(f"more than {MAX_MEMBERS} spreadsheet members in {args.archive}")
    print(f"{population} xlsx members", file=sys.stderr)
    chosen = set(random.Random(args.seed).sample(range(population), min(max(args.count, 0), population)))

    os.makedirs(args.out, exist_ok=True)
    manifest = []
    skipped = []
    total = 0
    position = -1
    with tarfile.open(args.archive, "r|gz") as archive:
        for member in archive:
            if not is_spreadsheet(member):
                continue
            position += 1
            if position not in chosen:
                continue
            result = extract(archive, member, args.out)
            if result is None:
                skipped.append({"source": member.name, "reason": f"over {MAX_MEMBER_BYTES} bytes"})
                continue
            name, size = result
            total += size
            if total > MAX_TOTAL_BYTES:
                sys.exit(f"more than {MAX_TOTAL_BYTES} bytes extracted from {args.archive}")
            manifest.append({"file": name, "source": member.name, "bytes": size, "sha256": name.rsplit(".", 1)[0]})
    with open(os.path.join(args.out, "manifest.json"), "w") as handle:
        json.dump(
            {"archive": os.path.basename(args.archive), "seed": args.seed, "population": population, "files": manifest, "skipped": skipped},
            handle,
            indent=1,
        )
    print(f"wrote {len(manifest)} files to {args.out}", file=sys.stderr)


if __name__ == "__main__":
    main()
