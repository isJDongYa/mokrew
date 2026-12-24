# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Assemble source archives without extracting upstream files to the filesystem."""
import argparse
import hashlib
import json
import os
from pathlib import Path
import subprocess
import tarfile
import tempfile
import zipfile

ROOT = Path(__file__).resolve().parent.parent
LEGAL = ROOT / "LICENSES/third-party"
CATALOG = LEGAL / "sources/archives.json"


def sha256(stream):
    value = hashlib.sha256()
    for block in iter(lambda: stream.read(1024 * 1024), b""):
        value.update(block)
    return value.hexdigest()


def digest(path):
    with path.open("rb") as stream:
        return sha256(stream)


def normalize(source, output, mode="gitiles-tar"):
    # Gitiles regenerates mtime and PAX records for every request. Rebuild
    # a deterministic tar, retaining every regular file and executable bit.
    with tarfile.open(source, "r:gz") as archive, tarfile.open(output, "w", format=tarfile.PAX_FORMAT) as result:
        seen = set()
        for entry in sorted(archive, key=lambda item: item.name):
            name = entry.name
            if mode == "electron-build":
                # Keep build inputs. Tests, demonstration media and unrelated
                # developer tooling do not belong in the FFmpeg source kit.
                top, _, name = name.partition("/")
                if top != "electron-45.2.3":
                    raise ValueError(top)
                if name not in {"DEPS", "LICENSE", "BUILD.gn", "filenames.auto.gni"} and not name.startswith(
                        ("build/", "buildflags/", "patches/", "script/")):
                    continue
            if name.startswith("/") or ".." in name.split("/") or name in seen:
                raise ValueError(name)
            seen.add(name)
            if entry.isdir():
                continue
            if not entry.isfile():
                raise ValueError(name)
            info = tarfile.TarInfo(name)
            info.mode = entry.mode & 0o777
            info.size = entry.size
            with archive.extractfile(entry) as stream:
                result.addfile(info, stream)


def acquire(row, cache):
    path = cache / row["file"]
    if not path.is_file():
        with tempfile.TemporaryDirectory(dir=cache) as directory:
            raw = Path(directory) / "download"
            subprocess.run(["curl", "-fsSL", "--proto", "=https", "--proto-redir", "=https",
                            "--max-time", "600", "--retry", "3", "--max-filesize", "180000000",
                            "-o", str(raw), row["url"]], check=True)
            if row.get("normalize"):
                normal = Path(directory) / "normalized"
                normalize(raw, normal, row["normalize"])
                raw = normal
            if digest(raw) != row["sha256"]:
                raise ValueError("Upstream archive changed: " + row["file"])
            os.replace(raw, path)
    if path.stat().st_size != row["size"] or digest(path) != row["sha256"]:
        raise ValueError("Invalid cached source: " + str(path))
    return path


def build(output, cache):
    subprocess.run(["node", "scripts/check-licenses.mjs"], cwd=ROOT, check=True)
    rows = json.loads(CATALOG.read_bytes())
    version = json.loads((ROOT / "package.json").read_bytes())["version"]
    name = f"mokrew-{version}-third-party-sources.zip"
    cache.mkdir(exist_ok=True, parents=True)
    output.mkdir(exist_ok=True, parents=True)
    with tempfile.TemporaryDirectory(dir=output) as working:
        stage = Path(working)
        archive = stage / name
        with zipfile.ZipFile(archive, "w") as bundle:
            for row in rows:
                path = acquire(row, cache)
                compression = zipfile.ZIP_DEFLATED if row.get("normalize") else zipfile.ZIP_STORED
                bundle.write(path, row["component"] + "/" + row["file"], compress_type=compression)
            bundle.write(CATALOG, "archives.json")
            bundle.write(LEGAL / "sources/README.txt", "README.txt")
            registry = json.loads((LEGAL / "registry.json").read_bytes())
            for item in registry["components"]:
                if item.get("sourceRequired"):
                    bundle.write(LEGAL / item["notice"], item["id"] + "/NOTICE.txt")
        with zipfile.ZipFile(archive) as bundle:
            for row in rows:
                with bundle.open(row["component"] + "/" + row["file"]) as member:
                    if sha256(member) != row["sha256"]:
                        raise ValueError(row["file"])
        os.replace(archive, output / name)
    print(output / name)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", type=Path, default=ROOT / "dist/compliance")
    parser.add_argument("--cache", type=Path, default=ROOT / "dist/vendor/third-party")
    args = parser.parse_args()
    build(args.output, args.cache)
