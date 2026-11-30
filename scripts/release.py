#!/usr/bin/env python3
"""Package the verified four-volume edition into a versioned release directory."""

import argparse
import json
from pathlib import Path
from shutil import copyfile, copyfileobj
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED, ZIP_STORED

from archive import ROOT, VOLUMES, build, digest, write_json


def package(out):
    expected = json.loads((ROOT / "docs/originals.json").read_text(encoding="utf-8"))
    originals = ROOT / "originals"
    if any(digest(originals / source["filename"]) != source["sha256"] for source in expected):
        raise ValueError("Originals differ from the tracked checksums")

    edition = out / "edition"
    download = out / "download"
    download.mkdir(parents=True, exist_ok=True)
    records = build(originals, edition, include_word_comments=False)
    if records != expected:
        raise ValueError("Extraction differs from the tracked inventory")

    manifest = []
    for volume, (_, name) in VOLUMES.items():
        filename = f"quintessence-{volume}.docx"
        copyfile(originals / name, download / filename)
        released = edition / f"volume-{volume}.json"
        manifest.append({"volume": volume, "originalDownload": filename, "edition": released.name,
                         "sha256": digest(released)})
    write_json(edition / "release-manifest.json", manifest)
    copyfile(ROOT / "docs/originals.json", edition / "originals.json")
    copyfile(ROOT / "docs/provenance.md", edition / "provenance.md")

    archive_name = download / "quintessence-zh-cn.zip"
    with ZipFile(archive_name, "w") as archive:
        for source in sorted(edition.rglob("*")):
            if source.is_dir():
                continue
            name = source.relative_to(edition).as_posix()
            info = ZipInfo(name, date_time=(2022, 11, 20, 0, 0, 0))
            info.compress_type = ZIP_STORED if name.startswith("media/") else ZIP_DEFLATED
            with source.open("rb") as data, archive.open(info, "w") as member:
                copyfileobj(data, member)
    checksums = download / "SHA256SUMS"
    downloads = [*(download / row["originalDownload"] for row in manifest), archive_name]
    checksums.write_text("".join(f"{digest(file)}  {file.name}\n" for file in downloads), encoding="utf-8")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    package(parser.parse_args().output)


if __name__ == "__main__":
    main()
