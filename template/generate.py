#!/usr/bin/env python3
"""Build the CMP Word and PowerPoint template from an online-calculator JSON file.

Usage:
    python3 template/generate.py --input template/sample-input.json --out-dir .
    python3 template/generate.py --input template/sample-input-multisite.json --out-dir .
"""

from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from template.docx_template import build_docx
from template.multisite import calculate as calculate_multi
from template.multisite_docs import build_multisite_docx, build_multisite_pptx
from template.pptx_template import build_pptx
from template.sizing import MAX_JSON_BYTES, InputError, calculate, site_name
from template.text import file_stamp


def _load(path):
    source = Path(path)
    if not source.is_file():
        raise InputError("The calculator input file does not exist.")
    raw = source.read_bytes()
    if len(raw) > MAX_JSON_BYTES:
        raise InputError("The calculator input file is larger than 64 KB.")
    try:
        text = raw.decode("utf-8")
    except UnicodeDecodeError:
        raise InputError("The calculator input file must be UTF-8 JSON.")
    try:
        payload = json.loads(text)
    except json.JSONDecodeError:
        raise InputError("The calculator input file is not valid JSON.")
    return payload


def _out_dir(path):
    directory = Path(path).expanduser().resolve()
    directory.mkdir(parents=True, exist_ok=True)
    if not directory.is_dir():
        raise InputError("The output path is not a directory.")
    return directory


def _target(directory, name):
    if Path(name).name != name or not name.startswith("Splunk-Enterprise-and-ES-Editions-CMP-"):
        raise InputError("The output file name is fixed by the template.")
    directory = directory.resolve()
    target = (directory / name).resolve()
    if target.parent != directory:
        raise InputError("The output file must stay inside the output directory.")
    return target


def generate(payload, directory, when=None):
    if not isinstance(payload, dict):
        raise InputError("The calculator file must be a JSON object.")
    site = site_name(payload.get("site"))
    moment = when or datetime.now().replace(second=0, microsecond=0)
    if site == "multi-site":
        sizing = calculate_multi(payload)
        build_word, build_slides = build_multisite_docx, build_multisite_pptx
    else:
        sizing = calculate(payload)
        build_word, build_slides = build_docx, build_pptx
    sizing.raw["site"] = site
    sizing.raw["generatedAt"] = moment
    stamp = file_stamp(site, moment)
    docx_path = _target(directory, f"Splunk-Enterprise-and-ES-Editions-CMP-{stamp}.docx")
    pptx_path = _target(directory, f"Splunk-Enterprise-and-ES-Editions-CMP-{stamp}.pptx")
    build_word(sizing, docx_path)
    build_slides(sizing, pptx_path)
    return sizing, docx_path, pptx_path


def main(argv=None):
    parser = argparse.ArgumentParser(description="Generate the CMP sizing template from calculator inputs.")
    parser.add_argument("--input", required=True, help="JSON file downloaded from the online calculator.")
    parser.add_argument("--out-dir", default=".", help="Directory for the Word and PowerPoint files.")
    args = parser.parse_args(argv)
    try:
        sizing, docx_path, pptx_path = generate(_load(args.input), _out_dir(args.out_dir))
    except InputError as exc:
        print(str(exc), file=sys.stderr)
        return 2
    state = "Ready" if sizing.ready else "Review"
    print(f"{state}: {sizing.servers} servers, {sizing.cores} cores, {sizing.ram} GB RAM, {sizing.indexers} indexers.")
    print(docx_path)
    print(pptx_path)
    if not sizing.ready:
        for name, ok, detail in sizing.checks:
            if not ok:
                print(f"Check failed: {name}. {detail}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
