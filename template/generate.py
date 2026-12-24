#!/usr/bin/env python3
"""Build the CMP Word and PowerPoint template from an online-calculator JSON file.

Usage:
    python3 template/generate.py --input template/sample-input.json --out-dir .
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from template.docx_template import build_docx
from template.pptx_template import build_pptx
from template.sizing import MAX_JSON_BYTES, InputError, calculate

DOCX_NAME = "Splunk-Enterprise-and-ES-Editions-CMP.docx"
PPTX_NAME = "Splunk-Enterprise-and-ES-Editions-CMP.pptx"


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
    if Path(name).name != name:
        raise InputError("The output file name is fixed by the template.")
    target = (directory / name).resolve()
    if target.parent != directory:
        raise InputError("The output file must stay inside the output directory.")
    return target


def generate(payload, directory):
    sizing = calculate(payload)
    docx_path = _target(directory, DOCX_NAME)
    pptx_path = _target(directory, PPTX_NAME)
    build_docx(sizing, docx_path)
    build_pptx(sizing, pptx_path)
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
