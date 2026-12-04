#!/usr/bin/env python3
"""Save a Claude Docs connector Word export to a .docx file.

When Claude exports a doc with the connector (`export`, format "docx"), the file comes back
as base64 inside the tool result. Claude Code saves large results to a file and gives its
path. Point this script at that file (or at the session transcript .jsonl) and it writes the
most recent docx export it finds:

    python3 save_export.py <tool-result file or transcript.jsonl> --out "Doc name.docx"

Prints the saved path and the export's own file name. Standard library only.
"""
import argparse, base64, json, re, sys
from pathlib import Path


def candidates(text):
    """Every JSON object in `text` that carries a docx export."""
    dec = json.JSONDecoder()
    for m in re.finditer(r'\{"verdict"', text):
        try:
            obj, _ = dec.raw_decode(text, m.start())
        except ValueError:
            continue
        data = obj.get("data") or obj.get("value") or {}
        if isinstance(data, dict) and data.get("format") == "docx" and data.get("bytes_b64"):
            yield data


def strings(path):
    raw = Path(path).read_text(encoding="utf8", errors="replace")
    yield raw
    # tool-result files are JSON ([{type, text}]) and transcripts are JSON lines; the export
    # sits inside escaped strings there, so also look inside every string value
    def walk(x):
        if isinstance(x, str):
            if '"bytes_b64"' in x:
                yield x
        elif isinstance(x, dict):
            for v in x.values():
                yield from walk(v)
        elif isinstance(x, list):
            for v in x:
                yield from walk(v)
    try:
        yield from walk(json.loads(raw))
    except ValueError:
        for line in raw.splitlines():
            if '"bytes_b64' in line:
                try:
                    yield from walk(json.loads(line))
                except ValueError:
                    pass


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("source")
    ap.add_argument("--out", help="where to write the .docx (default: the export's own name, here)")
    a = ap.parse_args()
    found = None
    for s in strings(a.source):
        for data in candidates(s):
            found = data  # the last one wins
    if not found:
        sys.exit("No Word export found in %s. Export the doc with format docx first." % a.source)
    blob = base64.b64decode(found["bytes_b64"])
    if blob[:2] != b"PK":
        sys.exit("The export isn't a valid .docx (bad header).")
    out = Path(a.out or found.get("name") or "export.docx")
    out.write_bytes(blob)
    print(json.dumps({"saved": str(out), "export_name": found.get("name"), "bytes": len(blob)}))


if __name__ == "__main__":
    main()
