"""Bundle the Google Slides PDF and PDF.js into a single presentation file."""

import argparse
import base64
import json
from datetime import datetime, timezone
from pathlib import Path


def encoded(path):
    return base64.b64encode(path.read_bytes()).decode("ascii")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pdf", type=Path)
    parser.add_argument("pdfjs", type=Path, help="Installed pdfjs-dist directory")
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    document = Path(__file__).with_name("commission.template.html").read_text(encoding="utf-8")
    timestamp = datetime.fromtimestamp(args.pdf.stat().st_mtime, timezone.utc).isoformat()
    config = {"id": "1rluvHB69_1N-na8Fw8O3KBktu8vde6jd013Fb6hTAYY", "snapshotAt": timestamp}
    modules = args.pdfjs / "legacy" / "build"
    replacements = {
        "@@CONFIG@@": json.dumps(config),
        "@@PDF@@": encoded(args.pdf),
        "@@MEDIA@@": '{"pages":[],"assets":{}}',
        "@@LIBRARY@@": encoded(modules / "pdf.min.mjs"),
        "@@WORKER@@": encoded(modules / "pdf.worker.min.mjs"),
        "@@LICENSE@@": (args.pdfjs / "LICENSE").read_text(encoding="utf-8"),
        "@@PLAYER@@": Path(__file__).with_name("player.js").read_text(encoding="utf-8"),
    }
    for placeholder, value in replacements.items():
        document = document.replace(placeholder, value)
    args.output.write_text(document, encoding="utf-8")
    print(args.output.resolve(), args.output.stat().st_size)


if __name__ == "__main__":
    main()
