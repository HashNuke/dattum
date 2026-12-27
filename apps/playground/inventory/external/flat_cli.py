# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl==3.1.5"]
# ///
"""Private offline bridge for the pinned LibreOffice expectation checks."""

import hashlib
import json
import sys
from pathlib import Path

from calc import evaluate
from flat import extract, require


def prepare(request, folder, i):
    data = Path(request["path"]).read_bytes()
    digest = hashlib.sha256(data).hexdigest()
    require(digest == request["digest"])
    answers = extract(data, request["addresses"])
    payload = json.dumps(
        {"inputDigest": digest, "answers": answers}, allow_nan=False
    ).encode("utf-8")
    (folder / f"{i}.flat.json").write_bytes(payload)
    return hashlib.sha256(payload).hexdigest()


def run():
    if len(sys.argv) == 2 and sys.argv[1] == "compare":
        version, values = evaluate(json.load(sys.stdin))
        print(json.dumps({"version": version, "values": values}))
        return
    require(len(sys.argv) == 3 and sys.argv[1] == "extract")
    folder = Path(sys.argv[2])
    for n, line in enumerate(sys.stdin):
        print(prepare(json.loads(line), folder, n), flush=True)


if __name__ == "__main__":
    try:
        run()
    except Exception:  # noqa: BLE001 - prevent excerpts or private source paths
        sys.exit("Could not verify local Calc comparisons")
