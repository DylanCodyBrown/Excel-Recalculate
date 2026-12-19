"""Check that memory stays flat when one process serves many requests.

A Function App keeps its worker process alive between requests, so anything the
tool or the engine keeps after a request adds up. This recalculates a workbook
many times in one process, each time from a new temporary folder as a request
would, and prints the resident memory after each request.

    python tools/stress/repeated_requests_test.py WORK_FOLDER [--requests 30] [--rows 5000] [--lookups 100]
"""

from __future__ import annotations

import argparse
import gc
import logging
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
import recalculate_workbook as subject  # noqa: E402
from tools.stress.stress_test import lookup_report  # noqa: E402

ALLOWED_GROWTH_MEGABYTES = 50


def resident_megabytes() -> float:
    for line in Path("/proc/self/status").read_text().splitlines():
        if line.startswith("VmRSS:"):
            return int(line.split()[1]) / 1024
    return 0.0


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("work_folder", type=Path)
    parser.add_argument("--requests", type=int, default=30)
    parser.add_argument("--rows", type=int, default=5000)
    parser.add_argument("--lookups", type=int, default=100)
    options = parser.parse_args()
    options.work_folder.mkdir(parents=True, exist_ok=True)
    logging.disable(logging.CRITICAL)
    built = lookup_report(options.work_folder, options.rows, options.lookups, whole_columns=False)
    memory: list[float] = []
    for request in range(1, options.requests + 1):
        with tempfile.TemporaryDirectory(prefix="request-") as folder:
            subject.build_default_recalculator().recalculate(built.inputs, Path(folder) / "output.xlsx")
        gc.collect()
        memory.append(resident_megabytes())
        print(f"request {request:3}: resident memory {memory[-1]:7.1f} megabytes", flush=True)
    settled = memory[min(2, len(memory) - 1)]
    growth = memory[-1] - settled
    print(f"growth after the third request: {growth:.1f} megabytes (allowed {ALLOWED_GROWTH_MEGABYTES})")
    return 0 if growth <= ALLOWED_GROWTH_MEGABYTES else 1


if __name__ == "__main__":
    sys.exit(main())
