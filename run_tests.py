"""Runs ALL the tests in one go and prints a single summary.

    python run_tests.py

The tests run inside a temporary folder (STOCK_SYSTEM_HOME) with their own freshly built sample
workbooks, so your real data, backups, logs and reports are never touched or overwritten.
"""
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent
RESULT_RE = re.compile(r"RESULT: (\d+) passed, (\d+) failed")


def parse_result(text: str):
    """(passed, failed) from the LAST 'RESULT: x passed, y failed' line, or None if there is none."""
    matches = RESULT_RE.findall(text)
    return (int(matches[-1][0]), int(matches[-1][1])) if matches else None


def _run(args: list, env: dict) -> subprocess.CompletedProcess:
    return subprocess.run(args, cwd=ROOT, env=env, capture_output=True, text=True)


def main() -> int:
    tests = sorted((ROOT / "tests").glob("test_phase*.py"))
    home = Path(tempfile.mkdtemp(prefix="stock_tests_"))
    env = dict(os.environ, STOCK_SYSTEM_HOME=str(home), PYTHONUTF8="1")
    total_passed = total_failed = crashed = 0
    started = time.time()

    print("Running all tests in an isolated temporary folder (your own data is not touched).\n")
    try:
        for flags in (["--force"], ["--errors", "--force"]):
            proc = _run([sys.executable, "-m", "src.sample_data", *flags], env)
            if proc.returncode != 0:
                print("Could not build the sample workbooks:\n", proc.stdout[-1500:], proc.stderr[-1500:])
                return 1

        print(f"  {'test file':<20}{'passed':>8}{'failed':>8}{'time':>9}   result")
        print("  " + "-" * 58)
        for test in tests:
            t0 = time.time()
            proc = _run([sys.executable, str(test)], env)
            result = parse_result(proc.stdout)
            seconds = time.time() - t0
            if result is None:
                crashed += 1
                print(f"  {test.name:<20}{'-':>8}{'-':>8}{seconds:>8.1f}s   CRASHED")
                print("      " + "\n      ".join((proc.stdout + proc.stderr).strip().splitlines()[-8:]))
                continue
            passed, failed = result
            total_passed += passed
            total_failed += failed
            print(f"  {test.name:<20}{passed:>8}{failed:>8}{seconds:>8.1f}s   {'OK' if not failed else 'FAILED'}")
            if failed:
                for line in proc.stdout.splitlines():
                    if "[FAIL]" in line:
                        print("      " + line.strip())
    finally:
        shutil.rmtree(home, ignore_errors=True)

    print("  " + "-" * 58)
    print(f"  {'TOTAL':<20}{total_passed:>8}{total_failed:>8}{time.time() - started:>8.1f}s")
    ok = total_failed == 0 and crashed == 0 and total_passed > 0
    print("\nALL TESTS PASSED" if ok else "\nSOME TESTS FAILED - read the lines marked [FAIL] / CRASHED above.")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
