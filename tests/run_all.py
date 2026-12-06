#!/usr/bin/env python3
"""无 pytest 也能跑：python3 tests/run_all.py"""
import subprocess, sys, pathlib

root = pathlib.Path(__file__).resolve().parent.parent
tests = sorted(root.glob("tests/test_*.py"))
if not tests:
    print("no tests found"); sys.exit(0)
rc = 0
for t in tests:
    print(f"\n=== {t.name} ===")
    p = subprocess.run([sys.executable, str(t)], cwd=root)
    rc = rc or p.returncode
print("\n" + ("✓ all passed" if rc == 0 else "✗ failures"))
sys.exit(rc)
