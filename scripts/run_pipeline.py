"""One command for the full refresh: fetch -> rebuild model -> recalc/check -> memo, charts, README.
Stops at the first failing step so a broken run never overwrites good outputs in the repo."""
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
offline = ["--offline"] if "--offline" in sys.argv else []
steps = [
    ["scripts/data_refresh.py", *offline],
    ["scripts/build_model.py"],
    ["scripts/recalc.py"],
    ["scripts/build_memo.py"],
]
for step in steps:
    print(f"\n=== {' '.join(step)} ===", flush=True)
    rc = subprocess.run([sys.executable, *step], cwd=ROOT).returncode
    if rc != 0:
        print(f"Pipeline stopped: {step[0]} exited with {rc}")
        sys.exit(rc)
print("\nPipeline complete.")
