"""Runs every products/<slug>/build.py to regenerate deliverables."""
import pathlib, runpy, sys
root = pathlib.Path(__file__).resolve().parents[1]
failed = []
for build in sorted(root.glob("*/build.py")):
    print(f"→ {build.parent.name}")
    try:
        runpy.run_path(str(build), run_name="__main__")
    except Exception as e:  # noqa
        failed.append((build.parent.name, e)); print(f"   FAILED: {e}")
if failed:
    print("\nFailed:", ", ".join(n for n, _ in failed)); sys.exit(1)
print("\nAll products built.")
