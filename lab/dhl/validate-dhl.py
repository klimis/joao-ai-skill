from pathlib import Path
import runpy
runpy.run_path(str(Path(__file__).resolve().parent / "tests/redo_20261210/validate_redo.py"), run_name="__main__")
