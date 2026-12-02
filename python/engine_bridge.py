"""Bridge between the Node backend and 'AframePrePostEngine 7.py'.

Usage: python engine_bridge.py <analysis|fetch|report|check> <args.json>
Everything the engine prints goes to stdout (one line = one console line in the UI).
Failures print 'ERROR: ...' to stderr and exit 1. Secrets arrive via environment, not argv.
The engine builds a Tk window at import time, so tkinter is mocked while it loads.
"""
import importlib.util
import json
import os
import shutil
import sys
import time
from pathlib import Path
from unittest.mock import MagicMock

sys.stdout.reconfigure(encoding="utf-8", errors="replace", line_buffering=True)
sys.stderr.reconfigure(encoding="utf-8", errors="replace", line_buffering=True)

ENGINE = Path(os.environ["ENGINE_PATH"])
TK = ("tkinter", "tkinter.ttk", "tkinter.scrolledtext", "tkinter.filedialog")


def load():
    if not ENGINE.exists():
        raise RuntimeError(f"Engine file not found: {ENGINE}")
    import matplotlib
    matplotlib.use("Agg")
    saved = {n: sys.modules.get(n) for n in TK}
    for n in TK:
        sys.modules[n] = MagicMock()
    sys.path.insert(0, str(ENGINE.parent))      # trace_reconstructor / risa_writer live here
    try:
        spec = importlib.util.spec_from_file_location("aframe_engine", ENGINE)
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        return mod
    except Exception as exc:
        raise RuntimeError(
            f"Could not load the engine ({type(exc).__name__}: {exc}). Run "
            "'pip install -r python/requirements-engine.txt' and keep trace_reconstructor.py and "
            "risa_writer.py next to the engine file.") from exc
    finally:
        for n, m in saved.items():
            if m is None:
                sys.modules.pop(n, None)
            else:
                sys.modules[n] = m


def posix(p):
    return str(p).replace("\\", "/")


def report(eng, folder, project, output_name, o):
    print("Generating Report")
    # Trace combine/cleanup are always 'Yes' once trace_save='Yes' (same as the desktop app).
    eng.resultPostProcess(folder, project, f"{folder}/{output_name}", posix(ENGINE.parent / "reportimages"),
                          "ABN", o["image_save"], o["table_config"], o["disp_table"], o["print_full"],
                          o["trace_save"], o["trace_scope"], "Yes", "Yes", o["risa_export"])
    print("Foundation Report Generated Successful")
    shutil.rmtree(f"{folder}/Figures", ignore_errors=True)


def find(folder, needle):
    for f in sorted(Path(folder).iterdir()):
        if f.is_file() and needle in f.name:
            return f.stem
    return None


def project_of(eng, folder, name):
    return eng.readDataFile(name, folder)["aframe_input"]["Site Information"]["Project Name"]


def main():
    mode, args = sys.argv[1], json.load(open(sys.argv[2], encoding="utf-8"))
    eng = load()
    if mode == "check":
        print("Engine loaded")
        return
    folder = posix(args["folder"])
    o = args["options"]
    if mode == "analysis":
        print("Generating JSON file for API request")
        gj = eng.generateJSON(f"{folder}/input.xlsx", folder)
        print("JSON File Created")
        print("Sending API request / Processing the API request")
        eng.runAPI(os.environ["SPILE_AUTH"], folder, gj[0])
        print("API response received")
        report(eng, folder, gj[2], f"{gj[2]}_response", o)
    elif mode == "fetch":
        print("Fetching Data")
        if eng.download_s3_folder(folder, args["run_id"]) != "success":
            raise RuntimeError("Data Not Found")
        print("Data Found")
        name = find(folder, "sfatOutput_")
        if not name:
            raise RuntimeError("No sfatOutput_ file in the downloaded data")
        report(eng, folder, project_of(eng, folder, name), name, o)
    elif mode == "report":
        print("Searching for output file")
        name = find(folder, "sfatOutput_") or find(folder, "_response")
        if not name:
            raise RuntimeError("Upload an sfatOutput_*.json or *_response.json file")
        report(eng, folder, project_of(eng, folder, name), name, o)
    else:
        raise RuntimeError(f"Unknown mode {mode}")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:                         # noqa: BLE001
        print(f"ERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        sys.exit(1)
