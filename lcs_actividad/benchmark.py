"""Experimentos reproducibles: CPU, pico RSS y asignaciones de Python.

Las mediciones de CPU y de tracemalloc se hacen en procesos DIFERENTES.
Solo se usa la biblioteca estandar; RSS funciona en Windows y Unix.
"""
import argparse
from array import array
from datetime import datetime
import ctypes
import json
import os
from pathlib import Path
import platform
import random
import subprocess
import sys
import time
import tracemalloc

from lcs import ALGORITHMS, CpuLimit, is_subsequence

ROOT = Path(__file__).resolve().parent
SIZES = [10, 20, 50, 100, 250, 500, 1000]
SMALL_SIZES = [2, 4, 6, 8, 10]
CONTROL_SIZES = [16, 64, 256, 512, 1000]
PAIRS_PER_SIZE = 3


def peak_rss_bytes():
    """Maximo residente del proceso desde su inicio, incluido interprete."""
    if os.name == "nt":
        from ctypes import wintypes

        class Counters(ctypes.Structure):
            _fields_ = [("cb", wintypes.DWORD), ("PageFaultCount", wintypes.DWORD)] + [
                (name, ctypes.c_size_t) for name in (
                    "PeakWorkingSetSize", "WorkingSetSize", "QuotaPeakPagedPoolUsage",
                    "QuotaPagedPoolUsage", "QuotaPeakNonPagedPoolUsage",
                    "QuotaNonPagedPoolUsage", "PagefileUsage", "PeakPagefileUsage")]

        kernel = ctypes.WinDLL("kernel32", use_last_error=True)
        psapi = ctypes.WinDLL("psapi", use_last_error=True)
        kernel.GetCurrentProcess.restype = wintypes.HANDLE
        psapi.GetProcessMemoryInfo.argtypes = [wintypes.HANDLE, ctypes.c_void_p,
                                               wintypes.DWORD]
        psapi.GetProcessMemoryInfo.restype = wintypes.BOOL
        info = Counters()
        info.cb = ctypes.sizeof(info)
        if not psapi.GetProcessMemoryInfo(kernel.GetCurrentProcess(),
                                          ctypes.byref(info), info.cb):
            raise ctypes.WinError(ctypes.get_last_error())
        return info.PeakWorkingSetSize
    import resource
    value = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
    return value if sys.platform == "darwin" else value * 1024


def generate_cases():
    """Tres parejas distintas por tamano, con semillas fijas y reproducibles."""
    cases = []
    groups = [("small", SMALL_SIZES, 12026), ("random", SIZES, 2026),
              ("identical", CONTROL_SIZES, 9000)]
    for family, sizes, base in groups:
        for size in sizes:
            seen = set()
            for pair in range(1, PAIRS_PER_SIZE + 1):
                seed = base * 100000 + size * 10 + pair
                rng = random.Random(seed)
                while True:
                    x = "".join(rng.choices("ACGT", k=size))
                    y = x if family == "identical" else "".join(rng.choices("ACGT", k=size))
                    if (x, y) not in seen:
                        seen.add((x, y))
                        break
                cases.append({"id": f"{family}_{size}_p{pair}", "family": family,
                              "n": size, "pair": pair, "seed": seed, "x": x, "y": y})
    return cases


def worker(args):
    cases = json.loads((ROOT / "datasets.json").read_text(encoding="utf-8"))
    case = next(c for c in cases if c["id"] == args.case)
    x, y = case["x"], case["y"]
    # Precalentar el contador, sin ejecutar el algoritmo sobre los datos.
    time.process_time_ns()
    if args.trace:
        tracemalloc.start()
    start = time.process_time_ns()
    status, sequence = "ok", None
    iterations = 0
    try:
        # Windows puede cuantizar CPU en intervalos de 15.625 ms. Un lote
        # de al menos 250 ms evita presentar ceros como tiempos de ejecucion.
        # La ejecucion de memoria, en cambio, realiza UNA sola invocacion.
        while True:
            if args.version == "A":
                sequence = ALGORITHMS["A"](x, y, cpu_limit=args.cpu_limit)
            else:
                sequence = ALGORITHMS[args.version](x, y)
            iterations += 1
            if args.trace or time.process_time_ns() - start >= 250_000_000:
                break
    except CpuLimit:
        status = "cpu_limit"
    except RecursionError:
        status = "recursion_error"
    elapsed = (time.process_time_ns() - start) / 1e9
    per_call = elapsed / iterations if status == "ok" else elapsed
    allocation_peak = tracemalloc.get_traced_memory()[1] if args.trace else None
    if args.trace:
        tracemalloc.stop()
    # Fuera de la region de medida; RSS sigue incluyendo el proceso completo.
    rss = peak_rss_bytes()
    if sequence is not None:
        assert is_subsequence(sequence, x) and is_subsequence(sequence, y)
    print(json.dumps({"status": status, "cpu_s": per_call, "cpu_batch_s": elapsed,
                      "iterations": iterations, "rss_bytes": rss,
                      "python_peak_bytes": allocation_peak,
                      "length": len(sequence) if sequence is not None else None,
                      "sequence": sequence}, ensure_ascii=False))


def execute(case, version, limit, trace=False):
    command = [sys.executable, str(Path(__file__).resolve()), "--worker",
               "--case", case["id"], "--version", version,
               "--cpu-limit", str(limit)]
    if trace:
        command.append("--trace")
    try:
        process = subprocess.run(command, capture_output=True, text=True,
                                 encoding="utf-8", timeout=60, check=True)
    except subprocess.TimeoutExpired:
        return {"status": "wall_limit", "cpu_s": None, "rss_bytes": None,
                "python_peak_bytes": None, "length": None, "sequence": None}
    return json.loads(process.stdout)


def run_experiments(repeats=3, cpu_limit=1.0, output_path=None):
    try:
        from excel_report import write_excel
    except ModuleNotFoundError as error:
        if error.name == "xlsxwriter":
            raise SystemExit("Instala la dependencia de Excel: python -m pip install -r requirements.txt") from error
        raise
    cases = generate_cases()
    (ROOT / "datasets.json").write_text(json.dumps(cases, ensure_ascii=False, indent=2), encoding="utf-8")
    raw = []
    metadata = {"timestamp_utc": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
                "python": sys.version, "platform": platform.platform(),
                "processor": platform.processor(), "logical_cpus": os.cpu_count(),
                "cell_bytes": array("I").itemsize, "repeats_cpu": repeats,
                "repeats_memory": 1, "cpu_batch_target_s": 0.250,
                "cpu_limit_A_s": cpu_limit, "wall_limit_per_worker_s": 60,
                "pairs_per_size": PAIRS_PER_SIZE, "finished": False}
    report = Path(output_path).resolve() if output_path else ROOT / "resultados" / (
        "Resultados_LCS_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f") + ".xlsx")
    write_excel(report, cases, raw, metadata)
    print(f"Excel de esta ejecucion: {report}", flush=True)
    print("Mantén el archivo cerrado en Excel mientras se realizan las mediciones.", flush=True)
    for case in cases:
        lengths = []
        for version in ALGORITHMS:
            runs = []
            for repetition in range(repeats):
                result = execute(case, version, cpu_limit)
                raw.append({"case_id": case["id"], "version": version,
                            "mode": "cpu", "repetition": repetition + 1, **result})
                write_excel(report, cases, raw, metadata)
                runs.append(result)
            if all(r["status"] == "ok" for r in runs):
                assert len({r["length"] for r in runs}) == 1
                lengths.append(runs[0]["length"])
                traced = execute(case, version, max(10.0, 10 * cpu_limit), trace=True)
                raw.append({"case_id": case["id"], "version": version,
                            "mode": "memory", "repetition": 1, **traced})
                write_excel(report, cases, raw, metadata)
                assert traced["status"] == "ok", traced
                assert traced["length"] == runs[0]["length"]
            print(f"{case['id']:16} {version}: mediciones guardadas en Excel", flush=True)
        assert len(set(lengths)) == 1, (case["id"], lengths)
    metadata["finished"] = True
    write_excel(report, cases, raw, metadata)
    print(f"Finalizado. Abre el resultado: {report}", flush=True)
    return report


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--worker", action="store_true")
    parser.add_argument("--case")
    parser.add_argument("--version", choices=list(ALGORITHMS))
    parser.add_argument("--trace", action="store_true")
    parser.add_argument("--cpu-limit", type=float, default=1.0)
    parser.add_argument("--repeats", type=int, default=3)
    args = parser.parse_args()
    if args.repeats < 1 or args.cpu_limit <= 0:
        parser.error("repeats y cpu-limit deben ser positivos")
    if args.worker:
        worker(args)
    else:
        run_experiments(args.repeats, args.cpu_limit)
