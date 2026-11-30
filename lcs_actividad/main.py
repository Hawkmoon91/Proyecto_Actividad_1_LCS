"""Un comando ejecuta las pruebas y todos los experimentos de la actividad."""
import argparse
import json
import os
from pathlib import Path
import subprocess
import sys
import unittest

from benchmark import run_experiments
from lcs import ALGORITHMS


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--solo-tests", action="store_true")
    parser.add_argument("--repeticiones", type=int, default=3)
    parser.add_argument("--limite-cpu", type=float, default=1.0)
    parser.add_argument("--resolver", nargs=2, metavar=("X", "Y"))
    parser.add_argument("--version", choices=list(ALGORITHMS), default="B")
    parser.add_argument("--salida", help="Ruta del Excel; si se omite se crea un archivo nuevo con fecha y hora")
    parser.add_argument("--abrir-excel", action="store_true", help="Abrir el Excel generado al terminar las mediciones")
    args = parser.parse_args()
    if args.repeticiones < 1 or args.limite_cpu <= 0:
        parser.error("Las repeticiones y el limite de CPU deben ser positivos")
    if args.resolver is not None:
        value = ALGORITHMS[args.version](*args.resolver)
        print(json.dumps({"version": args.version, "longitud": len(value), "lcs": value},
                         ensure_ascii=False))
        return
    suite = unittest.defaultTestLoader.discover(str(Path(__file__).resolve().parent),
                                              pattern="test_*.py")
    result = unittest.TextTestRunner(verbosity=2).run(suite)
    if not result.wasSuccessful():
        sys.exit(1)
    if not args.solo_tests:
        report = run_experiments(args.repeticiones, args.limite_cpu, args.salida)
        if args.abrir_excel:
            if os.name == "nt":
                os.startfile(str(report))
            else:
                command = "open" if sys.platform == "darwin" else "xdg-open"
                subprocess.Popen([command, str(report)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


if __name__ == "__main__":
    main()
