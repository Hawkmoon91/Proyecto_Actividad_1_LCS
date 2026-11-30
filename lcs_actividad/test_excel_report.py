"""Pruebas del informe, con datos ficticios pequenos solo para validar el escritor."""
from pathlib import Path
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

from excel_report import aggregate_sizes, summarize, write_excel

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"


def cell_value(archive, sheet, address):
    if isinstance(sheet, str):
        root = ET.fromstring(archive.read("xl/workbook.xml"))
        sheet = next(i for i, element in enumerate(root.find(f"{{{S}}}sheets"), 1)
                     if element.get("name") == sheet)
    root = ET.fromstring(archive.read(f"xl/worksheets/sheet{sheet}.xml"))
    cell = root.find(f'.//{{{S}}}c[@r="{address}"]')
    if cell is None:
        return None
    val = cell.find(f"{{{S}}}v")
    if val is None or val.text is None:
        return None
    if cell.get("t") == "s":
        strings = ET.fromstring(archive.read("xl/sharedStrings.xml"))
        return "".join(node.text or "" for node in list(strings)[int(val.text)].iter(f"{{{S}}}t"))
    if cell.get("t") == "str":
        return val.text
    return float(val.text)


def fixture():
    cases = [dict(id="small_2", family="small", n=2, seed=3, x="AG", y="AG"),
             dict(id="random_2", family="random", n=2, seed=1, x="AC", y="AC"),
             dict(id="identical_2", family="identical", n=2, seed=2, x="AC", y="AC")]
    records = []
    for case in cases:
        for version in "ABC":
            for repetition, seconds in enumerate([0.003, 0.001, 0.002], 1):
                records.append(dict(case_id=case["id"], version=version, mode="cpu",
                                    repetition=repetition, status="ok", cpu_s=seconds,
                                    cpu_batch_s=0.25, iterations=125, rss_bytes=1048576,
                                    python_peak_bytes=None, length=2, sequence=case["x"]))
            records.append(dict(case_id=case["id"], version=version, mode="memory",
                                repetition=1, status="ok", cpu_s=0.01, cpu_batch_s=0.01,
                                iterations=1, rss_bytes=1048576, python_peak_bytes=2048,
                                length=2, sequence=case["x"]))
    metadata = dict(timestamp_utc="2026-11-30T12:00:00Z", python="Python de prueba",
                    platform="Entorno de prueba", processor="CPU de prueba", logical_cpus=1,
                    cell_bytes=4, repeats_cpu=3, cpu_limit_A_s=1,
                    cpu_batch_target_s=0.25, wall_limit_per_worker_s=60, finished=True)
    return cases, records, metadata


class ExcelReportTests(unittest.TestCase):
    def test_summary_uses_median_and_units(self):
        cases, records, metadata = fixture()
        summary = summarize(cases, records, metadata["repeats_cpu"])
        self.assertEqual(len(summary), 9)
        self.assertEqual(summary[0]["cpu_median_s"], 0.002)
        self.assertEqual(summary[0]["cpu_min_s"], 0.001)
        self.assertEqual(summary[0]["cpu_max_s"], 0.003)
        with tempfile.TemporaryDirectory() as folder:
            file = write_excel(Path(folder) / "medicion.xlsx", cases, records, metadata)
            with zipfile.ZipFile(file) as archive:
                self.assertEqual(cell_value(archive, "Aleatorias", "D10"), 2)
                self.assertEqual(cell_value(archive, "Aleatorias", "C33"), 2)
                self.assertEqual(cell_value(archive, "Aleatorias", "C56"), 1)
                charts = [n for n in archive.namelist() if n.startswith("xl/charts/chart") and n.endswith(".xml")]
                self.assertEqual(len(charts), 9)
                logs = sum(len(ET.fromstring(archive.read(n)).findall(f'.//{{{C}}}logBase')) for n in charts)
                self.assertEqual(logs, 5)
                settings = ET.fromstring(archive.read("xl/workbook.xml")).find(f"{{{S}}}calcPr")
                self.assertEqual(settings.get("calcMode"), "autoNoTable")

    def test_cutoff_is_not_a_zero_or_final_time(self):
        cases, records, metadata = fixture()
        records = [r for r in records if not (r["case_id"] == "random_2" and r["version"] == "A" and r["mode"] == "memory")]
        for item in records:
            if item["case_id"] == "random_2" and item["version"] == "A":
                item.update(status="cpu_limit", cpu_s=1, length=None, sequence=None)
        with tempfile.TemporaryDirectory() as folder:
            file = write_excel(Path(folder) / "corte.xlsx", cases, records, metadata)
            with zipfile.ZipFile(file) as archive:
                self.assertEqual(cell_value(archive, "Aleatorias", "D10"), "Corte")
                self.assertEqual(cell_value(archive, "Aleatorias", "C33"), "Sin resultado")
                self.assertEqual(cell_value(archive, "Aleatorias", "F56"), "Parcial")

    def test_progress_can_be_saved_without_measurements(self):
        cases, _, metadata = fixture()
        metadata["finished"] = False
        with tempfile.TemporaryDirectory() as folder:
            file = write_excel(Path(folder) / "progreso.xlsx", cases, [], metadata)
            with zipfile.ZipFile(file) as archive:
                self.assertIsNone(archive.testzip())
                self.assertEqual(cell_value(archive, "Aleatorias", "D10"), "Pendiente")
                self.assertEqual(cell_value(archive, "Datos", "C21"), "En curso")

    def test_aggregate_medians_across_distinct_pairs(self):
        cases = [dict(id=f"small_2_p{p}", family="small", n=2, pair=p,
                      seed=p, x="AC", y="AC") for p in (1, 2, 3)]
        items = [dict(case_id=c["id"], family="small", n=2, version="A", status="ok",
                      cpu_median_s=t, rss_max_bytes=m, python_peak_bytes=k)
                 for c, t, m, k in zip(cases, [.002, .004, .018],
                                      [1048576, 2097152, 9437184], [2048, 4096, 18432])]
        # Solo A es necesaria para comprobar esta agrupacion.
        items += [dict(r, version=v) for v in ("B", "C") for r in list(items)]
        group = aggregate_sizes(cases, items)[0]
        self.assertEqual(group["cpu_ms"], 4)
        self.assertEqual(group["cpu_min_ms"], 2)
        self.assertEqual(group["cpu_max_ms"], 18)
        self.assertEqual(group["python_kib"], 4)
        self.assertEqual(group["rss_mib"], 9)

    def test_incomplete_pair_does_not_create_a_complete_average(self):
        cases, records, metadata = fixture()
        summary = summarize(cases, records, metadata["repeats_cpu"])
        first = next(r for r in summary if r["family"] == "random" and r["version"] == "A")
        second = dict(first, case_id="random_2_p2", status="cpu_limit", cpu_median_s=None,
                      python_peak_bytes=None)
        cases.append(dict(cases[1], id="random_2_p2"))
        summary.append(second)
        group = next(g for g in aggregate_sizes(cases, summary)
                     if g["family"] == "random" and g["version"] == "A")
        self.assertEqual(group["expected"], 2)
        self.assertEqual(group["complete"], 1)
        self.assertEqual(group["status"], "cpu_limit")
        self.assertIsNone(group["cpu_ms"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
