"""Genera el informe Excel directamente desde las mediciones de Python.

No lee resultados de ejemplo ni utiliza una plantilla. Cada llamada crea un
libro nuevo y lo sustituye de forma atomica cuando la escritura termina.
XlsxWriter se usa exclusivamente para presentar datos, nunca para resolver LCS.
"""
from datetime import datetime
from pathlib import Path
import os
import statistics
import tempfile
import zipfile
import xml.etree.ElementTree as ET

import xlsxwriter


NAMES = {"A": "Recursiva", "B": "Hirschberg", "C": "Tabular"}
COLORS = {"A": "#9C7956", "B": "#233B50", "C": "#336B87"}
FONT = "Helvetica Neue"


def summarize(cases, runs, repeats):
    """Distingue pendientes, mediciones parciales, cortes y resultados completos."""
    result = []
    for case in cases:
        for version in NAMES:
            records = [r for r in runs if r["case_id"] == case["id"]
                       and r["version"] == version]
            cpu = [r for r in records if r["mode"] == "cpu"]
            memory = [r for r in records if r["mode"] == "memory"]
            if not cpu:
                status = "pending"
            elif len(cpu) < repeats:
                status = "running"
            else:
                states = {r["status"] for r in cpu}
                status = cpu[0]["status"] if len(states) == 1 else "mixed"
            complete = status == "ok"
            times = [r["cpu_s"] for r in cpu if r["cpu_s"] is not None]
            rss = [r["rss_bytes"] for r in cpu if r["rss_bytes"] is not None]
            peak = memory[-1]["python_peak_bytes"] if memory and memory[-1]["status"] == "ok" else None
            result.append({"case_id": case["id"], "family": case["family"],
                           "n": case["n"], "version": version, "status": status,
                           "length": cpu[0]["length"] if complete else None,
                           "cpu_median_s": statistics.median(times) if complete else None,
                           "cpu_min_s": min(times) if complete else None,
                           "cpu_max_s": max(times) if complete else None,
                           "rss_max_bytes": max(rss) if rss else None,
                           "python_peak_bytes": peak,
                           "cpu_to_cut_s": statistics.median(times) if times and not complete else None,
                           "cpu_repetitions": len(cpu), "memory_status": memory[-1]["status"] if memory else "pending"})
    return result


def aggregate_sizes(cases, summary):
    """Resume tres parejas sin confundirlas con las repeticiones de una pareja.

    CPU: mediana de los tiempos medianos de las parejas completas.
    Python: mediana de los picos de las parejas. RSS: maximo observado.
    Si falta alguna pareja, no se publica una CPU completa para ese tamano.
    """
    result = []
    keys = dict.fromkeys((c["family"], c["n"]) for c in cases)
    for family, size in keys:
        for version in NAMES:
            items = [r for r in summary if r["family"] == family and r["n"] == size
                     and r["version"] == version]
            complete = sum(r["status"] == "ok" for r in items)
            pending = sum(r["status"] in ("pending", "running") for r in items)
            cuts = sum(r["status"] == "cpu_limit" for r in items)
            status = ("ok" if complete == len(items) else "pending" if pending
                      else "cpu_limit" if cuts else "error")
            times = [r["cpu_median_s"] * 1000 for r in items if r["cpu_median_s"] is not None]
            rss = [r["rss_max_bytes"] / 1048576 for r in items if r["rss_max_bytes"] is not None]
            peaks = [r["python_peak_bytes"] / 1024 for r in items if r["python_peak_bytes"] is not None]
            result.append(dict(family=family, n=size, version=version, expected=len(items),
                               complete=complete, pending=pending, cuts=cuts, status=status,
                               cpu_ms=statistics.median(times) if status == "ok" else None,
                               cpu_min_ms=min(times) if status == "ok" else None,
                               cpu_max_ms=max(times) if status == "ok" else None,
                               rss_mib=max(rss) if rss else None,
                               python_kib=statistics.median(peaks) if len(peaks) == len(items) else None,
                               scope="Completo" if status == "ok" else "Parcial" if rss else "Pendiente"))
    return result


def write_excel(destination, cases, runs, metadata):
    """Escribe tablas, mediciones originales, protocolo y nueve graficos nativos."""
    destination = Path(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)
    descriptor, temporary = tempfile.mkstemp(suffix=".xlsx", dir=destination.parent)
    os.close(descriptor)
    summary = summarize(cases, runs, metadata["repeats_cpu"])
    try:
        _build(Path(temporary), cases, runs, metadata, summary)
        _set_book_defaults(Path(temporary))
        os.replace(temporary, destination)
    except Exception:
        Path(temporary).unlink(missing_ok=True)
        raise
    return destination


def _set_book_defaults(path):
    """Guarda las opciones de calculo y la fuente Normal del propio libro."""
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ET.register_namespace("", ns)
    ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
    with zipfile.ZipFile(path) as archive:
        files = {item.filename: archive.read(item.filename) for item in archive.infolist()}
    root = ET.fromstring(files["xl/workbook.xml"])
    settings = root.find("{" + ns + "}calcPr")
    if settings is not None:
        settings.set("calcMode", "autoNoTable")
        settings.set("iterate", "1")
        settings.set("iterateCount", "100")
        settings.set("iterateDelta", "0.001")
    files["xl/workbook.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    styles = ET.fromstring(files["xl/styles.xml"])
    normal = styles.find("{" + ns + "}fonts/{" + ns + "}font")
    if normal is not None:
        normal.find("{" + ns + "}name").set("val", FONT)
        normal.find("{" + ns + "}sz").set("val", "11")
        for node in list(normal):
            if node.tag == "{" + ns + "}scheme":
                normal.remove(node)
    files["xl/styles.xml"] = ET.tostring(styles, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for filename, data in files.items():
            archive.writestr(filename, data)


def _build(destination, cases, runs, metadata, summary):
    with xlsxwriter.Workbook(destination, {"default_date_format": "yyyy-mm-dd hh:mm:ss"}) as book:
        book.set_properties({"title": "Experimentos de LCS", "author": "Juan Parrales Amuedo"})
        book.set_calc_mode("auto_no_tables")
        basic = {"font_name": FONT, "font_size": 10, "valign": "vcenter"}
        formats = {
            "text": book.add_format(basic),
            "num": book.add_format({**basic, "align": "right", "num_format": "0.000"}),
            "seconds": book.add_format({**basic, "align": "right", "num_format": "0.000000"}),
            "mem": book.add_format({**basic, "align": "right", "num_format": "0.00"}),
            "int": book.add_format({**basic, "align": "right", "num_format": "#,##0"}),
            "result": book.add_format({**basic, "align": "right"}),
            "title": book.add_format({**basic, "font_size": 14, "bold": True, "font_color": "#233B50", "bottom": 1, "bottom_color": "#CBD4DB"}),
            "header": book.add_format({**basic, "bold": True, "align": "center", "text_wrap": True, "bg_color": "#F2F2F2", "bottom": 1, "bottom_color": "#D0D6DA"}),
            "section": book.add_format({**basic, "bold": True, "bg_color": "#E5EDF2", "font_color": "#233B50"}),
            "note": book.add_format({**basic, "font_color": "#56636C", "italic": True}),
            "date": book.add_format({**basic, "num_format": "yyyy-mm-dd hh:mm:ss"}),
            "warning": book.add_format({**basic, "font_color": "#9C5700", "bg_color": "#FFF0D6"}),
        }
        sheets = {name: book.add_worksheet(name) for name in
                  ["Pequenas", "Aleatorias", "Identicas", "Calculos", "Mediciones", "Datos"]}
        for name, sheet in sheets.items():
            sheet.hide_gridlines(2)
            sheet.set_default_row(14)
            sheet.set_column("A:A", 2)
            sheet.set_landscape()
            sheet.set_margins(0.25, 0.25, 0.25, 0.25)
            sheet.fit_to_pages(1, 0)
            sheet.set_zoom(90 if name in ("Pequenas", "Aleatorias", "Identicas") else 100)
        def title(sheet, text, last=17):
            sheet.set_row(1, 23)
            for col in range(1, last + 1):
                sheet.write_blank(1, col, None, formats["title"])
            sheet.merge_range(1, 1, 1, min(last, 6), text, formats["title"])
            sheet.write(2, 1, sheet.name, formats["note"])
        def header(sheet, row, labels):
            sheet.set_row(row, 30)
            for col, label in enumerate(labels, 1):
                sheet.write(row, col, label, formats["header"])
        def section(sheet, row, text):
            sheet.set_row(row, 18)
            for col in range(1, 7):
                sheet.write_blank(row, col, None, formats["section"])
            sheet.merge_range(row, 1, row, 6, text, formats["section"])
            sheet.write(row, 0, "x", formats["note"])

        # Los datos originales conservan sus unidades y una observacion por fila.
        raw = sheets["Mediciones"]
        title(raw, "Mediciones originales", 14)
        raw.write(4, 1, "Fuente: procesos de medida ejecutados por benchmark.py.", formats["note"])
        labels = ["Familia", "Pareja", "Longitud n", "Version", "Modo", "Repeticion", "Estado",
                  "CPU llamada s", "CPU lote s", "Invocaciones", "Pico RSS bytes",
                  "Pico Python bytes", "Longitud LCS", "LCS obtenida"]
        raw.set_column("B:B", 15, formats["text"])
        raw.set_column("C:C", 23, formats["text"])
        raw.set_column("D:H", 16, formats["result"])
        raw.set_column("I:J", 20, formats["seconds"])
        raw.set_column("K:M", 20, formats["int"])
        raw.set_column("N:N", 16, formats["int"])
        raw.set_column("O:O", 80, formats["text"])
        header(raw, 5, labels)
        case_map = {c["id"]: c for c in cases}
        cpu_rows, memory_rows = {}, {}
        for number, item in enumerate(runs, 6):
            case = case_map[item["case_id"]]
            values = [case["family"], item["case_id"], case["n"], item["version"], item["mode"],
                      item["repetition"], item["status"], item["cpu_s"], item.get("cpu_batch_s"),
                      item.get("iterations"), item["rss_bytes"], item["python_peak_bytes"],
                      item["length"], item["sequence"]]
            raw.write_row(number, 1, values)
            key = (item["case_id"], item["version"])
            if item["mode"] == "cpu":
                cpu_rows.setdefault(key, []).append(number + 1)
            else:
                memory_rows[key] = number + 1
        if runs:
            raw.autofilter(5, 1, 5 + len(runs), 14)
        raw.freeze_panes(6, 3)

        d = sheets["Datos"]
        title(d, "Protocolo y entorno de esta ejecucion", 8)
        d.set_column("B:B", 38, formats["text"])
        d.set_column("C:C", 85, formats["text"])
        d.set_column("D:I", 13, formats["text"])
        pairs = [("Repeticiones CPU", metadata["repeats_cpu"]),
                 ("Limite CPU de A en segundos", metadata["cpu_limit_A_s"]),
                 ("Duracion minima del lote en s", metadata["cpu_batch_target_s"]),
                 ("Repeticiones memoria", 1),
                 ("Limite externo en segundos", metadata["wall_limit_per_worker_s"]),
                 ("Inicio UTC", datetime.fromisoformat(metadata["timestamp_utc"].replace("Z", "+00:00")).replace(tzinfo=None)),
                 ("Python", metadata["python"]), ("Sistema", metadata["platform"]),
                 ("Procesador", metadata["processor"]), ("Procesadores logicos", metadata["logical_cpus"]),
                 ("Bytes por celda", metadata["cell_bytes"]), ("Mediciones guardadas", len(runs)),
                 ("Bytes por MiB", 1048576), ("Bytes por KiB", 1024),
                 ("Milisegundos por segundo", 1000),
                 ("Estado de la ejecucion", "Finalizada" if metadata.get("finished") else "En curso"),
                 ("Parejas distintas por tamano", metadata.get("pairs_per_size", 1))]
        for row, (label, amount) in enumerate(pairs, 5):
            d.write(row, 1, label, formats["text"])
            d.write(row, 2, amount, formats["date"] if isinstance(amount, datetime) else formats["text"])
        header(d, 23, ["Familia", "Longitud n", "Pareja", "Semilla", "Longitud X", "Longitud Y"])
        for row, case in enumerate(cases, 24):
            d.write_row(row, 1, [case["family"], case["n"], case.get("pair", 1), case["seed"], len(case["x"]), len(case["y"])])
        note_row = 27 + len(cases)
        notes = ["Cada pareja se mide varias veces en procesos nuevos. La escritura del Excel queda fuera del tiempo de CPU.",
                 "CPU por tamano: mediana de los tiempos medianos de sus tres parejas; requiere que todas completen.",
                 "Memoria por tamano: mediana de picos Python y maximo RSS observado entre parejas.",
                 "Las tres parejas diferentes no son lo mismo que repetir una medicion sobre una misma pareja.",
                 "RSS incluye interprete y datos. Un RSS parcial no equivale al pico de una ejecucion completa.",
                 "Pico Python: una invocacion con tracemalloc en otro proceso. No incluye toda la memoria nativa.",
                 "Corte no es tiempo de finalizacion. Los datos pendientes y los cortes no se dibujan como ceros.",
                 "Cada grafico usa un eje X numerico. Las escalas logaritmicas se indican en su titulo.",
                 "Este libro se actualiza tras cada medicion. Para seguir midiendo debe permanecer cerrado en Excel."]
        for offset, text in enumerate(notes):
            d.write(note_row + offset * 2, 1, text, formats["note"])

        # Resumen con formulas y valores calculados de reserva para visores.
        calc = sheets["Calculos"]
        title(calc, "Resumen calculado desde las mediciones", 19)
        calc.set_column("B:B", 15, formats["text"])
        calc.set_column("C:C", 23, formats["text"])
        calc.set_column("D:T", 19, formats["result"])
        header(calc, 5, ["Familia", "Pareja", "n", "Version", "Estado", "LCS", "CPU mediana s",
                        "CPU minima s", "CPU maxima s", "RSS max bytes", "Python bytes", "CPU ms",
                        "Min ms", "Max ms", "RSS MiB", "Python KiB", "CPU hasta corte s", "RSS alcance", "Repeticiones"])
        index = {}
        for number, item in enumerate(summary, 6):
            row = number + 1
            key = (item["case_id"], item["version"])
            index[key] = row
            calc.write_row(number, 1, [item["family"], item["case_id"], item["n"], item["version"]])
            rr = cpu_rows.get(key, [])
            if rr:
                a, b = rr[0], rr[-1]
                f = (f'=IF(COUNTIFS(Mediciones!H{a}:H{b},"ok")=Datos!$C$6,"ok",'
                     f'IF(COUNTIFS(Mediciones!H{a}:H{b},"cpu_limit")=Datos!$C$6,"cpu_limit",'
                     f'IF(COUNTA(Mediciones!H{a}:H{b})<Datos!$C$6,"running","mixed")))')
                calc.write_formula(number, 5, f, formats["result"], item["status"])
                calc.write_formula(number, 6, f'=IF(F{row}="ok",Mediciones!N{a},"")', formats["int"], item["length"] if item["length"] is not None else "")
                for col, function, field in [(7, "MEDIAN", "cpu_median_s"), (8, "MIN", "cpu_min_s"), (9, "MAX", "cpu_max_s")]:
                    calc.write_formula(number, col, f'=IF(F{row}="ok",{function}(Mediciones!I{a}:I{b}),"")', formats["seconds"], item[field] if item[field] is not None else "")
                calc.write_formula(number, 10, f'=IF(COUNT(Mediciones!L{a}:L{b})=0,"",MAX(Mediciones!L{a}:L{b}))', formats["int"], item["rss_max_bytes"] if item["rss_max_bytes"] is not None else "")
                calc.write_formula(number, 17, f'=IF(F{row}="ok","",MEDIAN(Mediciones!I{a}:I{b}))', formats["num"], item["cpu_to_cut_s"] if item["cpu_to_cut_s"] is not None else "")
            else:
                calc.write(number, 5, "pending", formats["result"])
            mem = memory_rows.get(key)
            if mem and item["python_peak_bytes"] is not None:
                calc.write_formula(number, 11, f'=Mediciones!M{mem}', formats["int"], item["python_peak_bytes"])
            for col, source, field in [(12, "H", "cpu_median_s"), (13, "I", "cpu_min_s"), (14, "J", "cpu_max_s")]:
                amount = item[field]
                calc.write_formula(number, col, f'=IF(F{row}="ok",{source}{row}*Datos!$C$20,"")', formats["num"], amount * 1000 if amount is not None else "")
            if item["rss_max_bytes"] is not None:
                calc.write_formula(number, 15, f'=K{row}/Datos!$C$18', formats["mem"], item["rss_max_bytes"] / 1048576)
            if item["python_peak_bytes"] is not None:
                calc.write_formula(number, 16, f'=L{row}/Datos!$C$19', formats["mem"], item["python_peak_bytes"] / 1024)
            scope = "Completo" if item["status"] == "ok" else "Pendiente" if not rr else "Parcial"
            calc.write_formula(number, 18, f'=IF(F{row}="ok","Completo",IF(F{row}="pending","Pendiente","Parcial"))', formats["result"], scope)
            calc.write(number, 19, item["cpu_repetitions"], formats["int"])
        calc.freeze_panes(6, 5)
        item_map = {(s["case_id"], s["version"]): s for s in summary}

        # Segundo bloque: agrupacion por tamano, desde los resultados por pareja.
        grouped = aggregate_sizes(cases, summary)
        group_index = {}
        group_header = 10 + len(summary)
        calc.merge_range(group_header - 2, 1, group_header - 2, 15,
                         "Resumen por tamano y version: tres parejas distintas", formats["section"])
        header(calc, group_header, ["Familia", "n", "Version", "Parejas", "Completas", "Cortes",
                                   "Pendientes", "Estado", "CPU mediana ms", "Min parejas ms",
                                   "Max parejas ms", "RSS max MiB", "Python mediana KiB", "RSS alcance"])
        last = 6 + len(summary)
        for offset, group in enumerate(grouped, group_header + 1):
            row = offset + 1
            key = (group["family"], group["n"], group["version"])
            group_index[key] = row
            items = [r for r in summary if (r["family"], r["n"], r["version"]) == key]
            rr = [index[(r["case_id"], r["version"])] for r in items]
            calc.write_row(offset, 1, [group["family"], group["n"], group["version"], group["expected"]])
            criteria = (f'$B$7:$B${last},"{group["family"]}",$D$7:$D${last},{group["n"]},'
                        f'$E$7:$E${last},"{group["version"]}",$F$7:$F${last}')
            for col, state, field in [(5, "ok", "complete"), (6, "cpu_limit", "cuts")]:
                calc.write_formula(offset, col, f'=COUNTIFS({criteria},"{state}")', formats["int"], group[field])
            calc.write_formula(offset, 7, f'=COUNTIFS({criteria},"pending")+COUNTIFS({criteria},"running")', formats["int"], group["pending"])
            calc.write_formula(offset, 8, f'=IF(F{row}=E{row},"ok",IF(H{row}>0,"pending",IF(G{row}>0,"cpu_limit","error")))', formats["result"], group["status"])
            cells = ",".join(f'M{r}' for r in rr)
            for col, fun, field in [(9, "MEDIAN", "cpu_ms"), (10, "MIN", "cpu_min_ms"), (11, "MAX", "cpu_max_ms")]:
                calc.write_formula(offset, col, f'=IF(I{row}="ok",{fun}({cells}),"")', formats["num"], group[field] if group[field] is not None else "")
            cells = ",".join(f'P{r}' for r in rr)
            calc.write_formula(offset, 12, f'=IF(COUNT({cells})=0,"",MAX({cells}))', formats["mem"], group["rss_mib"] if group["rss_mib"] is not None else "")
            cells = ",".join(f'Q{r}' for r in rr)
            calc.write_formula(offset, 13, f'=IF(COUNT({cells})=E{row},MEDIAN({cells}),"")', formats["mem"], group["python_kib"] if group["python_kib"] is not None else "")
            calc.write_formula(offset, 14, f'=IF(M{row}="","Pendiente",IF(I{row}="ok","Completo","Parcial"))', formats["result"], group["scope"])
        group_map = {(g["family"], g["n"], g["version"]): g for g in grouped}

        for family, name in [("small", "Pequenas"), ("random", "Aleatorias"), ("identical", "Identicas")]:
            selected = sorted({c["n"] for c in cases if c["family"] == family})
            s = sheets[name]
            text = {"small": "Comparacion de A, B y C con cadenas pequenas",
                    "random": "Experimentos con cadenas aleatorias",
                    "identical": "Experimentos con cadenas identicas"}[family]
            title(s, text)
            s.set_tab_color(COLORS["A" if family == "small" else "B" if family == "random" else "C"])
            s.set_column("B:B", 11, formats["int"])
            s.set_column("C:C", 20, formats["result"])
            s.set_column("D:F", 19, formats["result"])
            s.set_column("G:G", 22, formats["result"])
            s.set_column("H:H", 3)
            s.set_column("I:R", 8)
            total = max((g["expected"] for g in grouped if g["family"] == family), default=0)
            s.merge_range(4, 1, 4, 6, f"Completas A/B/C indica cuantas parejas terminaron de {total}. A recursiva, B Hirschberg, C tabular.", formats["note"])
            start_rows = [9, 32, 55]
            for sec, row0 in enumerate(start_rows):
                section(s, row0 - 3, ["CPU: mediana entre parejas en milisegundos", "Memoria Python: mediana de picos en KiB", "Memoria residente: maximo observado en MiB"][sec])
                hdr = (["Longitud n", "Completas A/B/C", "A recursiva ms", "B Hirschberg ms", "C tabular ms", "Estado de A"] if sec == 0 else
                       ["Longitud n", "A recursiva " + ("KiB" if sec == 1 else "MiB"), "B Hirschberg " + ("KiB" if sec == 1 else "MiB"), "C tabular " + ("KiB" if sec == 1 else "MiB")] + ([] if sec == 1 else ["Alcance de A"]))
                header(s, row0 - 1, hdr)
                for off, size in enumerate(selected):
                    row = row0 + off
                    s.write(row, 1, size, formats["int"])
                    if sec == 0:
                        ra, rb, rc = [group_index[(family, size, v)] for v in NAMES]
                        counts = "/".join(str(group_map[(family, size, v)]["complete"]) for v in NAMES)
                        s.write_formula(row, 2, f'=Calculos!F{ra}&"/"&Calculos!F{rb}&"/"&Calculos!F{rc}', formats["result"], counts)
                    for j, v in enumerate(NAMES):
                        item = group_map[(family, size, v)]
                        cr = group_index[(family, size, v)]
                        status = item["status"]
                        if sec == 0:
                            cache = item["cpu_ms"] if item["cpu_ms"] is not None else "Pendiente" if status == "pending" else "Corte"
                            expression = f'=IF(Calculos!I{cr}="ok",Calculos!J{cr},IF(Calculos!I{cr}="pending","Pendiente","Corte"))'
                            col = 3 + j
                        elif sec == 1:
                            cache = item["python_kib"] if item["python_kib"] is not None else "Sin resultado"
                            expression = f'=IF(Calculos!N{cr}="","Sin resultado",Calculos!N{cr})'
                            col = 2 + j
                        else:
                            cache = item["rss_mib"] if item["rss_mib"] is not None else "Pendiente"
                            expression = f'=IF(Calculos!M{cr}="","Pendiente",Calculos!M{cr})'
                            col = 2 + j
                        s.write_formula(row, col, expression, formats["num" if sec == 0 else "mem"], cache)
                    a = group_map[(family, size, "A")]
                    cr = group_index[(family, size, "A")]
                    if sec == 0:
                        label = "Completado" if a["status"] == "ok" else "Pendiente" if a["status"] == "pending" else "Interrumpido"
                        s.write_formula(row, 6, f'=IF(Calculos!I{cr}="ok","Completado",IF(Calculos!I{cr}="pending","Pendiente","Interrumpido"))', formats["result"], label)
                    elif sec == 2:
                        s.write_formula(row, 5, f'=Calculos!O{cr}', formats["result"], a["scope"])
                if selected:
                    s.conditional_format(row0, 3, row0 + len(selected) - 1, 6, {"type": "text", "criteria": "containing", "value": "Corte", "format": formats["warning"]})
                chart = book.add_chart({"type": "scatter", "subtype": "straight_with_markers"})
                versions = ["B", "C"] if family == "random" else list(NAMES)
                series_count = 0
                for v in versions:
                    field = ["cpu_ms", "python_kib", "rss_mib"][sec]
                    valid = [off for off, size in enumerate(selected)
                             if group_map[(family, size, v)]["status"] == "ok"
                             and group_map[(family, size, v)][field] is not None]
                    if not valid:
                        continue
                    helper_col = 20 + 2 * list(NAMES).index(v) + sec * 7
                    for k, off in enumerate(valid):
                        size = selected[off]
                        row = row0 + off
                        item = group_map[(family, size, v)]
                        src_col = 3 + list(NAMES).index(v) if sec == 0 else 2 + list(NAMES).index(v)
                        from xlsxwriter.utility import xl_rowcol_to_cell
                        s.write_formula(k + 1, helper_col, f'={xl_rowcol_to_cell(row, 1)}', formats["int"], size)
                        s.write_formula(k + 1, helper_col + 1, f'={xl_rowcol_to_cell(row, src_col)}', formats["num"], item[field])
                    chart.add_series({"name": f"{v} {NAMES[v]}", "categories": [name, 1, helper_col, len(valid), helper_col],
                                      "values": [name, 1, helper_col + 1, len(valid), helper_col + 1],
                                      "line": {"color": COLORS[v], "width": 1.8},
                                      "marker": {"type": "circle", "size": 4, "border": {"color": COLORS[v]}, "fill": {"color": COLORS[v]}}})
                    series_count += 1
                logarithmic = sec == 1 or sec == 0 and family != "random"
                if series_count:
                    chart.set_title({"name": ["Tiempo de CPU", "Memoria adicional", "Memoria residente"][sec] + (" en escala logaritmica" if logarithmic else ""), "name_font": {"name": FONT, "size": 11}})
                    chart.set_x_axis({"name": "Longitud de cada cadena", "min": 0, "num_format": "0", "num_font": {"name": FONT, "size": 9}, "name_font": {"name": FONT, "size": 10}, "major_gridlines": {"visible": False}})
                    axis = {"name": ["CPU ms", "Pico Python KiB", "Pico RSS MiB"][sec], "num_format": "0" if sec == 2 else "[>=1]0;0.000", "num_font": {"name": FONT, "size": 9}, "name_font": {"name": FONT, "size": 10}, "major_gridlines": {"visible": True, "line": {"color": "#E6E6E6"}}}
                    axis.update({"log_base": 10} if logarithmic else {"min": 0})
                    chart.set_y_axis(axis)
                    chart.set_legend({"position": "top", "font": {"name": FONT, "size": 9}})
                    chart.set_size({"width": 580, "height": 295})
                    chart.show_blanks_as("gap")
                    chart.show_hidden_data()
                    s.insert_chart(row0 - 3, 8, chart)
            s.set_column(20, 45, 12, None, {"hidden": True, "level": 1})
            s.merge_range(18, 1, 18, 6, f"CPU: mediana de las parejas, cada una medida en {metadata['repeats_cpu']} procesos. Corte no es un tiempo final.", formats["note"])
            s.merge_range(41, 1, 41, 6, "Python: mediana de los picos de las parejas. El detalle de cada pareja esta en Calculos.", formats["note"])
            s.merge_range(64, 1, 64, 6, "RSS: maximo observado entre parejas y repeticiones. Parcial indica ejecuciones interrumpidas.", formats["note"])
            s.print_area(0, 1, 75, 17)
