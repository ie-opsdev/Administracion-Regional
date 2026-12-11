#!/usr/bin/env python3
"""Convierte el Excel de asistencia (hojas 'Ministerio 2026', 'Ministerio 2027', ...) a data.json.

Uso:  python excel_a_json.py asistencia_ministerio_2026-2030.xlsx data.json
"""
import json, re, sys, warnings
import openpyxl
warnings.filterwarnings("ignore")

MESES = ["ENE","FEB","MAR","ABR","MAY","JUN","JUL","AGO","SEPT","OCT","NOV","DIC"]
src = sys.argv[1] if len(sys.argv) > 1 else "asistencia.xlsx"
dst = sys.argv[2] if len(sys.argv) > 2 else "data.json"

wb = openpyxl.load_workbook(src, data_only=True)
anios = {}
for ws in wb.worksheets:
    m = re.fullmatch(r"Ministerio (\d{4})", ws.title.strip())
    if not m:
        continue
    personas = []
    for row in ws.iter_rows(min_row=2, max_col=15, values_only=True):
        nombre = (row[0] or "").strip() if isinstance(row[0], str) else row[0]
        if not nombre or str(nombre).strip().upper() == "TOTALES":
            break
        meses = [str(v).strip().lower() if v is not None else "" for v in row[3:15]]
        meses = [v if v in ("a", "j", "n") else "" for v in meses]
        a, j, n = meses.count("a"), meses.count("j"), meses.count("n")
        total = a + j + n
        personas.append({
            "nombre": str(nombre).strip(),
            "cargo": str(row[1] or "").strip(),
            "accion": str(row[2] or "").strip(),
            "meses": meses,
            "a": a, "j": j, "n": n,
            "pct": (a / total) if total else 0.0,
        })
    anios[m.group(1)] = {"ministerio": personas}

if not anios:
    sys.exit("No encontré hojas con nombre 'Ministerio AAAA'.")

def persona_json(p):
    return "        " + json.dumps(p, ensure_ascii=False)

partes = []
for anio in sorted(anios):
    filas = ",\n".join(persona_json(p) for p in anios[anio]["ministerio"])
    partes.append(f'    "{anio}": {{\n      "ministerio": [\n{filas}\n      ]\n    }}')
salida = (
    "{\n"
    f'  "meses_disponibles": {json.dumps(MESES)},\n'
    '  "anios": {\n' + ",\n".join(partes) + "\n  }\n}\n"
)
json.loads(salida)  # valida
open(dst, "w", encoding="utf-8").write(salida)
print(f"OK: {dst} -> años {', '.join(sorted(anios))}")
