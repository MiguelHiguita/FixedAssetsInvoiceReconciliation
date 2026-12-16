#!/usr/bin/env python3
"""Extracción de descripciones de facturas (conciliación facturas activos fijos).

Uso:
  python extraer_descripciones.py preparar --md documentos_procesados.md --xlsx documentos_procesados.xlsx --out trabajo/
      -> trabajo/textos_unicos.json  (un registro por texto único: id, filas, texto)
      -> trabajo/textos_unicos.txt   (vista para revisión)
      -> trabajo/decisiones_plantilla.json

  python extraer_descripciones.py aplicar --md ... --xlsx ... --decisiones decisiones.json --out salida/
      -> salida/documentos_procesados.md / .xlsx con la columna "Descripción Extraída"

Formato de decisiones.json (clave = id del texto único):
  {"a1b2c3d4e5": {"items": [["fragmento 1", "fragmento 2"], ["otro ítem"]]},
   "f6g7h8i9j0": {"estado": "ILEGIBLE"}}
  - Cada ítem es una lista de fragmentos copiados literalmente del texto; se unen con un espacio.
  - Varios ítems se separan con salto de línea (<br> en el .md, \\n en el .xlsx).
  - Estados válidos: NO_ENCONTRADA, MULTIPLES, ILEGIBLE, REVISION_MANUAL.
"""
import argparse
import hashlib
import html
import json
import os
import re
import sys

COL_TEXTO = "Texto Extraído"
COL_DESC = "Descripción Extraída"
COLS_DESC_PREVIAS = {COL_DESC, "[Descripción Extraída]", "Descripcion Extraida"}
COL_LLAVE = "Nº documento"
ESTADOS = {
    "NO_ENCONTRADA": "[DESCRIPCIÓN NO ENCONTRADA]",
    "MULTIPLES": "[MÚLTIPLES DESCRIPCIONES ENCONTRADAS]",
    "ILEGIBLE": "[DESCRIPCIÓN ILEGIBLE O INCOMPLETA]",
    "REVISION_MANUAL": "[REVISIÓN MANUAL REQUERIDA]",
}
PIPE = re.compile(r"(?<!\\)\|")
IMPORTE = re.compile(r"\$|\d{1,3}(?:[.,]\d{3})+(?:[.,]\d{1,2})?\b")

def normalizar(t):
    """Colapsa espacios/saltos de línea para comparar fragmentos."""
    return re.sub(r"\s+", " ", t or "").strip()

def id_texto(t):
    return hashlib.sha1(normalizar(t).encode("utf-8")).hexdigest()[:10]

def celda_md_a_texto(c):
    return html.unescape(c.strip().replace("<br>", "\n").replace("\\|", "|"))

def texto_a_celda_md(t):
    return html.escape(t, quote=False).replace("|", "\\|").replace("\r", "").replace("\n", "<br>")

def leer_md(ruta):
    with open(ruta, encoding="utf-8") as f:
        lineas = f.read().split("\n")
    idx = [i for i, l in enumerate(lineas) if l.startswith("|")]
    if len(idx) < 2:
        sys.exit("ERROR: no se encontró la tabla en el .md")
    celdas = lambda l: PIPE.split(l.rstrip())[1:-1]
    enc = [c.strip() for c in celdas(lineas[idx[0]])]
    if COL_TEXTO not in enc:
        sys.exit(f"ERROR: el .md no tiene la columna '{COL_TEXTO}'")
    sueltas = [i + 1 for i in range(idx[0], idx[-1]) if lineas[i].strip() and not lineas[i].startswith("|")]
    if sueltas:
        sys.exit(f"ERROR: la tabla del .md tiene líneas partidas (líneas {sueltas[:10]}); revise el generador")
    filas = []
    for i in idx[2:]:
        c = celdas(lineas[i])
        if len(c) != len(enc):
            sys.exit(f"ERROR: la línea {i + 1} del .md tiene {len(c)} celdas y el encabezado {len(enc)}")
        filas.append(c)
    m = re.search(r"\*\*Filas:\*\*\s*(\d+)", "\n".join(lineas[:idx[0]]))
    if m and int(m.group(1)) != len(filas):
        print(f"AVISO: el encabezado del .md indica {m.group(1)} filas pero la tabla tiene {len(filas)}")
    return lineas, idx, enc, filas

def textos_md(enc, filas):
    it = enc.index(COL_TEXTO)
    return [celda_md_a_texto(f[it]) for f in filas]

def abrir_xlsx(ruta):
    import openpyxl
    wb = openpyxl.load_workbook(ruta)
    ws = wb.worksheets[0]
    enc = [c.value for c in ws[1]]
    return wb, ws, enc

def validar_correspondencia(md_enc, md_filas, ws, x_enc):
    """El .md y el .xlsx deben tener las mismas filas en el mismo orden."""
    n = ws.max_row - 1
    while n > 0 and all(c.value in (None, "") for c in ws[n + 1]):
        n -= 1
    if n != len(md_filas):
        sys.exit(f"ERROR: el .xlsx tiene {n} filas y el .md {len(md_filas)}")
    if COL_LLAVE in md_enc and COL_LLAVE in x_enc:
        im, ix = md_enc.index(COL_LLAVE), x_enc.index(COL_LLAVE)
        for r in range(n):
            a = celda_md_a_texto(md_filas[r][im])
            b = ws.cell(r + 2, ix + 1).value
            b = "" if b is None else str(b)
            if a != b:
                sys.exit(f"ERROR: fila {r + 1}: '{COL_LLAVE}' no coincide (.md={a!r} / .xlsx={b!r})")
    return n

def cmd_preparar(a):
    _, _, enc, filas = leer_md(a.md)
    textos = textos_md(enc, filas)
    if a.xlsx:
        _, ws, x_enc = abrir_xlsx(a.xlsx)
        validar_correspondencia(enc, filas, ws, x_enc)
        ix = x_enc.index(COL_TEXTO)
        dif = [r + 1 for r in range(len(filas))
               if normalizar(textos[r]) != normalizar(str(ws.cell(r + 2, ix + 1).value or ""))]
        if dif:
            print(f"AVISO: el texto difiere entre .md y .xlsx en las filas {dif[:20]}")
    unicos = {}
    for r, t in enumerate(textos):
        if not t.strip():
            continue
        k = id_texto(t)
        unicos.setdefault(k, {"id": k, "filas": [], "texto": t})["filas"].append(r + 1)
    os.makedirs(a.out, exist_ok=True)
    lst = list(unicos.values())
    with open(os.path.join(a.out, "textos_unicos.json"), "w", encoding="utf-8") as f:
        json.dump(lst, f, ensure_ascii=False, indent=1)
    with open(os.path.join(a.out, "textos_unicos.txt"), "w", encoding="utf-8") as f:
        for u in lst:
            f.write(f"\n######## {u['id']}  filas {u['filas']}\n{u['texto']}\n")
    with open(os.path.join(a.out, "decisiones_plantilla.json"), "w", encoding="utf-8") as f:
        json.dump({u["id"]: {"items": []} for u in lst}, f, ensure_ascii=False, indent=1)
    vacios = sum(1 for t in textos if not t.strip())
    print(f"Filas: {len(textos)} | con texto: {len(textos) - vacios} | vacías: {vacios} | textos únicos: {len(lst)}")

# ----------------------------------------------------------------- aplicar
def construir(dec, texto, tid):
    """Devuelve (valor, errores, avisos)."""
    if "estado" in dec:
        e = dec["estado"]
        if e not in ESTADOS:
            return None, [f"{tid}: estado inválido {e!r}"], []
        return ESTADOS[e], [], []
    items = dec.get("items") or []
    if not items:
        return None, [f"{tid}: sin ítems ni estado"], []
    base = normalizar(texto)
    errores, avisos, lineas = [], [], []
    for item in items:
        frs = [normalizar(x) for x in (item if isinstance(item, list) else [item]) if normalizar(x)]
        for fr in frs:
            if fr not in base:
                errores.append(f"{tid}: fragmento no literal: {fr!r}")
            if IMPORTE.search(fr):
                avisos.append(f"{tid}: el fragmento parece contener un importe: {fr!r}")
        lineas.append(" ".join(frs))
    return "\n".join(lineas), errores, avisos

def cmd_aplicar(a):
    lineas, idx, enc, filas = leer_md(a.md)
    textos = textos_md(enc, filas)
    with open(a.decisiones, encoding="utf-8") as f:
        decisiones = json.load(f)

    valores, errores, avisos = [], [], []
    for r, t in enumerate(textos):
        if not t.strip():
            valores.append(ESTADOS["NO_ENCONTRADA"])
            continue
        tid = id_texto(t)
        if tid not in decisiones:
            errores.append(f"fila {r + 1}: el texto {tid} no tiene decisión")
            valores.append(None)
            continue
        v, e, w = construir(decisiones[tid], t, tid)
        errores += e
        avisos += [x for x in w if x not in avisos]
        valores.append(v)
    errores = list(dict.fromkeys(errores))
    for w in avisos:
        print("AVISO:", w)
    if errores:
        for e in errores:
            print("ERROR:", e)
        sys.exit("No se escribió nada: corrija las decisiones.")

    os.makedirs(a.out, exist_ok=True)

    # ---- .md: quita la columna previa (si existe) y agrega la nueva al final
    quitar = [i for i, h in enumerate(enc) if h in COLS_DESC_PREVIAS]
    nuevas = list(lineas)
    for n, li in enumerate(idx):
        c = PIPE.split(lineas[li].rstrip())[1:-1]
        c = [x for i, x in enumerate(c) if i not in quitar]
        if n == 0:
            extra = f" {COL_DESC} "
        elif n == 1:
            extra = " " + "-" * len(COL_DESC) + " "
        else:
            extra = " " + texto_a_celda_md(valores[n - 2]) + " "
        nuevas[li] = "|" + "|".join(c + [extra]) + "|"
    ruta_md = os.path.join(a.out, os.path.basename(a.md))
    with open(ruta_md, "w", encoding="utf-8") as f:
        f.write("\n".join(nuevas))

    # ---- .xlsx
    if a.xlsx:
        import copy
        from openpyxl.styles import Alignment
        from openpyxl.worksheet.table import TableColumn
        from openpyxl.utils import get_column_letter
        wb, ws, x_enc = abrir_xlsx(a.xlsx)
        n = validar_correspondencia(enc, filas, ws, x_enc)
        if COL_DESC in x_enc:
            col = x_enc.index(COL_DESC) + 1
        else:
            col = len(x_enc) + 1
            ref = ws.cell(1, x_enc.index(COL_TEXTO) + 1)
            h = ws.cell(1, col, COL_DESC)
            h.font, h.fill, h.border, h.alignment = (copy.copy(ref.font), copy.copy(ref.fill),
                                                     copy.copy(ref.border), copy.copy(ref.alignment))
            ws.column_dimensions[get_column_letter(col)].width = 60
        letra = get_column_letter(col)
        ref_txt = x_enc.index(COL_TEXTO) + 1
        for r in range(n):
            c = ws.cell(r + 2, col, valores[r])
            src = ws.cell(r + 2, ref_txt)
            c.font, c.border = copy.copy(src.font), copy.copy(src.border)
            c.alignment = Alignment(wrap_text=True, vertical="top")
        for t in ws.tables.values():
            ini, fin = t.ref.split(":")
            m = re.match(r"([A-Z]+)(\d+)", fin)
            if m and col > ws[m.group(1) + "1"].column:
                t.ref = f"{ini}:{letra}{m.group(2)}"
                if t.autoFilter is not None:
                    t.autoFilter.ref = t.ref
                t.tableColumns.append(TableColumn(id=len(t.tableColumns) + 1, name=COL_DESC))
        ruta_x = os.path.join(a.out, os.path.basename(a.xlsx))
        wb.save(ruta_x)

    # ---- resumen
    cuenta = {}
    for v in valores:
        k = v if v in ESTADOS.values() else "Descripción identificada"
        cuenta[k] = cuenta.get(k, 0) + 1
    print(json.dumps({"filas": len(valores), "resumen": cuenta}, ensure_ascii=False, indent=1))

def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    s = p.add_subparsers(dest="cmd", required=True)
    pp = s.add_parser("preparar")
    pp.add_argument("--md", required=True)
    pp.add_argument("--xlsx")
    pp.add_argument("--out", required=True)
    pa = s.add_parser("aplicar")
    pa.add_argument("--md", required=True)
    pa.add_argument("--xlsx")
    pa.add_argument("--decisiones", required=True)
    pa.add_argument("--out", required=True)
    a = p.parse_args()
    {"preparar": cmd_preparar, "aplicar": cmd_aplicar}[a.cmd](a)

if __name__ == "__main__":
    main()