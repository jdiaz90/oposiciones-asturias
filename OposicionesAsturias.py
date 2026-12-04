#!/usr/bin/env python3
"""
OposicionesAsturias
Vigila el BOE (API de Datos Abiertos) y lista las convocatorias de la sección
"B. Oposiciones y concursos" que mencionan Asturias.

Ejemplos:
    python OposicionesAsturias.py                  # últimos 15 días, pregunta si exportar
    python OposicionesAsturias.py -d 30 -f xlsx    # últimos 30 días, exporta a Excel
    python OposicionesAsturias.py -f csv json -o ~/Documentos
"""
from __future__ import annotations

import argparse
import csv
import json
import logging
import re
import sys
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor
from dataclasses import asdict, dataclass, fields
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Iterator

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

log = logging.getLogger("oposiciones")

API_SUMARIO = "https://www.boe.es/datosabiertos/api/boe/sumario/{fecha}"
SECCION_OBJETIVO = "B. Oposiciones y concursos"
PALABRA_CLAVE = "Asturias"
MAX_WORKERS = 8
TIMEOUT = 15


# -----------------------------------------------------------------------------
# MODELO
# -----------------------------------------------------------------------------
@dataclass(frozen=True)
class Convocatoria:
    fecha: str
    ayuntamiento: str
    titulo: str
    nota_turno: str
    enlace: str


# -----------------------------------------------------------------------------
# RED
# -----------------------------------------------------------------------------
def crear_sesion() -> requests.Session:
    """Sesión HTTP reutilizable con reintentos automáticos."""
    sesion = requests.Session()
    retry = Retry(
        total=3,
        backoff_factor=0.5,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=("GET",),
    )
    sesion.mount("https://", HTTPAdapter(max_retries=retry, pool_maxsize=MAX_WORKERS))
    sesion.headers.update({"Accept": "application/json", "User-Agent": "OposicionesAsturias/2.0"})
    return sesion


def obtener_sumario(sesion: requests.Session, dia: date) -> dict[str, Any] | None:
    """Descarga el sumario del BOE de un día. Devuelve None si no hay BOE ese día."""
    url = API_SUMARIO.format(fecha=dia.strftime("%Y%m%d"))
    try:
        resp = sesion.get(url, timeout=TIMEOUT)
    except requests.RequestException as e:
        log.warning("Error de conexión el %s: %s", dia, e)
        return None
    if resp.status_code == 200:
        return resp.json()
    if resp.status_code != 404:  # 404 = ese día no hay BOE (normal)
        log.warning("BOE %s: código %s", dia, resp.status_code)
    return None


def obtener_nota_turno(sesion: requests.Session, url_xml: str) -> str:
    """Lee el XML de la disposición y devuelve la nota de turno libre / promoción interna."""
    if not url_xml:
        return ""
    try:
        resp = sesion.get(url_xml, timeout=TIMEOUT, headers={"Accept": "application/xml"})
        resp.raise_for_status()
        root = ET.fromstring(resp.content)
    except (requests.RequestException, ET.ParseError) as e:
        log.warning("No se pudo leer el detalle %s: %s", url_xml, e)
        return ""

    for nota in root.findall(".//notas/nota"):
        texto = "".join(nota.itertext()).strip()
        if any(k in texto.lower() for k in ("turno libre", "promoción interna")):
            return texto
    return ""


# -----------------------------------------------------------------------------
# PROCESAMIENTO
# -----------------------------------------------------------------------------
def _como_lista(valor: Any) -> list[dict]:
    """La API devuelve dict si hay un elemento y list si hay varios: normalizamos."""
    if isinstance(valor, dict):
        return [valor]
    if isinstance(valor, list):
        return [v for v in valor if isinstance(v, dict)]
    return []


def extraer_ayuntamiento(titulo: str) -> str:
    """Extrae el nombre del Ayuntamiento del título; si no aparece, devuelve el título."""
    m = re.search(r"(Ayuntamiento[^()]+)", titulo)
    return m.group(1).strip() if m else titulo


def iterar_items(data: dict[str, Any]) -> Iterator[dict]:
    """Recorre diario > sección > departamento > epígrafe > item de la sección objetivo."""
    sumario = data.get("data", {}).get("sumario", {})
    for diario in _como_lista(sumario.get("diario")):
        for seccion in _como_lista(diario.get("seccion")):
            if SECCION_OBJETIVO.lower() not in seccion.get("nombre", "").lower():
                continue
            for dpto in _como_lista(seccion.get("departamento")):
                for epigrafe in _como_lista(dpto.get("epigrafe")):
                    yield from _como_lista(epigrafe.get("item"))


def filtrar_asturias(data: dict[str, Any]) -> list[tuple[str, str, str, str]]:
    """Devuelve (fecha, titulo, url_html, url_xml) de los items que mencionan Asturias."""
    fecha_raw = data.get("data", {}).get("sumario", {}).get("metadatos", {}).get("fecha_publicacion", "")
    if not fecha_raw:
        return []
    fecha = datetime.strptime(fecha_raw, "%Y%m%d").strftime("%d/%m/%Y")

    return [
        (fecha, item["titulo"], item.get("url_html", ""), item.get("url_xml", ""))
        for item in iterar_items(data)
        if PALABRA_CLAVE.lower() in item.get("titulo", "").lower()
    ]


def buscar_convocatorias(dias: int) -> list[Convocatoria]:
    """Consulta en paralelo los últimos `dias` días y devuelve las convocatorias ordenadas."""
    hoy = date.today()
    # El BOE no se publica los domingos: nos ahorramos esas peticiones.
    fechas = [d for i in range(dias + 1) if (d := hoy - timedelta(days=i)).weekday() != 6]
    log.info("Consultando %d sumarios del BOE (últimos %d días)...", len(fechas), dias)

    with crear_sesion() as sesion, ThreadPoolExecutor(MAX_WORKERS) as pool:
        sumarios = [s for s in pool.map(lambda d: obtener_sumario(sesion, d), fechas) if s]
        candidatos = [c for s in sumarios for c in filtrar_asturias(s)]
        log.info("%d anuncios de Asturias; leyendo detalle de turnos...", len(candidatos))
        notas = list(pool.map(lambda c: obtener_nota_turno(sesion, c[3]), candidatos))

    resultados = [
        Convocatoria(fecha, extraer_ayuntamiento(titulo), titulo, nota, enlace)
        for (fecha, titulo, enlace, _), nota in zip(candidatos, notas)
    ]
    resultados.sort(key=lambda r: datetime.strptime(r.fecha, "%d/%m/%Y"), reverse=True)
    return resultados


# -----------------------------------------------------------------------------
# SALIDA
# -----------------------------------------------------------------------------
def mostrar_tabla(resultados: list[Convocatoria], dias: int) -> None:
    if not resultados:
        print(f"\nNo se han publicado convocatorias en los últimos {dias} días.")
        return

    def cortar(texto: str, n: int) -> str:
        return texto if len(texto) <= n else texto[: n - 3] + "..."

    print(f"\n{'Fecha':<11} | {'Ayuntamiento':<40} | {'Nota turno':<50} | Enlace")
    print("-" * 150)
    for r in resultados:
        print(f"{r.fecha:<11} | {cortar(r.ayuntamiento, 40):<40} | {cortar(r.nota_turno, 50):<50} | {r.enlace}")
    print(f"\nTotal: {len(resultados)} convocatorias encontradas.")


def carpeta_por_defecto() -> Path:
    """Escritorio del usuario (Desktop/Escritorio) o, si no existe, su carpeta personal."""
    home = Path.home()
    for nombre in ("Desktop", "Escritorio"):
        if (home / nombre).is_dir():
            return home / nombre
    return home


def exportar_excel(resultados: list[Convocatoria], ruta: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Convocatorias Asturias"

    encabezados = ["Fecha", "Ayuntamiento", "Título completo", "Nota turno", "Enlace"]
    ws.append(encabezados)
    for r in resultados:
        ws.append([r.fecha, r.ayuntamiento, r.titulo, r.nota_turno, "Abrir BOE"])
        celda = ws.cell(row=ws.max_row, column=5)
        celda.hyperlink = r.enlace
        celda.font = Font(color="0000FF", underline="single")

    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", start_color="4F81BD")
        c.alignment = Alignment(horizontal="center")

    # Tabla nativa de Excel: filtros, filas cebra y ordenación automáticos.
    if resultados:
        tabla = Table(displayName="Convocatorias", ref=f"A1:E{ws.max_row}")
        tabla.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
        ws.add_table(tabla)
    ws.freeze_panes = "A2"

    for idx, col in enumerate(ws.columns, 1):
        ancho = max((len(str(c.value)) for c in col if c.value), default=8)
        ws.column_dimensions[get_column_letter(idx)].width = min(ancho + 2, 100)

    wb.save(ruta)


def exportar_csv(resultados: list[Convocatoria], ruta: Path) -> None:
    with ruta.open("w", newline="", encoding="utf-8-sig") as f:  # utf-8-sig: Excel lo abre bien
        w = csv.DictWriter(f, fieldnames=[x.name for x in fields(Convocatoria)], delimiter=";")
        w.writeheader()
        w.writerows(asdict(r) for r in resultados)


def exportar_json(resultados: list[Convocatoria], ruta: Path) -> None:
    ruta.write_text(json.dumps([asdict(r) for r in resultados], ensure_ascii=False, indent=2), encoding="utf-8")


EXPORTADORES = {"xlsx": exportar_excel, "csv": exportar_csv, "json": exportar_json}


def exportar(resultados: list[Convocatoria], formatos: list[str], carpeta: Path) -> None:
    carpeta.mkdir(parents=True, exist_ok=True)
    sello = datetime.now().strftime("%Y%m%d")
    for formato in formatos:
        ruta = carpeta / f"oposiciones_asturias_{sello}.{formato}"
        EXPORTADORES[formato](resultados, ruta)
        print(f"Archivo guardado: {ruta}")


# -----------------------------------------------------------------------------
# CLI
# -----------------------------------------------------------------------------
def parsear_args(argv: list[str] | None = None) -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Convocatorias de Asturias en el BOE.")
    p.add_argument("-d", "--dias", type=int, default=15, help="días hacia atrás a consultar (def. 15)")
    p.add_argument("-f", "--formato", nargs="+", choices=EXPORTADORES, help="exportar sin preguntar")
    p.add_argument("-o", "--salida", type=Path, default=None, help="carpeta de salida (def. Escritorio)")
    p.add_argument("-v", "--verbose", action="store_true", help="mostrar detalle del proceso")
    return p.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parsear_args(argv)
    logging.basicConfig(level=logging.INFO if args.verbose else logging.WARNING, format="%(levelname)s: %(message)s")

    resultados = buscar_convocatorias(args.dias)
    mostrar_tabla(resultados, args.dias)
    if not resultados:
        return 0

    formatos = args.formato
    if formatos is None and sys.stdin.isatty():
        if input("\n¿Exportar a Excel? (s/n): ").strip().lower() in ("s", "si", "sí", "y"):
            formatos = ["xlsx"]
    if formatos:
        exportar(resultados, formatos, args.salida or carpeta_por_defecto())
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        sys.exit(130)
