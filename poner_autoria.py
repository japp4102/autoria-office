"""Pone el autor en los metadatos de documentos Word, Excel, PowerPoint y PDF.

Autor: John Alejandro Pérez Pérez

Solo cambia documentos cuyo autor esté vacío o sea el que dejan por defecto las
librerías que los generan (python-docx, openpyxl, python-pptx, ReportLab...).
Los documentos de otras personas no se tocan.

Antes de modificar un archivo lo copia a la carpeta de respaldo y, al terminar,
le devuelve su fecha de modificación original.

Uso:
    python poner_autoria.py --autor "Ana Ruiz" --simular carpeta
    python poner_autoria.py --autor "Ana Ruiz" carpeta --excluir borradores --generico "usuario1"
    python poner_autoria.py --autor "Ana Ruiz" informe.docx cierre.pdf
"""
import argparse
import csv
import os
import re
import shutil
import sys
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape, unescape

OFFICE = {".docx", ".docm", ".xlsx", ".xlsm", ".pptx", ".pptm"}
OMITIR = {".venv", "venv", "node_modules", ".git", "__pycache__", ".next"}
PREFIJO_RESPALDO = "respaldo-metadatos-"
MARCA_RESPALDO = ".respaldo-de-metadatos"      # identifica un respaldo aunque se llame distinto
GENERICOS = {
    "", "python-docx", "openpyxl", "python-pptx", "un-named", "unnamed", "anonymous",
    "(anonymous)", "unknown", "reportlab",
}
RESPALDO_DEF = Path(f"{PREFIJO_RESPALDO}{datetime.now():%Y-%m-%d-%H%M%S}")


# ------------------------------------------------------------------ Office
def _core_xml(ruta):
    with zipfile.ZipFile(ruta) as z:
        if "docProps/core.xml" not in z.namelist():
            raise ValueError("el archivo no trae docProps/core.xml y no se puede poner el autor")
        return z.read("docProps/core.xml").decode("utf-8")


def _campo(xml, tag):
    m = re.search(rf"<{tag}(?:\s[^>]*)?/>|<{tag}(?:\s[^>]*)?>(.*?)</{tag}>", xml, re.S)
    if not m:
        return None
    return unescape((m.group(1) or "").strip())


NS = {"dc": "http://purl.org/dc/elements/1.1/",
      "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"}


def _poner_campo(xml, tag, valor):
    # Conserva los atributos de la etiqueta original: openpyxl declara xmlns:dc dentro
    # del propio <dc:creator>, y si se pierde el XML queda mal formado.
    patron = rf"<{tag}((?:\s[^>]*?)?)\s*(/>|>.*?</{tag}>)"
    m = re.search(patron, xml, re.S)
    if m:
        nuevo = f"<{tag}{m.group(1)}>{escape(valor)}</{tag}>"
        return xml[:m.start()] + nuevo + xml[m.end():]
    prefijo = tag.split(":")[0]
    nuevo = f'<{tag} xmlns:{prefijo}="{NS[prefijo]}">{escape(valor)}</{tag}>'
    return xml.replace("</cp:coreProperties>", nuevo + "</cp:coreProperties>")


def _validar_xml(texto):
    ET.fromstring(texto.encode("utf-8"))


def autor_office(ruta):
    return _campo(_core_xml(ruta), "dc:creator") or ""


def escribir_office(ruta, autor, genericos=GENERICOS):
    xml = _core_xml(ruta)
    if "</cp:coreProperties>" not in xml:
        raise ValueError("core.xml con formato no esperado")
    xml = _poner_campo(xml, "dc:creator", autor)
    # Si otra persona lo editó después, su nombre se conserva.
    if (_campo(xml, "cp:lastModifiedBy") or "").lower() in genericos:
        xml = _poner_campo(xml, "cp:lastModifiedBy", autor)
    guardar_core(ruta, xml)


def guardar_core(ruta, xml):
    """Reemplaza docProps/core.xml dentro del archivo; no escribe nada si el XML no es válido."""
    _validar_xml(xml)
    fd, tmp = tempfile.mkstemp(suffix=ruta.suffix, dir=ruta.parent)
    os.close(fd)
    try:
        with zipfile.ZipFile(ruta) as zin, zipfile.ZipFile(tmp, "w") as zout:
            for info in zin.infolist():
                datos = zin.read(info.filename)
                if info.filename == "docProps/core.xml":
                    datos = xml.encode("utf-8")
                zout.writestr(info, datos, compress_type=info.compress_type)
        with zipfile.ZipFile(tmp) as zprueba:
            if zprueba.testzip() is not None:
                raise ValueError("el zip resultante está dañado")
            _validar_xml(zprueba.read("docProps/core.xml").decode("utf-8"))
        os.replace(tmp, ruta)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


# ------------------------------------------------------------------ PDF
def autor_pdf(ruta):
    from pypdf import PdfReader
    lector = PdfReader(str(ruta))
    if lector.is_encrypted:
        raise ValueError("PDF cifrado")
    autor = str((lector.metadata or {}).get("/Author", "") or "").strip()
    if autor:
        return autor
    # Algunos programas solo escriben el autor en los metadatos XMP.
    xmp = lector.xmp_metadata
    return ", ".join(xmp.dc_creator or []) if xmp else ""


def escribir_pdf(ruta, autor, genericos=GENERICOS):
    from pypdf import PdfReader, PdfWriter
    escritor = PdfWriter(clone_from=PdfReader(str(ruta)))
    escritor.add_metadata({"/Author": autor})
    fd, tmp = tempfile.mkstemp(suffix=".pdf", dir=ruta.parent)
    os.close(fd)
    try:
        with open(tmp, "wb") as f:
            escritor.write(f)
        os.replace(tmp, ruta)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


# ------------------------------------------------------------------ principal
def documentos(rutas, excluir):
    for r in map(Path, rutas):
        candidatos = [r] if r.is_file() else r.rglob("*")
        for p in candidatos:
            ext = p.suffix.lower()
            if not p.is_file() or (ext not in OFFICE and ext != ".pdf"):
                continue
            carpetas = p.relative_to(r).parts[:-1] if r.is_dir() else ()
            if p.name.startswith("~$") or any(c in OMITIR or c.startswith(PREFIJO_RESPALDO) for c in carpetas):
                continue
            if any((d / MARCA_RESPALDO).exists() for d in p.parents):
                continue
            if any(re.search(x, str(p), re.I) for x in excluir):
                continue
            yield p


def respaldar(ruta, respaldo):
    """Copia el original dentro de `respaldo`, con su ruta completa. Nunca escribe fuera de esa carpeta."""
    ruta, respaldo = ruta.resolve(), respaldo.resolve()
    unidad = re.sub(r"[:\\/]+", "_", ruta.drive).strip("_")
    destino = respaldo / unidad / ruta.relative_to(ruta.anchor)
    if respaldo not in destino.parents:
        raise ValueError("el respaldo quedaría fuera de su carpeta")
    if destino.exists():
        raise ValueError(f"ya hay un respaldo en {destino}")
    destino.parent.mkdir(parents=True, exist_ok=True)
    (respaldo / MARCA_RESPALDO).touch()
    shutil.copy2(ruta, destino)


def main(argv=None):
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("rutas", nargs="+", help="Archivos o carpetas")
    ap.add_argument("--autor", required=True, help="Nombre que queda como autor")
    ap.add_argument("--generico", action="append", default=[], help="Otro valor de autor que se puede reemplazar (repetible)")
    ap.add_argument("--simular", action="store_true", help="Solo muestra qué cambiaría")
    ap.add_argument("--excluir", action="append", default=[], help="Regex de rutas a omitir (repetible)")
    ap.add_argument("--respaldo", type=Path, default=RESPALDO_DEF)
    ap.add_argument("--registro", type=Path, help="CSV con el detalle")
    a = ap.parse_args(argv)
    a.autor = a.autor.strip()
    if not a.autor:
        ap.error("--autor no puede quedar vacío.")
    faltan = [r for r in a.rutas if not Path(r).exists()]
    if faltan:
        ap.error("no existe: " + ", ".join(faltan))
    genericos = GENERICOS | {g.strip().lower() for g in a.generico}

    filas, cambiados, omitidos, errores = [], 0, 0, 0
    # Lista cerrada de antemano y sin la carpeta de respaldo: si el respaldo quedara dentro
    # de la carpeta revisada, la herramienta procesaría sus propias copias sin fin.
    respaldo = a.respaldo.resolve()
    lista = sorted({p.resolve() for p in documentos(a.rutas, a.excluir) if respaldo not in p.resolve().parents})
    for p in lista:
        es_office = p.suffix.lower() in OFFICE
        try:
            actual = autor_office(p) if es_office else autor_pdf(p)
        except Exception as e:
            errores += 1
            filas.append([str(p), "", "", f"ERROR al leer: {e}"])
            continue
        if actual.strip().lower() not in genericos or actual == a.autor:
            omitidos += 1
            filas.append([str(p), actual, actual, "sin cambio"])
            continue
        if a.simular:
            cambiados += 1
            filas.append([str(p), actual, a.autor, "cambiaria"])
            continue
        try:
            st = p.stat()
            respaldar(p, a.respaldo)
            (escribir_office if es_office else escribir_pdf)(p, a.autor, genericos)
            os.utime(p, ns=(st.st_atime_ns, st.st_mtime_ns))
            nuevo = autor_office(p) if es_office else autor_pdf(p)
            if nuevo != a.autor:
                raise ValueError(f"quedó '{nuevo}'")
            cambiados += 1
            filas.append([str(p), actual, a.autor, "cambiado"])
        except Exception as e:
            errores += 1
            filas.append([str(p), actual, "", f"ERROR al escribir: {e}"])

    if a.registro:
        with a.registro.open("w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["ruta", "autor_antes", "autor_despues", "resultado"])
            w.writerows(filas)

    verbo = "Cambiarían" if a.simular else "Cambiados"
    print(f"{verbo}: {cambiados} | Sin cambio (autor real u otra persona): {omitidos} | Errores: {errores}")
    if not a.simular and cambiados:
        print(f"Respaldo de los originales: {a.respaldo}")
    for f in filas:
        if f[3].startswith("ERROR"):
            print("  ", f[0], "->", f[3])
    return 1 if errores else 0


if __name__ == "__main__":
    sys.exit(main())
