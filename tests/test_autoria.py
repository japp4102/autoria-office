import os
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import poner_autoria as pa  # noqa: E402

CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DC = "http://purl.org/dc/elements/1.1/"
AUTORA = "Ana Ruiz & Cía"


def core(creador):
    """core.xml como lo escribe openpyxl: xmlns:dc va dentro de la propia etiqueta."""
    return f'<cp:coreProperties xmlns:cp="{CP}"><dc:creator xmlns:dc="{DC}">{creador}</dc:creator></cp:coreProperties>'


def documento(ruta, xml):
    with zipfile.ZipFile(ruta, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("docProps/core.xml", xml)
        z.writestr("contenido.xml", "<a>igual</a>")


class Pruebas(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.dir = Path(self.tmp.name) / "docs"
        self.dir.mkdir()
        self.respaldo = Path(self.tmp.name) / "respaldo"

    def correr(self, *extra):
        return pa.main([str(self.dir), "--autor", AUTORA, "--respaldo", str(self.respaldo), *extra])

    def test_cambia_el_generico_y_deja_xml_valido(self):
        f = self.dir / "a.xlsx"
        documento(f, core("openpyxl"))
        self.assertEqual(self.correr(), 0)
        xml = pa._core_xml(f)
        pa._validar_xml(xml)
        self.assertIn("Ana Ruiz &amp; Cía", xml)
        self.assertIn("lastModifiedBy", xml)
        with zipfile.ZipFile(f) as z:
            self.assertEqual(z.read("contenido.xml"), b"<a>igual</a>")

    def test_una_segunda_corrida_no_cambia_nada(self):
        f = self.dir / "a.xlsx"
        documento(f, core("openpyxl"))
        self.correr()
        antes = f.read_bytes()
        self.assertEqual(self.correr(), 0)
        self.assertEqual(f.read_bytes(), antes)

    def test_no_toca_documentos_de_otra_persona(self):
        f = self.dir / "b.docx"
        documento(f, core("Luis Mora"))
        antes = f.read_bytes()
        self.correr()
        self.assertEqual(f.read_bytes(), antes)

    def test_simular_no_escribe(self):
        f = self.dir / "c.pptx"
        documento(f, core("python-pptx"))
        antes = f.read_bytes()
        self.correr("--simular")
        self.assertEqual(f.read_bytes(), antes)
        self.assertFalse(self.respaldo.exists())

    def test_respalda_y_conserva_la_fecha(self):
        f = self.dir / "d.docx"
        documento(f, core("python-docx"))
        os.utime(f, (1_600_000_000, 1_600_000_000))
        original = f.read_bytes()
        self.correr()
        self.assertEqual(int(f.stat().st_mtime), 1_600_000_000)
        copias = list(self.respaldo.rglob("d.docx"))
        self.assertEqual([c.read_bytes() for c in copias], [original])

    def test_generico_adicional(self):
        f = self.dir / "e.docx"
        documento(f, core("usuario1"))
        self.correr("--generico", "usuario1")
        self.assertEqual(pa.autor_office(f), AUTORA)

    def test_segunda_corrida_no_altera_respaldos_anteriores(self):
        documento(self.dir / "a.xlsx", core("openpyxl"))
        for nombre in ("respaldo-metadatos-1", "copias"):
            self.assertEqual(pa.main([str(self.dir), "--autor", AUTORA, "--respaldo", str(self.dir / nombre)]), 0)
            documento(self.dir / "a.xlsx", core("openpyxl"))
        self.assertEqual(self.correr(), 0)
        copias = [c for n in ("respaldo-metadatos-1", "copias") for c in (self.dir / n).rglob("a.xlsx")]
        self.assertEqual([pa.autor_office(c) for c in copias], ["openpyxl", "openpyxl"])

    def test_ruta_con_punto_punto_respalda_dentro_y_no_pisa_otro_archivo(self):
        proyecto = Path(self.tmp.name) / "proyecto"
        (proyecto / "docs").mkdir(parents=True)
        ajeno = proyecto / "docs" / "a.docx"
        documento(ajeno, core("Luis Mora"))
        documento(self.dir / "a.docx", core("python-docx"))
        antes, aqui = ajeno.read_bytes(), os.getcwd()
        os.chdir(proyecto)
        try:
            self.assertEqual(pa.main([os.path.join("..", "docs"), "--autor", AUTORA, "--respaldo", "respaldo"]), 0)
        finally:
            os.chdir(aqui)
        self.assertEqual(ajeno.read_bytes(), antes)
        self.assertEqual(len(list((proyecto / "respaldo").rglob("a.docx"))), 1)

    def test_omite_carpetas_de_dependencias_en_la_raiz(self):
        (self.dir / "node_modules").mkdir()
        f = self.dir / "node_modules" / "g.docx"
        documento(f, core("python-docx"))
        self.correr()
        self.assertEqual(pa.autor_office(f), "python-docx")

    def test_conserva_a_quien_lo_edito_despues(self):
        f = self.dir / "h.docx"
        documento(f, core("python-docx").replace("</cp:coreProperties>", "<cp:lastModifiedBy>Luis Mora</cp:lastModifiedBy></cp:coreProperties>"))
        self.correr()
        self.assertEqual(pa.autor_office(f), AUTORA)
        self.assertIn("<cp:lastModifiedBy>Luis Mora<", pa._core_xml(f))

    def test_una_ruta_que_no_existe_es_un_error(self):
        with self.assertRaises(SystemExit):
            pa.main(["no-existe", "--autor", AUTORA])

    def test_un_archivo_danado_se_informa_y_no_se_toca(self):
        f = self.dir / "f.xlsx"
        f.write_bytes(b"esto no es un zip")
        self.assertEqual(self.correr(), 1)
        self.assertEqual(f.read_bytes(), b"esto no es un zip")


if __name__ == "__main__":
    unittest.main()
