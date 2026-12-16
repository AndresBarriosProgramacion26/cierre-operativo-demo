"""Pruebas de la interfaz del verificador, solo con datos ficticios."""
from pathlib import Path
from subprocess import run
import sys
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
CHECK = [sys.executable, str(ROOT / "verificar_demo.py")]


class DemoTest(unittest.TestCase):
    def test_libro_publicado(self):
        result = run(CHECK, capture_output=True, text=True, check=True)
        self.assertIn("Incluido: 7 | Duplicado: 1 | Revisar: 2", result.stdout)
        self.assertIn("saldo 359000", result.stdout)
        self.assertEqual(result.stderr, "")

    def test_detecta_total_modificado(self):
        with TemporaryDirectory() as tmp:
            changed = Path(tmp) / "copia-modificada.xlsx"
            with ZipFile(ROOT / "ejemplo-cierre.xlsx") as src, ZipFile(changed, "w") as out:
                for entry in src.infolist():
                    data = src.read(entry)
                    if entry.filename == "xl/worksheets/sheet1.xml":
                        self.assertEqual(data.count(b"<v>618000</v>"), 1)
                        data = data.replace(b"<v>618000</v>", b"<v>618001</v>")
                    out.writestr(entry, data)
            result = run(CHECK + [str(changed)], capture_output=True, text=True)
            self.assertEqual(result.returncode, 1)
            self.assertIn("Resumen B4", result.stderr)


if __name__ == "__main__":
    unittest.main()
