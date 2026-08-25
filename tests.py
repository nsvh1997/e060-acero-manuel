"""Pruebas que reproducen los cinco casos contenidos en la hoja VALIDACION."""

import sys
import types
import unittest
from pathlib import Path

# Las pruebas verifican el núcleo matemático sin requerir instalar la interfaz Streamlit.
sys.modules.setdefault("streamlit", types.SimpleNamespace())
import app  # noqa: E402


class ValidacionExcelTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.ruta = Path(__file__).with_name("E060_Acero_Manuel.xlsx")
        cls.datos = app.cargar_fuente(cls.ruta)
        cls.valores = app.calcular(cls.datos, cls.datos["parametros"]["Ø comercial"])
        import openpyxl
        cls.cache = openpyxl.load_workbook(cls.ruta, data_only=True)["VALIDACION"]
        cls.formulas = openpyxl.load_workbook(cls.ruta, data_only=False)["VALIDACION"]

    def test_casos_de_la_hoja_validacion(self):
        # C5:C9 remite a CALCULOS!C5, C6, C7, C8 y C13 respectivamente.
        for fila in range(5, 10):
            formula = self.formulas.cell(fila, 3).value
            celda_calculo = formula.split("!")[-1].replace("'", "").replace("=", "")
            clave = self.datos["libro"]["CALCULOS"][celda_calculo.replace("C", "B")].value
            esperado = self.cache.cell(fila, 4).value
            with self.subTest(caso=self.cache.cell(fila, 1).value):
                self.assertAlmostEqual(self.valores[clave], esperado, places=8)

    def test_barra_sin_db_respaldado_es_no_verificado(self):
        alternativa = next(x for x in self.datos["barras"] if x != self.datos["parametros"]["Ø comercial"])
        valores = app.calcular(self.datos, alternativa)
        self.assertEqual(valores["db"], "NO VERIFICADO")
        self.assertEqual(valores["ld"], "NO VERIFICADO")


if __name__ == "__main__":
    unittest.main(verbosity=2)
