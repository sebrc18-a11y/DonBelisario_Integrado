"""
Prueba de equivalencia: el motor nuevo debe producir EXACTAMENTE lo mismo que los 4 bots
originales de OpenRPA sobre los mismos Excels de entrada (datos_demo/).

Ejecutar desde la carpeta del proyecto (PowerShell):
    py -m unittest discover -s tests -v
"""
import shutil
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
import engine  # noqa: E402

REF = RAIZ / "tests" / "referencia"
CORTE_ORIGINAL = date(2026, 11, 20)  # fecha con la que se generó alertas_caducidad.xlsx original


def tabla(path, hoja=None):
    return engine.leer_tabla(path, hoja)[1]


class Equivalencia(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp())
        for f in ("ventas", "receta", "stock", "lotes"):
            shutil.copy(RAIZ / "datos_demo" / f"{f}.xlsx", cls.tmp)
        cls.cfg = engine.cargar_config(cls.tmp)
        cls.corrida = engine.ejecutar(cls.cfg, hoy=CORTE_ORIGINAL, enviar=False, log=lambda m: None)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def comparar(self, nuevo, ref, hoja=None):
        a, b = tabla(self.tmp / nuevo, hoja), tabla(REF / nuevo, hoja)
        self.assertEqual(len(a), len(b), f"{nuevo}: distinta cantidad de filas")
        for i, (x, y) in enumerate(zip(a, b), start=2):
            self.assertEqual(list(x.keys()), list(y.keys()), f"{nuevo}: columnas distintas")
            for k in x:
                vx, vy = x[k], y[k]
                if isinstance(vx, (int, float)) and isinstance(vy, (int, float)):
                    self.assertAlmostEqual(vx, vy, places=2, msg=f"{nuevo} fila {i} col {k}")
                else:
                    self.assertEqual(vx, vy, f"{nuevo} fila {i} col {k}")

    def test_todos_los_bots_ok(self):
        self.assertEqual(self.corrida.errores, {})
        self.assertEqual(self.corrida.estado[1], "OK")

    def test_bot1_consolidado(self):
        self.comparar("consumo_consolidado.xlsx", None, "Consolidado")

    def test_bot3_alertas_fefo(self):
        self.comparar("alertas_caducidad.xlsx", None, "Alertas")

    def test_bot4_orden_compra(self):
        self.comparar("orden_compra.xlsx", None, "OrdenCompra")

    def test_kpis_bot2(self):
        r = self.corrida.res2
        self.assertEqual((r.total, r.alertas), (40, 16))
        self.assertAlmostEqual(r.pct, 40.0)
        self.assertAlmostEqual(r.deficit, -258.90, places=2)
        self.assertTrue(r.critico_fila.startswith("Pollo entero (kg) (MegaPlaza Norte: -54.60"))
        self.assertTrue(r.critico_acum.startswith("Pollo entero (kg)"))

    def test_costo_total_orden(self):
        self.assertAlmostEqual(self.corrida.res4.costo_total, 4242.93, places=2)

    def test_dashboard_tiene_3_graficos_y_4_kpis(self):
        import openpyxl
        wb = openpyxl.load_workbook(self.tmp / "consumo_consolidado.xlsx")
        self.assertEqual(wb.sheetnames, ["Dashboard", "Consolidado"])
        self.assertEqual(len(wb["Dashboard"]._charts), 3)
        for celda in ("B6", "G6", "J6", "M6"):
            self.assertTrue(str(wb["Dashboard"][celda].value).startswith("="))

    def test_integracion_bot4_usa_consumo_del_bot1(self):
        cfg = engine.cargar_config(self.tmp)
        cfg.fuente_consumo = "bot1"
        c = engine.ejecutar(cfg, pasos=(1, 4), hoy=CORTE_ORIGINAL, enviar=False, log=lambda m: None)
        self.assertEqual(c.errores, {})
        self.assertGreater(len(c.res4.filas), 0)
        # con la fuente original la orden son 17 ítems; con el consumo del Bot 1 cambia (la lógica sigue igual)
        self.assertNotEqual([f["CantidadAOrdenar"] for f in c.res4.filas],
                            [f["CantidadAOrdenar"] for f in self.corrida.res4.filas])


class Robustez(unittest.TestCase):
    def test_fecha_invalida_no_aborta_el_bot3(self):
        lotes = [{"Local": "A", "Insumo": "X", "Lote": "L1", "FechaVencimiento": "no-es-fecha", "CantidadLote": 1},
                 {"Local": "A", "Insumo": "X", "Lote": "L2", "FechaVencimiento": "21/11/2026", "CantidadLote": 2}]
        r = engine.bot3_fefo(lotes, CORTE_ORIGINAL)
        self.assertEqual(len(r.filas), 1)
        self.assertEqual(len(r.invalidas), 1)

    def test_sin_deficit_no_genera_orden(self):
        stock = [{"Local": "A", "Insumo": "X", "StockActual": 100, "ConsumoRequerido": 10,
                  "PrecioUnitario_PEN": 1, "TiendaProveedor": "P"}]
        r = engine.bot4_orden(stock)
        self.assertEqual(r.filas, [])
        self.assertIsNone(r.mensaje)

    def test_sin_lotes_criticos_no_genera_excel_ni_correo(self):
        tmp = Path(tempfile.mkdtemp())
        try:
            for f in ("ventas", "receta", "stock", "lotes"):
                shutil.copy(RAIZ / "datos_demo" / f"{f}.xlsx", tmp)
            c = engine.ejecutar(engine.cargar_config(tmp), pasos=(3,), hoy=date(2026, 1, 1), log=lambda m: None)
            self.assertEqual(c.errores, {})
            self.assertFalse((tmp / "alertas_caducidad.xlsx").exists())
            self.assertIn("SIN_ALERTAS", (tmp / "Logs" / "auditoria_solucion3.csv").read_text(encoding="utf-8-sig"))
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_prioridad_alta_desde_50_por_ciento(self):
        stock = [{"Local": "A", "Insumo": "X", "StockActual": 0, "ConsumoRequerido": 10,
                  "PrecioUnitario_PEN": 2, "TiendaProveedor": "P"}]
        self.assertEqual(engine.bot4_orden(stock).filas[0]["Prioridad"], "ALTA")

    def test_producto_sin_receta_es_excepcion_y_no_detiene(self):
        r = engine.bot1_conciliar(
            [{"Local": "A", "Producto": "Fantasma", "Cantidad": 3}, {"Local": "A", "Producto": "P", "Cantidad": 2}],
            [{"Producto": "P", "Insumo": "I", "CantidadPorUnidad": 1.5}],
            [{"Local": "A", "Insumo": "I", "StockActual": 1}])
        self.assertEqual(r.sin_receta, ["Fantasma"])
        self.assertEqual(r.filas[0]["Estado"], "ALERTA - posible quiebre")


if __name__ == "__main__":
    unittest.main()
