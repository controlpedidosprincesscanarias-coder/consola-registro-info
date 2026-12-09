# -*- coding: utf-8 -*-
"""(v10.4.72) GeneradorDesdeExistente repartido por temas (app/rinfo/generador_*.py) sin cambiar el código.

Comprueba que la clase sigue teniendo todos sus pasos, que ningún método está en dos partes (en una clase con
varias bases ganaría la primera sin avisar) y que lo que se importaba del módulo se sigue pudiendo importar.

La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de Víctor Alejandro Martín Andrade,
para el Departamento de Central de Compras de Princess Hotels en Canarias.
"""
import inspect
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

try:
    from app.rinfo.generador_existente import GeneradorDesdeExistente, _EstadoIndicesH3
    HAY = True
except ImportError:      # sin tkinter
    HAY = False

PASOS = {
    "generador_existente": ["__init__", "_barra", "_cargar_listado_dali", "_cargar_precios_tarifa",
                            "_quedarse_con_materiales", "_preparar_archivo_destino", "_leer_purchasing_y_tarifa",
                            "_ejecutar", "_emitir_resumen_validacion_sap", "_intentar_eliminar"],
    "generador_hoja1": ["_rellenar_h1_nuevas_filas", "_sincronizar_um_hoja1", "_aplicar_telefono_hoja1",
                        "_aplicar_fechas_hoja1", "_aplicar_formato_plantilla_hoja1"],
    "generador_hoja2": ["_escribir_fijas_h2_fila", "_normalizar_obligatorios_fila_h2", "_leer_h1_para_expansion_h2",
                        "_escribir_h2_bloques_nuevos", "_sincronizar_igic_h2", "_normalizar_obligatorios_h2_completo",
                        "_rellenar_h2_nuevas_filas"],
    "generador_hoja3": ["_rellenar_h3_nuevas_filas", "_sincronizar_um_hoja3", "_ajustar_fechas_fin_h3",
                        "_generar_filas_absorbidas_con_tarifa", "_renumerar_col_k_h3"],
    "generador_heredados_h3": ["_construir_indices_h3_heredados", "_aplicar_actualizaciones_h3_heredados",
                               "_actualizar_h3_heredados"],
    "generador_bajas": ["_marcar_borrado_logico_y_escanear_h2", "_propagar_borrado_h2_a_h3",
                        "_limpiar_marca_aj_heredados", "_avisar_materiales_reactivados_bloqueados",
                        "_propagar_borrado_h1_a_h2_h3"],
}


@unittest.skipUnless(HAY, "necesita tkinter")
class TestGeneradorPartido(unittest.TestCase):
    def test_cada_paso_en_su_modulo(self):
        for modulo, metodos in PASOS.items():
            for nombre in metodos:
                funcion = getattr(GeneradorDesdeExistente, nombre)
                self.assertEqual(funcion.__module__, f"app.rinfo.{modulo}", nombre)

    def test_ningun_metodo_repetido_en_dos_partes(self):
        vistos = {}
        for base in GeneradorDesdeExistente.__mro__:
            if base is object:
                continue
            for nombre, valor in vars(base).items():
                if inspect.isfunction(valor):
                    self.assertNotIn(nombre, vistos, f"{nombre} está en {vistos.get(nombre)} y en {base.__name__}")
                    vistos[nombre] = base.__name__
        self.assertEqual(len(vistos), sum(len(m) for m in PASOS.values()))

    def test_constantes_y_reexportaciones(self):
        self.assertEqual(GeneradorDesdeExistente.HOJA_3, "Det.precios p.registros info")
        self.assertTrue(GeneradorDesdeExistente._FECHA_INICIO_H1)
        from app.rinfo.crear_registro_info import _EstadoIndicesH3 as E, GeneradorDesdeExistente as G
        self.assertIs(E, _EstadoIndicesH3)
        self.assertIs(G, GeneradorDesdeExistente)

    def test_las_partes_no_pasan_de_1100_lineas(self):
        raiz = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        for modulo in PASOS:
            with open(os.path.join(raiz, "app", "rinfo", modulo + ".py"), encoding="utf-8") as f:
                self.assertLess(sum(1 for _ in f), 1100, modulo)


if __name__ == "__main__":
    unittest.main()
