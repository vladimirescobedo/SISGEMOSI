import unittest

from report_helpers import (
    firmantes_para_acta,
    normalizar_tipo_acta,
    obtener_titulo_acta,
    parsear_firmantes,
)


class ReportHelperTests(unittest.TestCase):
    def test_parsear_firmantes_normaliza_y_completa_cuatro_firmas(self):
        resultado = parsear_firmantes(
            '[{"nombre":" Ana ","dni":" 123 "}, null, {"nombre":"Luis"}]'
        )

        self.assertEqual(
            resultado,
            [
                {"nombre": "Ana", "dni": "123"},
                {"nombre": "", "dni": ""},
                {"nombre": "Luis", "dni": ""},
                {"nombre": "", "dni": ""},
            ],
        )

    def test_parsear_firmantes_acepta_campos_de_formulario(self):
        resultado = parsear_firmantes(
            {
                "firma_nombre_1": " Ana ",
                "firma_dni_1": " 123 ",
                "firma_nombre_4": " Luis ",
                "firma_dni_4": " 456 ",
            }
        )

        self.assertEqual(resultado[0], {"nombre": "Ana", "dni": "123"})
        self.assertEqual(resultado[3], {"nombre": "Luis", "dni": "456"})
        self.assertEqual(len(resultado), 4)

    def test_normaliza_tipo_devolucion_y_titulo(self):
        self.assertEqual(normalizar_tipo_acta(" Recepción "), "devolucion")
        self.assertEqual(
            normalizar_tipo_acta({"tipo_acta": "devolucion"}),
            "devolucion",
        )
        self.assertEqual(
            obtener_titulo_acta("devolución"),
            "ACTA DE DEVOLUCIÓN DE BIENES PATRIMONIALES",
        )

    def test_orden_de_firmas_depende_del_tipo_de_acta(self):
        firmantes = [
            {"nombre": nombre, "dni": ""}
            for nombre in ("Jefatura", "Administración", "UTI", "Trabajador")
        ]

        self.assertEqual(
            [firma["nombre"] for firma in firmantes_para_acta(firmantes, "entrega")],
            ["Jefatura", "Administración", "Trabajador", "UTI"],
        )
        self.assertEqual(
            [firma["nombre"] for firma in firmantes_para_acta(firmantes, "devolucion")],
            ["Jefatura", "Administración", "UTI", "Trabajador"],
        )


if __name__ == "__main__":
    unittest.main()
