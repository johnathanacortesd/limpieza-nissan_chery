"""Reglas de negocio sobre Tono / Tema / Subtema (accidentes, delitos, Juan Carlos López)."""
from __future__ import annotations

import ast
import re
import unicodedata
import unittest
from functools import lru_cache
from pathlib import Path

import pandas as pd

_APP = Path(__file__).resolve().parent.parent / "app.py"


def _cargar() -> dict:
    """Carga solo la sección REGLAS DE NEGOCIO de app.py (que importa Streamlit)."""
    fuente = _APP.read_text(encoding="utf-8")
    inicio = fuente.index("# REGLAS DE NEGOCIO SOBRE TONO / TEMA")
    fin = fuente.index("# GENERACIÓN DEL EXCEL DE SALIDA")
    seccion = ast.parse(fuente[inicio:fin])
    ns = {"re": re, "unicodedata": unicodedata, "pd": pd, "lru_cache": lru_cache}
    exec(compile(seccion, str(_APP), "exec"), ns)
    return ns


R = _cargar()
es_accidente, es_delito = R["es_accidente"], R["es_delito"]
detecta_vocero = R["detecta_vocero"]
aplicar = R["aplicar_reglas_tono_tema"]
SUB = "Temas Generales - Tema"


def _df(*filas):
    base = {"Título": "", "Resumen - Aclaracion": "", "Autor - Conductor": "",
            "Menciones - Empresa": "Nissan", "Tono": "Neutro", "Tema": "Tecnológico",
            SUB: "Electrificación", "is_duplicate": False}
    return pd.DataFrame([{**base, **f} for f in filas])


class DeteccionTests(unittest.TestCase):
    def test_accidentes_en_titulo(self):
        for t in ("Grave accidente de tránsito en la vía al Llano deja dos heridos",
                  "Camioneta Nissan se volcó en la autopista Norte",
                  "Motociclista fue atropellado por un bus en Medellín",
                  "Choque múltiple en la Calle 80"):
            self.assertTrue(es_accidente(t, ""), t)

    def test_accidente_en_resumen_necesita_dos_senales(self):
        self.assertTrue(es_accidente("Tragedia en Boyacá",
                                     "Grave accidente: un bus chocó contra un camión y dos personas murieron."))
        # Una sola palabra fuerte en el resumen ya no basta (calibrado con la base de nov. 2026).
        self.assertFalse(es_accidente("Tragedia en Boyacá", "Un bus chocó contra un camión y dos personas murieron."))
        self.assertFalse(es_accidente("Volvo reafirma su promesa de seguridad",
                                      "Volvo busca reducir los heridos en accidentes de tránsito en la carretera."))
        self.assertFalse(es_accidente("Nuevo Nissan Kicks", "El SUV se presentó tras el accidente comercial de 2020."))

    def test_producto_no_es_accidente(self):
        self.assertFalse(es_accidente("Chery Tiggo 7 obtiene 5 estrellas en pruebas de choque de Latin NCAP", ""))
        self.assertFalse(es_accidente(
            "Nissan presenta su nuevo sistema de seguridad",
            "El asistente de frenado ayuda a evitar accidentes y la alerta de colisión frontal avisa al conductor."))
        self.assertFalse(es_accidente("Murió el fundador de una marca de carros", ""))
        self.assertFalse(es_accidente("Cupra León VZ y Golf GTI suman sistemas que evitan choques", ""))
        self.assertFalse(es_accidente("Volvo exhibe un vehículo accidentado en el Salón del Automóvil", ""))
    def test_casos_reales_de_la_base_competencia_nov_2026(self):
        self.assertTrue(es_accidente(
            "Lluvias en Sabaneta y balance de daños materiales en vehículos y parqueaderos tras inundaciones en El Poblado",
            ""))
        self.assertTrue(es_accidente("Lluvias en Sabaneta", (
            "En el balance de afectaciones materiales ocasionadas por el desbordamiento de la quebrada La Presidenta "
            "en el sector de El Poblado en Medellín, se reportaron vehículos inundados entre ellos un automóvil "
            "Renault Twingo y un Ford Fiesta.")))
        self.assertTrue(es_accidente("En llamas por un Tesla", (
            "Mientras transitaba por una autopista de California (Estados Unidos), un motociclista sufrió un grave "
            "siniestro luego de que un vehículo autónomo de Tesla, que circulaba sin conductor, invadiera "
            "inesperadamente el carril. Tras el impacto, el tanque se rompió y lo dejó envuelto en llamas.")))

    def test_emergencias_y_siniestros_que_no_son_accidente(self):
        for titulo, resumen in (
            ("Cómo saber si un carro usado estuvo inundado", ""),
            ("La Nissan Patrol resiste inundaciones y lluvias", ""),
            ("Avalancha de reservas para el nuevo BYD", ""),
            ("Así quedó la movilidad en Bogotá tras las lluvias", ""),
            ("Cómo reclamar un siniestro a la aseguradora", "El seguro cubre el siniestro si el carro tiene póliza."),
            ("Lynk & Co 07 GT se lanzó de un barranco para demostrar su seguridad",
             "La prueba buscaba mostrar la protección ante un accidente de gran impacto, con choques simulados."),
        ):
            self.assertFalse(es_accidente(titulo, resumen), titulo)


    def test_delitos(self):
        for t in ("Capturan banda dedicada al hurto de camionetas en Bogotá",
                  "Aumenta el robo de vehículos en Colombia",
                  "Desmantelan red de delincuentes que vendía autopartes robadas"):
            self.assertTrue(es_delito(t, ""), t)
        for t in ("Buscan a dos mujeres desaparecidas en Barranquilla",
                  "Investigan homicidio de un hombre dentro de un vehículo en Medellín",
                  "Secuestrada la gestora social de Uribia",
                  "Delincuentes armados perpetraron millonario robo en el oriente de Cali"):
            self.assertTrue(es_delito(t, ""), t)
        # En el resumen hace falta mucha evidencia: una mención suelta no basta.
        self.assertFalse(es_delito("Operativo en Cali", "La Policía recuperó tres carros hurtados."))
        self.assertTrue(es_delito("Resumen de noticias", "Robo, hurto de motos, un secuestro y un homicidio: "
                                  "la Policía y la Fiscalía capturaron a los delincuentes."))

    def test_producto_no_es_delito(self):
        self.assertFalse(es_delito("Nissan estrena sistema antirrobo en la Frontier", ""))
        self.assertFalse(es_delito("Tesla capturó el 30 % del mercado", "La marca lidera ventas."))
        self.assertFalse(es_delito("Con 57 años y 1,7 millones de carros armados, Renault usa su planta", ""))


class AplicarReglasTests(unittest.TestCase):
    def _valores(self, df):
        return list(zip(df["Tono"], df["Tema"], df[SUB]))

    def test_accidente(self):
        out = aplicar(_df({"Título": "Accidente de tránsito en la vía Bogotá-Girardot"}))
        self.assertEqual(self._valores(out), [("No aplica", "Accidentes", "-")])

    def test_delito(self):
        out = aplicar(_df({"Título": "Aumenta el hurto de motos en Medellín"}))
        self.assertEqual(self._valores(out), [("No aplica", "Orden público", "-")])

    def test_juan_carlos_lopez_por_marca(self):
        resumen = "Juan Carlos López, gerente de la marca, habló de las ventas del año."
        out = aplicar(_df(
            {"Resumen - Aclaracion": resumen, "Menciones - Empresa": "Nissan"},
            {"Resumen - Aclaracion": resumen, "Menciones - Empresa": "Chery"},
            {"Resumen - Aclaracion": resumen, "Menciones - Empresa": "AVATR"},
            {"Resumen - Aclaracion": resumen, "Menciones - Empresa": "Changan"},
            {"Resumen - Aclaracion": resumen, "Menciones - Empresa": "Deepal"},
            {"Resumen - Aclaracion": resumen, "Menciones - Empresa": "Toyota"},
        ))
        self.assertEqual(self._valores(out), [
            ("No aplica", "Juan Carlos López", "-"),
            ("No aplica", "Juan Carlos López", "-"),
            ("Positivo", "Indefinido", "Proyecciones - Balances"),
            ("Positivo", "Indefinido", "Proyecciones - Balances"),
            ("Positivo", "Indefinido", "Proyecciones - Balances"),
            ("Neutro", "Tecnológico", "Electrificación"),
        ])

    def test_juan_carlos_lopez_sin_tilde_ni_mayusculas(self):
        out = aplicar(_df({"Título": "JUAN CARLOS LOPEZ habla del mercado", "Menciones - Empresa": "Deepal"}))
        self.assertEqual(self._valores(out), [("Positivo", "Indefinido", "Proyecciones - Balances")])

    def test_duplicadas_y_notas_normales_no_cambian(self):
        out = aplicar(_df(
            {"Título": "Accidente en la vía", "is_duplicate": True, "Tono": "Duplicada", "Tema": "-", SUB: "-"},
            {"Título": "Nissan lanza la nueva Frontier"},
        ))
        self.assertEqual(self._valores(out), [("Duplicada", "-", "-"), ("Neutro", "Tecnológico", "Electrificación")])


class VocerosTests(unittest.TestCase):
    RESUMEN_LARGO = ("La marca presentó su portafolio para 2027 en el Salón del Automóvil. " * 30)

    def test_voceros_nissan_por_nombre_aunque_esten_al_final(self):
        for nombre in ("Leonardo Gutiérrez", "LEONARDO GUTIERREZ", "Carlos Vargas"):
            resumen = self.RESUMEN_LARGO + f"Así lo explicó {nombre} durante el evento."
            self.assertTrue(detecta_vocero("Nissan", "Nissan en el Salón", resumen), nombre)

    def test_nombre_de_vocero_de_nissan_no_marca_otra_marca(self):
        self.assertFalse(detecta_vocero("Chery", "", "Leonardo Gutiérrez habló del mercado."))

    def test_cargo_ligado_a_la_marca_de_la_fila(self):
        casos = [
            ("Nissan", "Ana Pérez, gerente general de Nissan Colombia, habló de las ventas."),
            ("Nissan", "El director de mercadeo y ventas de Nissan dio un balance del año."),
            ("Nissan", "Nissan Colombia, a través de su presidente, anunció nuevas metas."),
            ("Chery", "El CEO de Chery visitó Bogotá."),
            ("Changan", "Según el vocero de la marca Changan, las ventas crecieron."),
            ("Chevrolet", "La presidenta de General Motors Colombia habló del mercado."),
            ("Deepal", "Pedro Gómez, country manager de Deepal, explicó la estrategia."),
        ]
        for marca, texto in casos:
            self.assertTrue(detecta_vocero(marca, "", self.RESUMEN_LARGO + texto), texto)

    def test_cargo_de_otra_entidad_no_cuenta(self):
        casos = [
            ("Nissan", "Elon Musk, CEO de Tesla, habló de los carros eléctricos de Nissan."),
            ("Nissan", "El presidente de Fenalco, en la presentación, mencionó a Nissan."),
            ("Nissan", "El exgerente de Nissan abrió su propia empresa."),
            ("Nissan", "El gerente de Toyota destacó la Hilux; Nissan también exhibió la Frontier."),
            ("Chery", "Nissan Colombia, a través de su presidente, anunció nuevas metas."),
        ]
        for marca, texto in casos:
            self.assertFalse(detecta_vocero(marca, "", texto), texto)

    def test_voceros_desde_hoja(self):
        self.assertFalse(detecta_vocero("Chery", "", "María Ruiz presentó el Tiggo 4."))
        voceros = R["preparar_voceros"]({"Chery": ["María Ruiz"]})
        self.assertTrue(detecta_vocero("Chery", "", "María Ruiz presentó el Tiggo 4.", voceros))

    def test_aplicar_conserva_tono_y_usa_mapa_de_temas(self):
        out = aplicar(
            _df({"Resumen - Aclaracion": self.RESUMEN_LARGO + "Lo dijo Carlos Vargas.", "Tono": "Positivo"},
                {"Título": "Nissan lanza la nueva Frontier"}),
            final_topic_map={"Proyecciones - Balances": "Indefinido"},
        )
        self.assertEqual(list(zip(out["Tono"], out["Tema"], out[SUB])), [
            ("Positivo", "Indefinido", "Proyecciones - Balances"),
            ("Neutro", "Tecnológico", "Electrificación"),
        ])

    def test_nota_con_varias_menciones_solo_cambia_la_marca_del_vocero(self):
        # Misma nota expandida en una fila por mención (expand_menciones):
        # habla el CEO de Renault -> solo la fila de Renault va a
        # Proyecciones - Balances; Nissan y Chery quedan como dijo el PKL.
        resumen = (self.RESUMEN_LARGO + "Luca de Meo, CEO de Renault, habló de las ventas. "
                   "Nissan y Chery también exhibieron sus modelos.")
        comun = {"Título": "Así fue el Salón del Automóvil", "Resumen - Aclaracion": resumen}
        out = aplicar(
            _df({**comun, "Menciones - Empresa": "Renault", "Tono": "Neutro", "Tema": "Indefinido", SUB: "Eventos"},
                {**comun, "Menciones - Empresa": "Nissan", "Tono": "Positivo", "Tema": "Indefinido", SUB: "Lanzamientos"},
                {**comun, "Menciones - Empresa": "Chery", "Tono": "Neutro", "Tema": "Tecnológico", SUB: "Electrificación"}),
            final_topic_map={"Proyecciones - Balances": "Indefinido"},
        )
        self.assertEqual(list(zip(out["Menciones - Empresa"], out["Tono"], out["Tema"], out[SUB])), [
            ("Renault", "Neutro", "Indefinido", "Proyecciones - Balances"),
            ("Nissan", "Positivo", "Indefinido", "Lanzamientos"),
            ("Chery", "Neutro", "Tecnológico", "Electrificación"),
        ])

    def test_vocero_de_la_marca_gana_a_las_reglas_de_no_aplica(self):
        # Regla del 2026-12-20: con vocero de la marca la nota sí aplica.
        out = aplicar(_df(
            {"Título": "Accidente en la vía", "Resumen - Aclaracion": "Habló Carlos Vargas."},
            {"Resumen - Aclaracion": "Juan Carlos López y el gerente general de Nissan hablaron."},
            {"Título": "Accidente en la vía", "Resumen - Aclaracion": "Habló un testigo."},
        ))
        self.assertEqual(list(zip(out["Tono"], out["Tema"], out[SUB])), [
            ("Neutro", "Indefinido", "Proyecciones - Balances"),
            ("No aplica", "Juan Carlos López", "-"),  # Juan Carlos López va antes del vocero
            ("No aplica", "Accidentes", "-"),
        ])

    def test_vocero_nombrado_de_pasada_no_cuenta(self):
        res = ("Murió la conductora de un Tesla Model Y en El Poblado; el carro es de la compañía dirigida "
               "por Elon Musk. El accidente ocurrió en la mañana y dejó un herido.")
        out = aplicar(_df({"Título": "Grave accidente de un Tesla en Medellín", "Resumen - Aclaracion": res,
                           "Menciones - Empresa": "Tesla"}))
        self.assertEqual(out["Tema"].iloc[0], "Accidentes")

    def test_sorteo_con_vocero_o_programa_de_la_marca_aplica(self):
        res = ("Ford Colombia sorteará cupos del Ford Academy entre sus clientes y los ganadores participarán "
               "en un concurso, explicó Pablo Ortiz, Gerente Nacional de Posventa de Ford Colombia.")
        out = aplicar(_df({"Título": "Ford Academy abre inscripciones con sorteo de cupos",
                           "Resumen - Aclaracion": res, "Menciones - Empresa": "Ford"}))
        self.assertEqual(out[SUB].iloc[0], "Proyecciones - Balances")
        out = aplicar(_df({"Título": "Ford Academy: sorteo de cupos para jóvenes mecánicos",
                           "Resumen - Aclaracion": "Ford Academy sorteará 20 cupos; los ganadores se anuncian el lunes.",
                           "Menciones - Empresa": "Ford"}))
        self.assertNotEqual(out["Tono"].iloc[0], "No aplica")
        out = aplicar(_df({"Título": "Sorteo del Baloto: resultados del sábado", "Menciones - Empresa": "Ford"}))
        self.assertEqual(out["Tema"].iloc[0], "Sorteos")


class DescubrirVocerosTests(unittest.TestCase):
    def test_descubre_nombre_con_cargo_y_lo_usa_en_otra_nota(self):
        # Nota 1 trae nombre + cargo; nota 2 solo el nombre, al final de un resumen largo.
        largo = "La marca mostró su portafolio para 2027. " * 30
        df = _df(
            {"Resumen - Aclaracion": "Laura Méndez, gerente comercial de Nissan Colombia, habló del Salón."},
            {"Resumen - Aclaracion": largo + "Así lo explicó Laura Méndez en entrevista."},
            {"Resumen - Aclaracion": largo + "Chery también habló. Así lo explicó Laura Méndez en entrevista.",
             "Menciones - Empresa": "Chery"},
        )
        out = aplicar(df)
        self.assertEqual(out.attrs["voceros_descubiertos"], {"Nissan": ["Laura Mendez"]})
        self.assertEqual(out[SUB].tolist(), ["Proyecciones - Balances", "Proyecciones - Balances", "Electrificación"])

    def test_formas_de_presentar_al_vocero(self):
        casos = {
            "El gerente general de Nissan Colombia, Pedro Ramírez, dio el balance.": "Pedro Ramirez",
            "En Bogotá Ana María Ruiz, directora de mercadeo de Nissan, habló.": "Ana Maria Ruiz",
            "Según Carlos de la Torre, vocero de la marca Nissan, las ventas crecieron.": "Carlos de la Torre",
        }
        for texto, esperado in casos.items():
            hallados = R["descubrir_voceros"](_df({"Resumen - Aclaracion": texto}))
            self.assertIn(esperado, hallados.get("Nissan", []), texto)

    def test_quita_rotulos_pegados_al_nombre(self):
        casos = {
            "Declaración Clave Andrea Saldívar, gerente de Mercadeo de Hyundai Colombia, habló.": ("Hyundai", "Andrea Saldivar"),
            "Oficial Juan Pérez, gerente general de Chery, habló.": ("Chery", "Juan Perez"),
            "Aa Felipe Negret, gerente general de Farizon en Grupo Vardí.": ("Farizon", "Felipe Negret"),
        }
        for texto, (marca, esperado) in casos.items():
            hallados = R["descubrir_voceros"](_df({"Resumen - Aclaracion": texto, "Menciones - Empresa": marca}))
            self.assertEqual(hallados.get(marca), [esperado], texto)
        for texto, marca in (("Ma López, vicepresidente del Centro de Diseño de XPENG.", "Xpeng"),
                             ("La directora de mercadeo de iCAUR para Colombia Datos Clave", "iCAUR")):
            self.assertEqual(R["descubrir_voceros"](_df({"Resumen - Aclaracion": texto, "Menciones - Empresa": marca})), {}, texto)

    def test_no_descubre_lugares_ni_cargos_de_otra_marca(self):
        textos = [
            "Bogotá Colombia, gerente de Nissan, no es un nombre.",
            "Elon Musk, CEO de Tesla, habló de Nissan.",
        ]
        for t in textos:
            self.assertEqual(R["descubrir_voceros"](_df({"Resumen - Aclaracion": t})), {}, t)

    def test_distribuidor_de_una_sola_marca(self):
        self.assertTrue(detecta_vocero("Nissan", "", "El gerente general de Dinissan habló del mercado."))
        self.assertTrue(detecta_vocero("Renault", "", "El presidente de Sofasa anunció exportaciones."))
        self.assertTrue(detecta_vocero("Chery", "", "La gerente general de Auto Vardí explicó la meta."))

    def test_voceros_investigados(self):
        for marca, nombre in (("Renault", "Juan Camilo Vélez"), ("Toyota", "Hiroshi Yonenaga"),
                              ("Hyundai", "Adriana Casadiego"), ("JMC", "Noel Ardila Rey"),
                              ("iCAUR", None), ("Nissan", "Ricardo Toro"),
                              ("iCAUR", "Hernán Novoa"), ("Xpeng", "Zhao Deli")):
            if nombre:
                self.assertTrue(detecta_vocero(marca, "", f"Habló {nombre} sobre el año."), marca)
        # Solo por nombre, sin cargo: cuentan para su marca y no para otra.
        self.assertFalse(detecta_vocero("Chery", "", "Habló Hernán Novoa sobre el año."))
        self.assertFalse(detecta_vocero("Tesla", "", "Habló Zhao Deli sobre el año."))


class CeoGlobalesTests(unittest.TestCase):
    def test_musk_en_nota_de_tesla_va_a_proyecciones(self):
        for texto in ("Elon Musk anunció la producción del Cybercab.",
                      "Tesla presentó resultados. " * 20 + "Según Musk, el robotaxi llegará en 2027."):
            self.assertTrue(detecta_vocero("Tesla", "", texto), texto)
        out = aplicar(_df({"Título": "Musk habla del futuro de la marca", "Menciones - Empresa": "Tesla",
                           "Tono": "Neutro", SUB: "Lanzamientos"}))
        self.assertEqual(out[SUB].tolist(), ["Proyecciones - Balances"])
        self.assertEqual(out["Tono"].tolist(), ["Neutro"])

    def test_musk_no_cuenta_para_otra_marca(self):
        self.assertFalse(detecta_vocero("Nissan", "", "Elon Musk, CEO de Tesla, criticó a Nissan."))

    def test_ceo_global_por_marca(self):
        for marca, nombre in (("Toyota", "Kenta Kon"), ("BYD", "Wang Chuanfu"), ("Volkswagen", "Oliver Blume"),
                              ("Chevrolet", "Mary Barra"), ("Ford", "Jim Farley"), ("Volvo", "Håkan Samuelsson"),
                              ("Hyundai", "Chung Eui-sun"), ("Xpeng", "He Xiaopeng"), ("Mazda", "Masahiro Moro")):
            self.assertTrue(detecta_vocero(marca, "", f"{nombre} habló de las metas del grupo."), marca)
        self.assertFalse(detecta_vocero("Kia", "", "Kenta Kon habló de las metas de Toyota."))


class VocerosSinErroresTests(unittest.TestCase):
    """Calibración del 2026-11-22: cargo sin persona, empresas y huecos largos."""

    def test_representante_sin_persona_no_cuenta(self):
        casos = [
            ("Chery", "Chery, a través de su representante en Colombia, presentó el Tiggo 8."),
            ("Chery", "Auto Vardí, representante de Chery en Colombia, presentó el Tiggo 8."),
            ("Chery", "El representante de la marca Chery en el país anunció precios."),
            ("Nissan", "Los representantes de Nissan estuvieron en el evento."),
            ("Nissan", "Nissan y sus directivos celebraron los 10 años de la planta."),
            ("Toyota", "La Hilux, el líder de ventas de Toyota, se renueva."),
            ("Kia", "Los voceros de la marca Kia no respondieron."),
            ("Renault", "El jefe de taller de Renault revisó el carro."),
        ]
        for marca, texto in casos:
            self.assertFalse(detecta_vocero(marca, "", texto), texto)
            self.assertEqual(R["descubrir_voceros"](_df({"Resumen - Aclaracion": texto, "Menciones - Empresa": marca})),
                             {}, texto)

    def test_representante_con_persona_si_cuenta(self):
        texto = "Ana Ruiz, representante de Chery en Colombia, explicó la meta de ventas."
        self.assertTrue(detecta_vocero("Chery", "", texto))
        self.assertEqual(R["descubrir_voceros"](_df({"Resumen - Aclaracion": texto, "Menciones - Empresa": "Chery"})),
                         {"Chery": ["Ana Ruiz"]})
        self.assertTrue(detecta_vocero("Nissan", "", "Nissan, a través de su líder de producto, Pedro Gil, presentó la Frontier."))

    def test_cargo_lejos_de_la_marca_no_cuenta(self):
        casos = [
            ("Renault", "El presidente de Colombia visitó la planta de Renault en Envigado."),
            ("Renault", "El presidente de Colombia en la planta de Renault habló de empleo."),
            ("Nissan", "El presidente de Fenalco en el evento de Nissan habló de ventas."),
            ("Toyota", "El gerente del concesionario de Toyota fue capturado."),
            ("Nissan", "El director del noticiero habló del nuevo Nissan Kicks."),
        ]
        for marca, texto in casos:
            self.assertFalse(detecta_vocero(marca, "", texto), texto)

    def test_ex_cargos_no_cuentan(self):
        casos = [
            "Carlos Ghosn, expresidente de Nissan, habló desde Líbano.",
            "El ex presidente de Nissan Carlos Ghosn publicó un libro.",
            "El entonces presidente de Nissan fue arrestado en 2018.",
            "El antiguo CEO de Nissan criticó la fusión.",
        ]
        for texto in casos:
            self.assertFalse(detecta_vocero("Nissan", "", texto), texto)
            self.assertEqual(R["descubrir_voceros"](_df({"Resumen - Aclaracion": texto})), {}, texto)

    def test_vocero_conocido_con_cargo_en_otra_marca_no_cuenta(self):
        self.assertFalse(detecta_vocero("Nissan", "", "Carlos Vargas, gerente de mercadeo de Toyota, habló."))
        self.assertFalse(detecta_vocero("Nissan", "", "Carlos Vargas, exgerente de Nissan, abrió su empresa."))
        self.assertTrue(detecta_vocero("Nissan", "", "Carlos Vargas, gerente de mercadeo de Nissan, habló."))
        self.assertTrue(detecta_vocero("Nissan", "", "Carlos Vargas, gerente de la Fundación, habló de Nissan."))

    def test_cargos_largos_de_la_marca_si_cuentan(self):
        casos = [
            ("Renault", "Juan Camilo Vélez, presidente y director general de Renault-Sofasa, dio el balance."),
            ("Renault", "El presidente para Colombia y la región Andina de Renault habló del mercado."),
            ("Xpeng", "El vicepresidente del centro de diseño de Xpeng presentó el G6."),
            ("Nissan", "El director de producto Nissan Colombia explicó la e-Power."),
            ("Toyota", "El presidente de la automotriz japonesa Toyota anunció inversiones."),
            ("Toyota", "El presidente del consejo de administración de Toyota habló."),
            ("Kia", "Kia y su nuevo gerente general presentaron metas para 2027."),
            ("Hyundai", "LA GERENTE DE MERCADEO DE HYUNDAI COLOMBIA HABLÓ DEL AÑO."),
        ]
        for marca, texto in casos:
            self.assertTrue(detecta_vocero(marca, "", texto), texto)

    def test_no_descubre_empresas_ni_modelos(self):
        textos = {
            "Chery": "Grupo Vardi, representante de Chery, y Auto Vardí, distribuidor de Chery, crecen.",
            "Toyota": "Toyota Hilux, líder del segmento de Toyota, se renueva.",
            "Nissan": "Automotores Andinos, representante de Nissan en Nariño, abrió vitrina.",
        }
        for marca, texto in textos.items():
            self.assertEqual(R["descubrir_voceros"](_df({"Resumen - Aclaracion": texto, "Menciones - Empresa": marca})),
                             {}, texto)

    def test_casos_reales_de_la_base_competencia_nov_2026(self):
        # Sí son voceros:
        for marca, texto in (
            ("Chevrolet", "afirma Hermann Mahnke, director de experiencias y servicios digitales de GM Sudamérica."),
            ("iCAUR", "señaló Hernán Novoa, director de marca iCAUR en Colombia."),
            ("BYD", "su estilo de vida, Leidy Silva - Jefe de Planeación y Desarrollo deProducto de BYD - Motorysa."),
            ("Xpeng", "El fundador de Xpeng, Zhao Deli, ha explicado que ya se hicieron demostraciones."),
        ):
            self.assertTrue(detecta_vocero(marca, "", texto), texto)
        # No son voceros (empresa distribuidora o grupo sin persona):
        for marca, texto in (
            ("BYD", "Motorysa, que ya completa seis años como representante de BYD en Colombia, estará a cargo."),
            ("Jetour", "bajo la marca Karry a cargo de Autocom, también representante de Jetour, tiene un motor."),
            ("Renault", "Según los representantes de Renault-Sofasa, el modelo ya recibió adaptaciones."),
            ("Renault", "Al evento asistieron representantes del Gobierno Nacional y directivos de Sofasa."),
        ):
            self.assertFalse(detecta_vocero(marca, "", texto), texto)
            self.assertEqual(R["descubrir_voceros"](_df({"Resumen - Aclaracion": texto, "Menciones - Empresa": marca})),
                             {}, texto)

    def test_pule_nombres_descubiertos(self):
        df = _df(
            {"Resumen - Aclaracion": "Trump Elon Musk, CEO de Tesla, habló.", "Menciones - Empresa": "Tesla"},
            {"Resumen - Aclaracion": "Dato relevante Rafael Melo, gerente de ventas de Toyota, habló.",
             "Menciones - Empresa": "Toyota"},
            {"Resumen - Aclaracion": "Toyota Financial Services, representante de Toyota, ofrece créditos.",
             "Menciones - Empresa": "Toyota"},
        )
        self.assertEqual(R["descubrir_voceros"](df), {"Tesla": ["Elon Musk"], "Toyota": ["Rafael Melo"]})

    def test_directivo_en_singular_cuenta_sin_nombre(self):
        # Base Competencia 22 nov. 2026: "Colombia y Japón reactivan su acuerdo comercial".
        self.assertTrue(detecta_vocero("Toyota", "", "La otra reunión estratégica fue con un directivo de Toyota, "
                                                     "una compañía con cinco décadas en el país."))
        self.assertTrue(detecta_vocero("Nissan", "", "El directivo de Nissan habló de las ventas."))
        self.assertFalse(detecta_vocero("Nissan", "", "Nissan y sus directivos celebraron los 10 años."))
        self.assertFalse(detecta_vocero("Toyota", "", "La junta directiva de Toyota se reunió en Tokio."))
        self.assertFalse(detecta_vocero("Toyota", "", "El exdirectivo de Toyota abrió su empresa."))


class CherySinMencionTests(unittest.TestCase):
    def _valores(self, df):
        return list(zip(df["Tono"], df["Tema"], df[SUB]))

    def test_chery_sin_mencion_va_a_changan_deepal(self):
        out = aplicar(_df(
            {"Título": "Chery en el Salón", "Resumen - Aclaracion": "Deepal presentó el S07 en Bogotá.",
             "Menciones - Empresa": "Chery"},
            {"Resumen - Aclaracion": "Changan lanzó la CS55 Plus.", "Menciones - Empresa": "Chery"},
        ))
        self.assertEqual(self._valores(out), [("No aplica", "Changan/Deepal", "-")] * 2)

    def test_chery_con_mencion_no_cambia(self):
        out = aplicar(_df(
            {"Resumen - Aclaracion": "CHERY presentó su portafolio.", "Menciones - Empresa": "Chery"},
            {"Resumen - Aclaracion": "Cherry presentó su portafolio.", "Menciones - Empresa": "Chery"},
            {"Resumen - Aclaracion": "La Tiggo 7 Pro llega en versión híbrida.", "Menciones - Empresa": "Chery"},
            {"Resumen - Aclaracion": "El Omoda 5 y el Jaecoo 7 llegan a España.", "Menciones - Empresa": "Chery"},
            {"Resumen - Aclaracion": "JAECOO presentó su nueva SUV.", "Menciones - Empresa": "Chery"},
            {"Título": "Chery Tiggo 4", "Resumen - Aclaracion": "", "Menciones - Empresa": "Chery"},
            {"Título": "", "Resumen - Aclaracion": "", "Menciones - Empresa": "Chery"},
            {"Resumen - Aclaracion": "Deepal presentó el S07.", "Menciones - Empresa": "Nissan"},
        ))
        self.assertEqual(self._valores(out), [("Neutro", "Tecnológico", "Electrificación")] * 8)

    def test_chery_sin_mencion_gana_a_vocero_pero_no_a_accidentes_ni_jcl(self):
        out = aplicar(_df(
            {"Resumen - Aclaracion": "El CEO de Changan, Zhu Huarong, habló de metas.", "Menciones - Empresa": "Chery"},
            {"Título": "Accidente de tránsito en la vía al Llano", "Resumen - Aclaracion": "Un carro se volcó.",
             "Menciones - Empresa": "Chery"},
            {"Resumen - Aclaracion": "Juan Carlos López presentó el Deepal S05.", "Menciones - Empresa": "Chery"},
            {"Resumen - Aclaracion": "Deepal presentó el S07.", "Menciones - Empresa": "Chery",
             "is_duplicate": True, "Tono": "Duplicada", "Tema": "-", SUB: "-"},
        ))
        self.assertEqual(self._valores(out), [
            ("No aplica", "Changan/Deepal", "-"),
            ("No aplica", "Accidentes", "-"),
            ("No aplica", "Juan Carlos López", "-"),
            ("Duplicada", "-", "-"),
        ])


class ProyeccionesDelModeloTests(unittest.TestCase):
    """El PKL pone Proyecciones - Balances; sin vocero de la marca no vale (2026-11-22)."""
    AUTOFINANCIERA = (
        "Autofinanciera es una compañía con 55 años de trayectoria en Colombia que ofrece un modelo de ahorro "
        "programado como alternativa al crédito tradicional para adquirir vehículos, según explicó su "
        "vicepresidente, Wilman Martínez. La empresa cuenta con alianzas con marcas como Chevrolet, Renault y "
        "Kia, dispone de 42 sedes a nivel nacional y actualmente genera 800 empleos directos en el país.")

    def _fila(self, **extra):
        base = {"Resumen - Aclaracion": self.AUTOFINANCIERA, "Tono": "Positivo", "Tema": "Indefinido",
                SUB: "Proyecciones - Balances", "_subtema_alternativo": "Estadísticas - Mercado"}
        return {**base, **extra}

    def test_sin_vocero_toma_la_segunda_opcion_del_modelo(self):
        out = aplicar(_df(*[self._fila(**{"Menciones - Empresa": m}) for m in ("Chevrolet", "Renault", "Kia")]),
                      final_topic_map={"Estadísticas - Mercado": "Indefinido", "Electrificación": "Tecnológico"})
        self.assertEqual(list(zip(out["Tono"], out["Tema"], out[SUB])),
                         [("Positivo", "Indefinido", "Estadísticas - Mercado")] * 3)
        for m in ("Chevrolet", "Renault", "Kia"):
            self.assertFalse(detecta_vocero(m, "", self.AUTOFINANCIERA), m)

    def test_tema_sale_del_mapa_y_sin_alternativa_queda_mencion(self):
        out = aplicar(_df(
            self._fila(**{"Menciones - Empresa": "Kia", "_subtema_alternativo": "Electrificación"}),
            self._fila(**{"Menciones - Empresa": "Kia", "_subtema_alternativo": ""}),
            {**self._fila(**{"Menciones - Empresa": "Kia"}), SUB: "Proyecciones -Balances"},
        ), final_topic_map={"Electrificación": "Tecnológico", "Estadísticas - Mercado": "Indefinido"})
        self.assertEqual(list(zip(out["Tema"], out[SUB])), [
            ("Tecnológico", "Electrificación"), ("Indefinido", "Mención"), ("Indefinido", "Estadísticas - Mercado")])

    def test_con_vocero_de_la_marca_se_queda(self):
        resumen = "Jorge Neira, director general de Kia Colombia, presentó el balance del año."
        out = aplicar(_df(self._fila(**{"Menciones - Empresa": "Kia", "Resumen - Aclaracion": resumen})))
        self.assertEqual(out[SUB].tolist(), ["Proyecciones - Balances"])

    def test_juan_carlos_lopez_y_duplicadas_no_cambian(self):
        out = aplicar(_df(
            self._fila(**{"Menciones - Empresa": "Changan", "Resumen - Aclaracion": "Juan Carlos López habló."}),
            {**self._fila(**{"Menciones - Empresa": "Kia"}), "is_duplicate": True, "Tono": "Duplicada",
             "Tema": "-", SUB: "-"},
        ))
        self.assertEqual(list(zip(out["Tono"], out[SUB])),
                         [("Positivo", "Proyecciones - Balances"), ("Duplicada", "-")])

    def test_segunda_opcion_tema(self):
        import numpy as np
        fuente = _APP.read_text(encoding="utf-8")
        arbol = ast.parse(fuente)
        fn = next(n for n in arbol.body if isinstance(n, ast.FunctionDef) and n.name == "segunda_opcion_tema")
        ns = {"np": np, "pd": pd, "SUBTEMAS_PROYECCIONES": R["SUBTEMAS_PROYECCIONES"]}
        exec(compile(ast.Module([fn], []), str(_APP), "exec"), ns)

        class Modelo:
            classes_ = np.array(["Eventos", "Proyecciones - Balances", "Electrificación"])
            def decision_function(self, textos):
                return np.array([[0.1, 0.9, 0.3], [0.5, 0.8, 0.2]])[:len(textos)]

        out = ns["segunda_opcion_tema"](Modelo(), pd.Series(["a", "b"], index=[7, 9]))
        self.assertEqual(out.to_dict(), {7: "Electrificación", 9: "Eventos"})
        self.assertEqual(ns["segunda_opcion_tema"](object(), pd.Series(["a"])).tolist(), ["Mención"])


class ListaDeMarcasTests(unittest.TestCase):
    def test_cargo_en_varias_marcas(self):
        texto = "afirmó Cristhian Camelo, director de Mercadeo de AVATR, Deepal, NEVO y Changan Colombia."
        for marca in ("AVATR", "Deepal", "Changan"):
            self.assertTrue(detecta_vocero(marca, "", texto), marca)
        self.assertFalse(detecta_vocero("Nissan", "", texto))
        otra = "afirmó Ana Ruiz, directora de Mercadeo de AVATR, Deepal, NEVO y Changan Colombia."
        for marca in ("AVATR", "Deepal", "Changan"):
            self.assertTrue(detecta_vocero(marca, "", otra), marca)
        self.assertFalse(detecta_vocero("Nissan", "", "El CEO de Tesla y Nissan anunciaron una alianza."))

class SorteosKiaCenterIncendiosTests(unittest.TestCase):
    def _valores(self, df):
        return list(zip(df["Tono"], df["Tema"], df[SUB]))

    def test_incendios_y_llamas_son_accidentes(self):
        for t in ("Incendio en establecimiento comercial de Cartagena", "Camioneta se incendió en la autopista Norte",
                  "Bus quedó en llamas en la vía al Llano", "Hallan carro calcinado en Soacha",
                  "Siniestros viales dejan 12 muertos en el puente festivo"):
            self.assertTrue(es_accidente(t, ""), t)
            self.assertFalse(es_delito(t, "") and not es_accidente(t, ""), t)
        out = aplicar(_df({"Título": "Incendio en un parqueadero de Bogotá consumió tres carros"}))
        self.assertEqual(self._valores(out), [("No aplica", "Accidentes", "-")])

    def test_captura_por_hurto_es_orden_publico(self):
        res = ("Agentes de la Policía Nacional capturaron en el sector Juan Pablo II de Medellín a un hombre "
               "sorprendido cuando intentaba hurtar una camioneta Mazda gris, quien argumentó haberse confundido "
               "de vehículo Instituto Nacional de Medicina Legal y Ciencias Forenses")
        for tit, r in ((res, ""), ("Capturado en Medellín", res), ("", res)):
            out = aplicar(_df({"Título": tit, "Resumen - Aclaracion": r, "Menciones - Empresa": "Mazda"}))
            self.assertEqual(self._valores(out), [("No aplica", "Orden público", "-")])

    def test_hundimientos_y_socavones_son_accidentes(self):
        for t in ("Socavón en la avenida Boyacá se tragó un carro", "Hundimiento de la banca en la vía al Llano",
                  "Se hundió la calzada en la carrera Séptima"):
            self.assertTrue(es_accidente(t, ""), t)
        self.assertFalse(es_accidente("El hundimiento de las ventas de carros en octubre", ""))
        out = aplicar(_df({"Título": "Socavón en Bogotá dejó atrapada una camioneta"}))
        self.assertEqual(self._valores(out), [("No aplica", "Accidentes", "-")])

    def test_riesgo_de_incendio_no_es_accidente(self):
        for t in ("Llamado a revisión por riesgo de incendio en la batería del Kona",
                  "El EV9 trae sistema contra incendios en la batería"):
            self.assertFalse(es_accidente(t, ""), t)

    def test_robos_hurtos_atentados_son_orden_publico(self):
        for t in ("Atentado con explosivos contra un concesionario en Cali", "Hurto de camionetas en Medellín",
                  "Roban un Toyota Prado en el norte de Bogotá"):
            out = aplicar(_df({"Título": t, "Menciones - Empresa": "Toyota"}))
            self.assertEqual(self._valores(out), [("No aplica", "Orden público", "-")], t)

    def test_sorteos(self):
        for t in ("Esto podría comprar en Colombia el ganador de los $5.600 millones del Baloto",
                  "Salón del Automóvil 2026: Corferias sorteará viaje a la Fórmula 1",
                  "Resultados de la Lotería de Bogotá", "Concurso para ganarse un Kia Picanto"):
            out = aplicar(_df({"Título": t, "Menciones - Empresa": "Renault"}))
            self.assertEqual(self._valores(out), [("No aplica", "Sorteos", "-")], t)
        # En el resumen hacen falta dos palabras fuertes distintas.
        self.assertTrue(R["es_sorteo"]("Navidad en Unicentro", "Habrá un concurso y un sorteo de premios."))
        self.assertFalse(R["es_sorteo"]("Navidad en Unicentro", "Los visitantes podrán participar en un concurso."))
        for t in ("Las tarifas de parqueo suben en Bogotá", "Hay chance de que Toyota lidere el mercado"):
            self.assertFalse(R["es_sorteo"](t, ""), t)

    def test_kia_center(self):
        resumen = "Fonseca se presentó en el Kia Center de Orlando durante los Latin Grammy."
        out = aplicar(_df({"Resumen - Aclaracion": resumen, "Menciones - Empresa": "Kia"},
                          {"Resumen - Aclaracion": resumen, "Menciones - Empresa": "Toyota"},
                          {"Título": "KIA CENTER recibe el concierto", "Menciones - Empresa": "Kia"},
                          {"Resumen - Aclaracion": "Kia presentó el EV5 en Bogotá.", "Menciones - Empresa": "Kia"}))
        self.assertEqual(self._valores(out), [("No aplica", "Kia Center", "-"),
                                              ("Neutro", "Tecnológico", "Electrificación"),
                                              ("No aplica", "Kia Center", "-"),
                                              ("Neutro", "Tecnológico", "Electrificación")])

class NissanSinMencionTests(unittest.TestCase):
    def _valores(self, df):
        return list(zip(df["Tono"], df["Tema"], df[SUB]))

    def test_casos(self):
        casos = [
            ("José Clopatofsky probó la nueva camioneta en la vía a La Calera.", "José Clopatofsky"),
            ("JOSE CLOPATOSKY habla del mercado.", "José Clopatofsky"),
            ("New Holland presentó tractores en Agroexpo.", "New Holland"),
            ("Grupo Vardi abrió una vitrina en Cali.", "Grupo Vardí"),
            ("Grupo Vardí presentó a AVATR.", "Grupo Vardí"),
            ("Los sedanes pierden terreno frente a los SUV.", "Sedanes"),
            ("El sedán más vendido del mes.", "Sedanes"),
            ("Un sedan híbrido llega al país.", "Sedanes"),
            # Prioridad: Clopatofsky > New Holland > Grupo Vardí > Sedanes.
            ("Grupo Vardí exhibe un sedán.", "Grupo Vardí"),
            ("José Clopatofsky probó el sedán de New Holland.", "José Clopatofsky"),
            ("New Holland y Grupo Vardí firmaron alianza.", "New Holland"),
        ]
        out = aplicar(_df(*[{"Resumen - Aclaracion": r} for r, _ in casos]))
        self.assertEqual(self._valores(out), [("No aplica", t, "-") for _, t in casos])

    def test_si_dice_nissan_o_no_nombra_nada_no_cambia(self):
        out = aplicar(_df(
            {"Resumen - Aclaracion": "José Clopatofsky probó el Nissan Kicks."},
            {"Resumen - Aclaracion": "El Sentra es el sedán de NISSAN."},
            {"Resumen - Aclaracion": "Dinissan y Grupo Vardí abrieron vitrina."},
            {"Resumen - Aclaracion": "El mercado creció 12 % en octubre."},
            {"Resumen - Aclaracion": "Grupo Vardí presentó a AVATR.", "Menciones - Empresa": "Toyota"},
            {"Título": "", "Resumen - Aclaracion": ""},
        ))
        self.assertEqual(self._valores(out), [("Neutro", "Tecnológico", "Electrificación")] * 6)

    def test_resumen_vacio_usa_el_titulo(self):
        out = aplicar(_df({"Título": "Los sedanes resisten", "Resumen - Aclaracion": ""},
                          {"Título": "Nissan y los sedanes", "Resumen - Aclaracion": ""}))
        self.assertEqual(self._valores(out), [("No aplica", "Sedanes", "-"), ("Neutro", "Tecnológico", "Electrificación")])

    def test_accidentes_van_antes(self):
        out = aplicar(_df({"Título": "Accidente de tránsito en la vía al Llano",
                           "Resumen - Aclaracion": "Un sedán se volcó en la vía."}))
        self.assertEqual(self._valores(out), [("No aplica", "Accidentes", "-")])

class AliasMarcaTests(unittest.TestCase):
    def test_jetour_nissan_pasa_a_jetour(self):
        fuente = _APP.read_text(encoding="utf-8")
        self.assertIn("'jetour - nissan': 'Jetour'", fuente)


if __name__ == "__main__":
    unittest.main()


class PremiosSeguridadAgresionesTests(unittest.TestCase):
    """Reglas del 2026-12-14."""

    def _valores(self, out):
        return [tuple(r) for r in out[["Tono", "Tema", SUB]].values]

    def test_calificacion_ncap_alta_es_premio(self):
        res = ("Euro NCAP evaluó 12 vehículos en protección de ocupantes y usuarios vulnerables de la vía; "
               "en las pruebas de impacto los autos protegieron a los pasajeros tras un choque frontal "
               "y un accidente lateral.")
        for tit, r in (("Euro NCAP calificó con 5 estrellas de seguridad a 12 vehículos", ""),
                       ("Euro NCAP calificó con 5 estrellas de seguridad a 12 vehículos", res),
                       ("Nissan Kicks logra cinco estrellas en Latin NCAP", ""),
                       ("Resultados de seguridad", "El Chery Tiggo 8 obtuvo la máxima calificación de Euro NCAP.")):
            out = aplicar(_df({"Título": tit, "Resumen - Aclaracion": r, "Tono": "No aplica",
                               "Tema": "Accidentes", SUB: "-"}),
                          {"Premios y Reconocimientos": "Human"})
            self.assertEqual(self._valores(out), [("Positivo", "Human", "Premios y Reconocimientos")], tit)

    def test_ncap_con_nota_baja_no_es_premio(self):
        self.assertFalse(R["es_premio_seguridad"]("Latin NCAP: cero estrellas para el sedán", ""))
        self.assertFalse(R["es_premio_seguridad"]("Nissan Kicks recibe 5 estrellas de sus clientes", ""))

    def test_agresion_es_orden_publico(self):
        for tit in ("Investigan brutal agresión contra motociclista tras incidente de tránsito en el occidente de Bogotá",
                    "Conductor fue agredido por un motociclista en la Calle 80",
                    "Riña tras choque simple terminó con un herido"):
            out = aplicar(_df({"Título": tit}))
            self.assertIn(self._valores(out)[0][1], ("Orden público", "Accidentes"), tit)
        out = aplicar(_df({"Título": "Investigan brutal agresión contra motociclista tras incidente de tránsito "
                                     "en el occidente de Bogotá"}))
        self.assertEqual(self._valores(out), [("No aplica", "Orden público", "-")])

    def test_diseno_agresivo_no_es_agresion(self):
        self.assertFalse(es_delito("Nuevo Nissan Frontier con diseño agresivo", ""))


class ExtractoMarcaTests(unittest.TestCase):
    """Regla del 2026-12-14: el resumen es lo que la nota dice de la marca de la fila."""

    CUERPO = (
        "Wall Street cerró la semana con alzas impulsadas por los semiconductores. El S&P 500 subió 1,2% "
        "y el Nasdaq 2,1%, mientras los inversionistas esperaban el dato de inflación.\n"
        "Broadcom saltó 8,7% el viernes por sus resultados trimestrales, Micron 6,6%, AMD 3,1% y Nvidia 1,6%. "
        "Tesla perdió 14,97% en la semana, 12% de ellos el lunes, cuando se rompieron las conversaciones para "
        "fusionarse con SpaceX por diferencias sobre la valoración. Warsh dijo esta semana que no sigue de "
        "cerca la bolsa. El dólar se debilitó frente al euro. Los bonos del Tesoro a diez años bajaron al 4,1%. "
        "El oro tocó máximos y la plata subió 3%. Analistas esperan volatilidad la próxima semana."
    )

    def test_toma_la_frase_de_la_marca_y_sus_vecinas(self):
        ex = R["extracto_marca"](self.CUERPO, "Tesla")
        self.assertTrue(ex.startswith("Broadcom saltó"), ex)
        self.assertIn("Tesla perdió 14,97%", ex)
        self.assertTrue(ex.endswith("no sigue de cerca la bolsa."), ex)
        self.assertNotIn("Wall Street", ex)
        self.assertNotIn("oro", ex)

    def test_sin_mencion_o_texto_corto_queda_completo(self):
        self.assertEqual(R["extracto_marca"](self.CUERPO, "Nissan"), self.CUERPO)
        corto = "Tesla y Nissan bajaron en bolsa."
        self.assertEqual(R["extracto_marca"](corto, "Tesla"), corto)
        self.assertEqual(R["extracto_marca"](self.CUERPO, ""), self.CUERPO)

    def test_alias_y_modelos(self):
        cuerpo = self.CUERPO + " Por otra parte, el Tiggo 7 de Cherry llegó a Colombia con nuevo precio."
        self.assertIn("Tiggo 7", R["extracto_marca"](cuerpo, "Chery"))
        cuerpo = self.CUERPO + " Dinissan abrió una vitrina en Cali."
        self.assertIn("Dinissan abrió", R["extracto_marca"](cuerpo, "Nissan"))

    def test_transcripcion_larga_se_recorta_alrededor(self):
        radio = "y en otras noticias " * 80 + "la marca Chery presentó el Tiggo 4 en Bogotá " + "y el clima " * 80
        ex = R["extracto_marca"](radio, "Chery")
        self.assertIn("Chery presentó el Tiggo 4", ex)
        self.assertLess(len(ex), 800)

    def test_extracto_con_accidente_o_crimen_sigue_en_su_tema(self):
        # Casos de la base Competencia del 14 dic. 2026, ya recortados al extracto de la marca.
        self.assertTrue(es_accidente("Identificaron a la mujer que murió tras chocar en un Tesla", ""))
        self.assertTrue(es_accidente("Médica veterinaria falleció tras estrellarse en su Tesla", ""))
        self.assertTrue(es_accidente("Identificaron a la mujer", (
            "La veterinaria, de 33 años, perdió el control del vehículo Tesla y terminó chocando contra un muro, "
            "un poste y un árbol en El Poblado, donde murió.")))
        self.assertTrue(es_accidente("Noticias del 9 de diciembre", (
            "Fuerte choque de un Tesla contra un muro en El Poblado de Medellín dejó una persona muerta.")))
        self.assertTrue(es_delito("Sábado de triple muerte", (
            "El crimen se registró hacia las 11:13 p.m. La víctima descendió de un Kia Picanto gris y un hombre "
            "bajó del mismo vehículo y le disparó por la espalda. La mujer registraba anotaciones por estafa.")))

    def test_biografia_con_grave_accidente_no_es_accidente(self):
        self.assertFalse(es_accidente("Un hombre en casa: qué pasó con sus actores", (
            "Desde 1993, tras un grave accidente automovilístico en Francia, su carrera como actor se limitó. "
            "Murió de cáncer en 2025.")))

    def test_nota_economica_larga_no_es_orden_publico_para_tesla(self):
        relleno = " ".join(f"El indicador {i} subió en la semana según los analistas." for i in range(40))
        cuerpo = (relleno + " Dos detenidos por el hurto de un banco en Ohio. " + relleno
                  + " Tesla perdió 14,97% en la semana, cuando se rompieron las conversaciones con SpaceX. " + relleno)
        ex = R["extracto_marca"](cuerpo, "Tesla")
        self.assertIn("Tesla perdió", ex)
        self.assertFalse(es_delito("Resumen Económico de la Semana", ex))
        self.assertTrue(es_delito("Resumen Económico de la Semana", cuerpo))  # con el texto completo sí caía

    def test_la_persona_de_la_marca_va_primero(self):
        # Nota 62489841 (14 dic. 2026): la cita del vocero quedaba al final o se cortaba.
        relleno = " ".join(f"Zeekr entregó el lote {i} de vehículos en Asia durante el año." for i in range(40))
        cuerpo = (relleno + " «Para Colombia, esto significa respaldo real», señaló José Luis Porras, "
                  "Brand Manager de Zeekr en Colombia. " + relleno)
        ex = R["extracto_marca"](cuerpo, "Zeekr", R["preparar_voceros"]())
        self.assertIn("José Luis Porras", ex[:300])
        self.assertTrue(detecta_vocero("zeekr", "", ex))
        # Sin voceros no hay prioridad: la cita queda fuera del tope de caracteres.
        self.assertNotIn("José Luis Porras", R["extracto_marca"](cuerpo, "Zeekr"))


class ContenidoRelacionadoTests(unittest.TestCase):
    """Regla del 2026-12-14: Tono en naranja si la marca solo sale en contenido de otra noticia."""

    def _motivo(self, titulo, cuerpo, marca="Tesla"):
        return R["posible_contenido_relacionado"](titulo, cuerpo, marca)

    def test_lea_tambien_y_relacionado(self):
        cuerpo = "Cuatro ladrones fueron capturados en Fontibón.\nRELACIONADO\nDenuncian robo a un Tesla en La Macarena\nLa Policía sigue."
        self.assertEqual(self._motivo("Así cayeron cuatro ladrones en Fontibón", cuerpo), "lea")
        cuerpo = "El metro avanza. Lea también: Tesla rebaja el precio de sus carros en Colombia. La obra sigue."
        self.assertEqual(self._motivo("Metro de Bogotá", cuerpo), "lea")

    def test_vineta_y_titular_suelto(self):
        # Viñetas de un boletín de titulares en internet: sí aplican (2026-12-14).
        cuerpo = "*Ministro lanzó duro mensaje.\n*Fuerte choque de un Tesla contra un muro en El Poblado.\n*Otra cosa."
        self.assertIsNone(self._motivo("Noticias del 9 de diciembre", cuerpo))
        cuerpo = "*Ministro lanzó duro mensaje.\n*Tesla de Elon Musk en apuros por la competencia de Suzuki en autos voladores\n*Otra cosa."
        self.assertIsNone(self._motivo("Noticias del 12 de diciembre", cuerpo))
        cuerpo = ("Las pymes buscan talento en IA fuera del país.\n"
                  "SpaceX y Tesla frenan sus planes de fusión por desacuerdos en la valoración\n"
                  "La disposición a contratar en otros países aumenta.")
        self.assertEqual(self._motivo("Pymes en Colombia enfrentan dificultades", cuerpo), "titular")

    def test_nota_de_la_marca_no_se_marca(self):
        cuerpo = "Tesla perdió 14,97% en la semana, cuando se rompieron las conversaciones con SpaceX."
        self.assertIsNone(self._motivo("Resumen Económico de la Semana", cuerpo))
        self.assertIsNone(self._motivo("Tesla rebaja precios", "Lea también: Tesla rebaja el precio de sus carros"))
        cuerpo = "La marca presentó su SUV.\nLea también: Tesla rebaja precios\nTesla dijo que venderá 10.000 carros en Colombia este año."
        self.assertIsNone(self._motivo("Nueva SUV eléctrica", cuerpo))

    def test_pie_de_foto_no_se_marca(self):
        # Nota 62450625 (14 dic. 2026): pie de foto al final, sí aplica.
        cuerpo = "El cristal fijo de la ventanilla trasera tiene una razón.\nKia Seltos 1.6 T-GDi 180 CV Drive, prueba"
        self.assertIsNone(self._motivo("El pequeño cristal fijo de la ventanilla", cuerpo, "Kia"))

    def test_boletin_y_radio_tv_no_se_marcan(self):
        # Regla del 2026-12-14: un boletín de titulares sin la marca en el título sí aplica.
        cuerpo = "Hoy en titulares: Tesla y SpaceX cancelan su fusión, según fuentes de la compañía."
        self.assertIsNone(self._motivo("Noticias 60 Segundos FM", cuerpo))
        df = pd.DataFrame([{"Título": "Titulares", "Menciones - Empresa": "Tesla", "is_duplicate": False,
                            "Tipo de Medio": medio, R["COL_CUERPO"]:
                            "Rescatado un niño en Bogotá.\n12.Falleció conductora de vehículo eléctrico Tesla en accidente en el barrio El Poblado\n13.Bucaramanga clasificó."}
                           for medio in ("Radio", "Televisión", "Internet")])
        self.assertEqual(list(R["marcar_contenido_relacionado"](df)[R["COL_RELACIONADO"]] != ""), [False, False, True])


class ComparacionMarcasTests(unittest.TestCase):
    """Regla del 2026-12-14: en una comparación, Positivo para la que gana y Neutro para la que pierde."""

    def test_titulo_hyundai_supera_a_nissan(self):
        tit = "Hyundai Ioniq 5 supera en maletero a Nissan Ariya"
        out = aplicar(_df({"Título": tit, "Menciones - Empresa": "Hyundai", "Tono": "Neutro"},
                          {"Título": tit, "Menciones - Empresa": "Nissan", "Tono": "Negativo"}))
        self.assertEqual(list(out["Tono"]), ["Positivo", "Neutro"])
        self.assertEqual(list(out[SUB]), ["Electrificación", "Electrificación"])  # Tema y Subtema no cambian

    def test_pasiva_y_quedar_por_debajo(self):
        tc = R["tono_comparacion"]
        self.assertEqual(tc("Nissan", "Nissan Ariya es superado por el Hyundai Ioniq 5", ""), "Neutro")
        self.assertEqual(tc("Toyota", "Toyota queda por debajo de BYD en ventas", ""), "Neutro")
        self.assertEqual(tc("BYD", "Toyota queda por debajo de BYD en ventas", ""), "Positivo")
        self.assertEqual(tc("Volvo", "Xpeng GX supera la marca de desnivel del Volvo XC70", ""), "Neutro")

    def test_sin_otra_marca_no_es_comparacion(self):
        tc = R["tono_comparacion"]
        self.assertIsNone(tc("Hyundai", "Hyundai supera las expectativas de ventas en Colombia", ""))
        self.assertIsNone(tc("Kia", "Kia Sportage vs. Nissan Qashqai: cuál es mejor", ""))

    def test_no_aplica_no_se_toca(self):
        tit = "Choque: un Hyundai supera en velocidad a un Nissan y deja dos heridos"
        out = aplicar(_df({"Título": tit, "Menciones - Empresa": "Nissan"}))
        self.assertEqual(out["Tono"].iloc[0], "No aplica")


class BaseRevisada7al13DicTests(unittest.TestCase):
    """Lo aprendido de la base revisada del 7 al 13 de diciembre de 2026."""

    def _valores(self, out):
        return [tuple(r) for r in out[["Tono", "Tema", SUB]].values]

    def test_menciones_que_no_son_la_marca(self):
        casos = [
            ("MG", "Dos menores intoxicados con fósforo blanco",
             "La dosis letal es de un miligramo por kilo, y estos productos traen hasta 20, 40, 60 u 80 mg.", "Miligramos"),
            ("MG", "Balance de la noche de velitas", "El mayor general Juan Pérez, comandante de la Policía, entregó el balance.",
             "Mayor General"),
            ("Volvo", "'Un hombre en casa': qué pasó con sus actores",
             "Tras un grave accidente su carrera se limitó y se volvó en la escritura.", "Volvó"),
            ("Tesla", "Nikola Tesla - TuRa Harksheide", "Este encuentro no fue visitado por ningún otro usuario.", "Nikola Tesla"),
        ]
        for marca, tit, res, tema in casos:
            out = aplicar(_df({"Título": tit, "Resumen - Aclaracion": res, "Menciones - Empresa": marca}))
            self.assertEqual(self._valores(out), [("No aplica", tema, "-")], tema)

    def test_la_marca_de_verdad_no_cae(self):
        self.assertIsNone(R["tema_no_es_la_marca"]("MG", "MG ZS EV llega a Colombia", "El carro tiene 400 km de autonomía."))
        self.assertIsNone(R["tema_no_es_la_marca"]("Volvo", "Volvo XC60 2027", "Volvo volvió a vender más en Colombia."))
        self.assertIsNone(R["tema_no_es_la_marca"]("Tesla", "20 disputas legendarias",
                                                   "Westinghouse licenció patentes del inventor Nikola Tesla."))

    def test_orden_publico_ataque_y_carro_bomba(self):
        for tit in ("Joven atacado con un destornillador en la cabeza en Lebrija",
                    "Falsa alarma por sospecha de carro bomba obliga a evacuar un hotel"):
            self.assertTrue(es_delito(tit, ""), tit)

    def test_accidente_en_la_frase_de_la_marca(self):
        res = ("Rescatado en Bogotá un niño. 12.Falleció conductora de vehículo eléctrico Tesla en accidente en "
               "el barrio El Poblado. 13.Bucaramanga se clasificó a la final.")
        out = aplicar(_df({"Título": "Titulares", "Resumen - Aclaracion": res, "Menciones - Empresa": "Tesla"}))
        self.assertEqual(self._valores(out), [("No aplica", "Accidentes", "-")])
        self.assertFalse(R["accidente_en_frase_de_marca"]("Volvo", "Volvo busca reducir los heridos en accidentes."))

    def test_relacionado_no_va_a_accidentes(self):
        cuerpo = ("La Policía busca al conductor de la buseta.\nLEA TAMBIÉN\n"
                  "Grave accidente de un Tesla en Medellín deja una mujer muerta y un hombre herido\nEl caso sigue.")
        out = aplicar(_df({"Título": "Presidente de Fenalco habló sobre el salario mínimo", "Resumen - Aclaracion": cuerpo,
                           "Menciones - Empresa": "Tesla", "Tipo de Medio": "Internet", R["COL_CUERPO"]: cuerpo}))
        self.assertNotEqual(out["Tono"].iloc[0], "No aplica")

    def test_nissan_en_radio_es_activacion(self):
        out = aplicar(_df({"Título": "Leemos las opiniones de los oyentes", "Menciones - Empresa": "Nissan",
                           "Tipo de Medio": "Radio", "Tono": "Neutro", "Tema": "Indefinido", SUB: "Deportes"}),
                      {"Activaciones locales de marca": "Indefinido"})
        self.assertEqual(self._valores(out), [("Positivo", "Indefinido", "Activaciones locales de marca")])
