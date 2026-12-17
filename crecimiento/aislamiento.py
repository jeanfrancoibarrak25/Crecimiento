"""Frontera entre el ejemplo de demostración y la empresa activa.

Único camino para producir un informe:  generar(entrada) = validar -> calcular -> revisar -> exportar.
Si algo falta o proviene del ejemplo, no hay informe: se lanza EntradaInvalida con la lista de motivos.
"""
from __future__ import annotations

import re
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path

import numpy as np
import pandas as pd

import informes
import lectura
import modelo
from modelo import COLS_FIN, CUENTAS, DatosInsuficientes, Entrada, Resultado

EJEMPLO = Path(__file__).parent / "datos_ejemplo.xlsx"
NOMBRE_DEMO = re.compile(r"parque\s+arauco|\bparauco\b", re.I)
INDETERMINADO = re.compile(r"\bnan\b|\bNone\b|\bNaT\b|\binf\b|\bn\. d\.|indeterminad|undefined|\{\w*\}|: (?=·|$)")


class EntradaInvalida(DatosInsuficientes):
    def __init__(self, motivos):
        self.motivos = list(motivos)
        super().__init__(" ".join(self.motivos))


@dataclass
class Paquete:
    resultado: Resultado
    word: bytes
    pdf: bytes
    excel: bytes


@lru_cache(maxsize=1)
def demo():
    return lectura.leer_excel(EJEMPLO.read_bytes())


def _serie_igual(a, b):
    """Parte de las fechas comunes en que ambos precios son idénticos."""
    if a is None or b is None or not len(a):
        return 0.0
    j = a[["Fecha", "Precio"]].merge(b[["Fecha", "Precio"]], on="Fecha").dropna()
    return float(np.isclose(j["Precio_x"], j["Precio_y"], rtol=1e-9).mean()) if len(j) >= 20 else 0.0


def residuos_demo(e: Entrada):
    """Datos de la entrada que son idénticos a los del ejemplo. Vacío si la empresa es la del ejemplo."""
    if e.es_demo or NOMBRE_DEMO.search(e.empresa or ""):
        return []
    d, res = demo(), []
    # Cifras de 6 o más dígitos: una coincidencia exacta no es casual
    mia, suya = e.fin.copy(), d["fin"].set_index("Año")
    mia["Año"] = pd.to_numeric(mia["Año"], errors="coerce")
    mia = mia.dropna(subset=["Año"]).drop_duplicates("Año").set_index("Año")
    for c in COLS_FIN[1:]:
        v = pd.to_numeric(mia[c], errors="coerce").astype(float)
        ig = [int(a) for a in v.index if a in suya.index and abs(v[a]) >= 1e5 and v[a] == float(suya.at[a, c] or 0)]
        if ig:
            res.append(f"{c} de {', '.join(map(str, ig))} (pestaña 2)")
    for k, nom in CUENTAS.items():
        v, w = e.cuentas.get(k), d["cuentas"].get(k)
        if v is not None and pd.notna(v) and abs(v) >= 1e5 and float(v) == float(w):
            res.append(f"{nom} (pestaña 2)")
    if _serie_igual(e.accion, d["accion"]) > 0.5:
        res.append("precios de la acción (pestaña 3)")
    if e.pais_empresa != "Chile" and _serie_igual(e.indice, d["indice"]) > 0.5:
        res.append("precios del índice, que es chileno (pestaña 3)")
    p = d["param"]
    if e.pais_empresa != "Chile" and e.rf is not None and e.gnom is not None and np.isclose(e.rf, p["rf"]) and np.isclose(e.gnom, p["gnom"]):
        res.append("Rf y crecimiento nominal, que son de Chile (pestaña 1)")
    return res


def validar(e: Entrada):
    """Motivos que impiden calcular. Cada uno dice qué falta y dónde se corrige."""
    m = []
    for v, nom in ((e.empresa, "el nombre de la empresa"), (e.indice_nombre, "el nombre del índice bursátil"),
                   (e.pais_empresa, "el país de la empresa"), (e.pais_indice, "el país del índice"), (e.moneda, "la moneda"), (e.unidad, "la unidad de las cifras")):
        if not (v or "").strip():
            m.append(f"Falta {nom} (pestaña 1).")
    for v, nom in ((e.rf, "la tasa libre de riesgo Rf"), (e.gnom, "el crecimiento nominal del país")):
        if v is None or not np.isfinite(v):
            m.append(f"Falta {nom} (pestaña 1).")
    res = residuos_demo(e)
    if res:
        m.append(f"Estos datos son del ejemplo Parque Arauco, no de {(e.empresa or '').strip() or 'su empresa'}: " + "; ".join(res) + ". Reemplácelos o déjelos vacíos.")
    return m


def _textos(x):
    if isinstance(x, str):
        yield x
    elif isinstance(x, (list, tuple)):
        for y in x:
            yield from _textos(y)


def revisar(r: Resultado, autor=""):
    """Última barrera: recorre todo el texto del informe antes de exportarlo."""
    m, sec = [], "Encabezado"
    libre = [t for t in (r.entrada.empresa, r.entrada.indice_nombre, autor) if t]
    demo_ok = r.entrada.es_demo or NOMBRE_DEMO.search(r.entrada.empresa)
    for tipo, x in informes._contenido(r, autor):
        if tipo == "h":
            sec = x
        for t in _textos(x):
            if not demo_ok and NOMBRE_DEMO.search(t):
                m.append(f"«{sec}» menciona al ejemplo Parque Arauco.")
            for q in libre:            # lo que escribió el usuario no se juzga
                t = t.replace(q, "X")
            if INDETERMINADO.search(t):
                m.append(f"«{sec}» tiene un valor sin resolver: {t[:90]}")
    return list(dict.fromkeys(m))


def generar(e: Entrada, autor="") -> Paquete:
    m = validar(e)
    if m:
        raise EntradaInvalida(m)
    r = modelo.ejecutar_bucle(e)
    m = revisar(r, autor)
    if m:
        raise EntradaInvalida(["El informe no se exportó."] + m)
    return Paquete(r, informes.informe_word(r, autor), informes.informe_pdf(r, autor), informes.informe_excel(r, autor))
