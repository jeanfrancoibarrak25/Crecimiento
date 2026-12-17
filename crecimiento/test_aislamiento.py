"""Pruebas contra la mezcla de datos.  Ejecutar:  python -m pytest -q"""
import copy
import io
import re

import numpy as np
import pandas as pd
import pytest

import aislamiento as ais
import informes
import lectura
import modelo


def otra(**cambios):
    """Empresa ficticia con datos propios, sin relación con el ejemplo."""
    rng = np.random.default_rng(7)
    f = pd.bdate_range("2021-01-04", "2025-12-30")
    m = rng.normal(0.0003, 0.008, len(f))
    a = 0.9 * m + rng.normal(0, 0.01, len(f))
    serie = lambda v, p: pd.DataFrame({"Fecha": f, "Precio": p * np.cumprod(1 + v), "Var": v})
    pat = [500123.0 * 1.06 ** i for i in range(9)]
    fin = pd.DataFrame({"Año": range(2017, 2026), "Patrimonio": pat, "Ganancia": [np.nan] + [p * 0.11 for p in pat[1:]],
                        "Dividendos": [np.nan] + [p * (0.03 + 0.002 * (i % 3)) for i, p in enumerate(pat[1:])]})
    b = dict(fin=fin, cuentas=dict(deuda_c=80111.0, deuda_nc=210222.0, costos_fin=15333.0, gan_ai=120444.0, impuesto=35555.0), rf=0.065, gnom=0.055,
             accion=serie(a, 20), indice=serie(m, 1000), empresa="Andina Ficticia", indice_nombre="S&P/BVL Peru General", pais_empresa="Perú", pais_indice="Perú",
             moneda="Soles", unidad="Miles")
    return modelo.Entrada(**{**b, **cambios})


def texto(r):
    return "\n".join(ais._textos([x for t, x in informes._contenido(r) if t != "img"]))


def punto7(r):
    t = texto(r)
    return t[t.index("7. Advertencia"):t.index("8. Conclusión")]


def test_informe_limpio_en_los_tres_formatos():
    from docx import Document
    import openpyxl
    import pdfplumber
    p = ais.generar(otra())
    d = Document(io.BytesIO(p.word))
    w = "\n".join([q.text for q in d.paragraphs] + [c.text for t in d.tables for f in t.rows for c in f.cells])
    with pdfplumber.open(io.BytesIO(p.pdf)) as z:
        f = "\n".join(q.extract_text() for q in z.pages)
    b = openpyxl.load_workbook(io.BytesIO(p.excel), data_only=True)
    x = "\n".join(str(c.value) for h in b for fila in h.iter_rows() for c in fila if c.value is not None)
    for t in (w, f, x):
        assert "Andina Ficticia" in t and not re.search(r"arauco|excel base|\bnan\b|n\. d\.|None|indeterminad", t, re.I)


def test_punto7_determinista_y_con_filas_fijas():
    a, b = ais.generar(otra()).resultado, ais.generar(otra()).resultado
    assert punto7(a) == punto7(b)
    assert len(a.control) == 11 and all(all(c) for c in a.control)


def test_calcular_el_ejemplo_antes_no_altera_a_la_empresa():
    antes = punto7(ais.generar(otra()).resultado)
    d = ais.demo()
    ais.generar(modelo.Entrada(fin=d["fin"], cuentas=d["cuentas"], accion=d["accion"], indice=d["indice"], es_demo=True, **d["param"]))
    assert punto7(ais.generar(otra()).resultado) == antes


@pytest.mark.parametrize("campo,frase", [("accion", "precios de la acción"), ("indice", "precios del índice"), ("cuentas", "Costos financieros"), ("fin", "Patrimonio de")])
def test_bloquea_residuos_del_ejemplo(campo, frase):
    with pytest.raises(ais.EntradaInvalida) as ex:
        ais.generar(otra(**{campo: copy.deepcopy(ais.demo()[campo])}))
    assert frase in str(ex.value) and "Parque Arauco" in str(ex.value)


def test_el_indice_chileno_si_vale_para_otra_empresa_chilena():
    e = otra(indice=ais.demo()["indice"], pais_empresa="Chile", pais_indice="Chile", indice_nombre="IPSA")
    assert ais.validar(e) == []


@pytest.mark.parametrize("campo", ["empresa", "indice_nombre", "pais_empresa", "pais_indice", "moneda", "unidad"])
def test_campo_vacio_se_pide_y_no_se_rellena(campo):
    with pytest.raises(ais.EntradaInvalida, match="Falta"):
        ais.generar(otra(**{campo: " "}))


def test_dato_faltante_se_nombra_en_el_punto7():
    c = {**otra().cuentas, "costos_fin": np.nan, "impuesto": 0.0}
    t = punto7(ais.generar(otra(cuentas=c)).resultado)
    assert "Sin dato, calculado como 0: Costos financieros" in t and "Faltan partidas del último año" in t
    assert "Partidas en cero. Gasto por impuestos" in t


def test_plantilla_vacia_no_trae_valores_de_nadie():
    r = lectura.leer_excel(lectura.plantilla())
    assert r["param"] == {} and r["fin"].empty and all(pd.isna(v) for v in r["cuentas"].values()) and r["accion"] is None


def test_el_ejemplo_conserva_sus_cifras():
    d = ais.demo()
    r = ais.generar(modelo.Entrada(fin=d["fin"], cuentas=d["cuentas"], accion=d["accion"], indice=d["indice"], es_demo=True, **d["param"])).resultado
    assert r.g["g1"] == pytest.approx(0.0380059637983036) and r.g["gT"] == pytest.approx(0.0361837192801872)
    assert texto(r).startswith("EJEMPLO")
