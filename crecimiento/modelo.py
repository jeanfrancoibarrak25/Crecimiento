"""Motor del modelo: auditoría, tasa interna g, regresiones, CAPM/WACC y valor terminal.

Replica "Dashboard Crecimiento Tasa g.xlsx" y lo ejecuta en un bucle de hasta 3 vueltas
(pasada 1 auditoría -> pasada 2 cálculo -> pasada 3 verificación).
"""
from __future__ import annotations

import copy
import math
from dataclasses import dataclass, field

import numpy as np
import pandas as pd

COLS_FIN = ["Año", "Patrimonio", "Ganancia", "Dividendos"]
CUENTAS = {
    "deuda_c": "Otros pasivos financieros corrientes",
    "deuda_nc": "Otros pasivos financieros no corrientes",
    "costos_fin": "Costos financieros",
    "gan_ai": "Ganancia (pérdida) antes de impuestos",
    "impuesto": "Gasto por impuestos a las ganancias",
}
METODOS = {"excel": "Réplica exacta del Excel", "promedio": "Patrimonio promedio corregido"}
PROYECCIONES = 5
LIMITE_DIARIO = 0.10       # variación diaria que se considera atípica
PAISES = ["Chile", "Perú", "México", "Colombia", "Brasil", "Argentina", "Estados Unidos", "España", "Otro"]
# El orden importa: "S&P IPSA" es chileno, aunque contenga "S&P"
CLAVES_PAIS = [
    ("Chile", ["IPSA", "IGPA", "CHILE"]), ("Perú", ["BVL", "SPBL", "LIMA", "PERU", "PERÚ", "IGBVL"]),
    ("Brasil", ["BOVESPA", "IBOV", "BRASIL", "BRAZIL"]), ("Colombia", ["COLCAP", "COLOMBIA"]),
    ("Argentina", ["MERVAL", "ARGENTINA"]), ("México", ["BMV", "MXX", "MEXBOL", "IPC", "MEXICO", "MÉXICO"]),
    ("España", ["IBEX", "ESPAÑA", "SPAIN"]),
    ("Estados Unidos", ["S&P 500", "S_P_500", "SP500", "SPX", "NASDAQ", "DOW JONES"]),
]


class DatosInsuficientes(ValueError):
    """Falta información sin la cual el modelo no puede calcularse."""


@dataclass
class Entrada:
    fin: pd.DataFrame                         # Año, Patrimonio, Ganancia, Dividendos
    cuentas: dict                             # claves de CUENTAS
    rf: float
    gnom: float
    accion: pd.DataFrame | None = None        # Fecha, Precio, Var (decimal)
    indice: pd.DataFrame | None = None
    empresa: str = ""                         # sin valores por defecto: si falta, se pide
    indice_nombre: str = ""
    pais_empresa: str = ""
    pais_indice: str = ""
    moneda: str = ""
    unidad: str = ""
    anios_rm: float = 0.0                     # 0 = calcular con las fechas
    metodo: str = "excel"
    suavizar: object = "auto"                 # "auto", "no" o lista de años
    rm_manual: float | None = None
    beta_manual: float | None = None
    pdfs: list = field(default_factory=list)  # fichas devueltas por lectura.leer_pdf
    es_demo: bool = False                     # solo el ejemplo incluido en la app
    sin_dato: tuple | None = None             # cuentas vacías (distinto de un cero escrito)


@dataclass
class Aviso:
    nivel: str      # Alta, Media, Baja
    tema: str
    detalle: str
    efecto: str = ""


@dataclass
class Resultado:
    entrada: Entrada
    avisos: list
    correcciones: list
    bitacora: list
    verificaciones: list
    tabla: pd.DataFrame
    modelos: pd.DataFrame
    extrap: pd.DataFrame
    vt: dict
    g: dict
    escenarios: dict
    fiabilidad: str = ""
    control: list = field(default_factory=list)   # 7.1: [dato, estado, detalle]
    comparacion: pd.DataFrame | None = None
    sensibilidad: pd.DataFrame | None = None
    analisis: list = field(default_factory=list)


def pct(x, d=2):
    return "n. d." if x is None or not np.isfinite(x) else f"{x * 100:.{d}f} %"


def detectar_pais(texto):
    t = (texto or "").upper()
    for pais, claves in CLAVES_PAIS:
        if any(c in t for c in claves):
            return pais
    return None


# ----------------------------------------------------------------- PASADA 1
def _auditar_bolsa(df, nombre, avisos, corr):
    if df is None or df.empty:
        avisos.append(Aviso("Alta", f"Falta la tabla de {nombre}".replace("de el ", "del "), "No se recibió la serie de precios.",
                            "Rm y Beta no salen de datos de mercado; dependen de los valores escritos a mano."))
        return None
    d = df.copy()
    sin_fecha = int(d["Fecha"].isna().sum())
    if sin_fecha:
        avisos.append(Aviso("Media", f"Fechas ilegibles en {nombre}", f"{sin_fecha} filas sin fecha válida.", "Se excluyeron."))
        corr.append(f"{nombre}: se excluyeron {sin_fecha} filas sin fecha.")
        d = d[d["Fecha"].notna()]
    dup = int(d["Fecha"].duplicated().sum())
    if dup:
        avisos.append(Aviso("Media", f"Fechas repetidas en {nombre}", f"{dup} filas duplicadas.", "Se conservó la primera de cada fecha."))
        corr.append(f"{nombre}: se quitaron {dup} fechas repetidas.")
        d = d.drop_duplicates("Fecha")
    d = d.sort_values("Fecha", ascending=False).reset_index(drop=True)
    malos = d["Precio"].notna() & (d["Precio"] <= 0)
    if malos.any():
        avisos.append(Aviso("Alta", f"Precios ilógicos en {nombre}", f"{int(malos.sum())} precios negativos o en cero.", "Se excluyeron; revise la fuente."))
        corr.append(f"{nombre}: se excluyeron {int(malos.sum())} precios negativos o en cero.")
        d = d[~malos].reset_index(drop=True)
    calc = d["Precio"] / d["Precio"].shift(-1) - 1
    falta = d["Var"].isna() & calc.notna()
    if falta.any():
        avisos.append(Aviso("Media", f"Variaciones faltantes en {nombre}", f"{int(falta.sum())} días sin «Change %».", "Se calcularon con los precios."))
        corr.append(f"{nombre}: {int(falta.sum())} variaciones calculadas desde el precio.")
        d.loc[falta, "Var"] = calc[falta]
    sin_var = d["Var"].isna()
    if sin_var.any():
        d = d[~sin_var].reset_index(drop=True)
        calc = d["Precio"] / d["Precio"].shift(-1) - 1
    if len(d) < 30:
        avisos.append(Aviso("Alta", f"Muy pocos datos de {nombre}", f"Solo {len(d)} días válidos.", "Beta y Rm no son representativos."))
    # Tolerancia: redondeo de la variación (2 decimales de %) y del precio publicado
    tol = 0.0006 + 0.011 / d["Precio"]
    dif = (calc - d["Var"]).abs() > tol
    if dif.any():
        ej = ", ".join(x.strftime("%d/%m/%Y") for x in d.loc[dif, "Fecha"].head(3))
        avisos.append(Aviso("Alta" if dif.sum() > 5 else "Media", f"«Change %» no cuadra con el precio en {nombre}",
                            f"{int(dif.sum())} días con diferencia (p. ej. {ej}).",
                            "Posible alteración, días faltantes o ajuste por dividendos. Se usó la variación reportada."))
    ext = d["Var"].abs() > LIMITE_DIARIO
    if ext.any():
        ej = "; ".join(f"{f:%d/%m/%Y}: {v * 100:+.2f} %" for f, v in d.loc[ext, ["Fecha", "Var"]].head(4).itertuples(index=False))
        avisos.append(Aviso("Baja" if ext.sum() <= 5 else "Media", f"Variaciones extremas en {nombre}",
                            f"Días que superan ±{LIMITE_DIARIO * 100:.0f} %: {int(ext.sum())} ({ej}).", "Se mantienen en el cálculo; influyen en Beta."))
    if len(d) > 1:
        hueco = int((-d["Fecha"].diff().dt.days).max())
        if hueco > 12:
            avisos.append(Aviso("Media", f"Brecha temporal en {nombre}", f"Hay {hueco} días seguidos sin cotización.", "El retorno anualizado puede distorsionarse."))
    return d


def _auditar_finanzas(e, avisos, corr):
    f = e.fin.copy()
    for c in COLS_FIN:
        f[c] = pd.to_numeric(f[c], errors="coerce").astype(float)
    f = f.dropna(subset=["Año"])
    f["Año"] = f["Año"].astype(int)
    f = f[f[COLS_FIN[1:]].notna().any(axis=1)]
    if f["Año"].duplicated().any():
        avisos.append(Aviso("Alta", "Años repetidos", "Hay años duplicados en la tabla financiera.", "Se usó la primera fila de cada año."))
        corr.append("Finanzas: se quitaron años repetidos.")
        f = f.drop_duplicates("Año")
    f = f.sort_values("Año").reset_index(drop=True)
    if len(f) < 3:
        raise DatosInsuficientes("Se necesitan al menos 3 años con patrimonio, ganancia y dividendos.")
    # Brechas: años inexistentes -> interpolación lineal
    todos = list(range(int(f["Año"].min()), int(f["Año"].max()) + 1))
    huecos = sorted(set(todos) - set(f["Año"]))
    if len(todos) > 60:
        raise DatosInsuficientes("Los años de la tabla financiera no son válidos.")
    f = f.set_index("Año").reindex(todos)
    if huecos:
        avisos.append(Aviso("Alta", "Brecha temporal en los estados financieros", "Faltan los años " + ", ".join(map(str, huecos)) + ".",
                            "Se interpolaron linealmente; g de esos años es una estimación."))
    # Escala: un año expresado en otra unidad (x1000, x1 000 000)
    med = f["Patrimonio"].abs().median()
    for a in f.index:
        p = f.at[a, "Patrimonio"]
        if not (pd.notna(p) and p and med):
            continue
        k = round(math.log10(abs(p) / med) / 3)
        if k and abs(math.log10(abs(p) / med) - 3 * k) < 0.6:
            for c in COLS_FIN[1:]:
                m = f[c].abs().median()
                v = f.at[a, c]
                if pd.notna(v) and v and m and abs(math.log10(abs(v) / m)) > 1.8:
                    f.at[a, c] = v / 10 ** (3 * k)
            avisos.append(Aviso("Alta", f"Unidad distinta en {a}", f"El patrimonio está {'multiplicado' if k > 0 else 'dividido'} por 1000^{abs(k)} frente a los demás años.",
                                "Se calibró a la misma escala; confirme la unidad en el estado financiero."))
            corr.append(f"{a}: cifras reescaladas a la unidad del resto de la serie.")
    neg = f["Dividendos"] < 0
    if neg.any():
        f.loc[neg, "Dividendos"] = f.loc[neg, "Dividendos"].abs()
        avisos.append(Aviso("Baja", "Dividendos con signo negativo", f"{int(neg.sum())} años.", "Se usó el valor absoluto, como pide el modelo."))
        corr.append("Dividendos negativos convertidos a valor absoluto.")
    primero = f.index[0]
    solo_saldo = pd.isna(f.at[primero, "Ganancia"])
    cuerpo = f.index[1:] if solo_saldo else f.index
    for c in COLS_FIN[1:]:
        idx = f.index if c == "Patrimonio" else cuerpo
        nul = f.loc[idx, c].isna()
        if nul.any():
            anios = [a for a in idx[nul]]
            if f.loc[idx, c].notna().sum() < 2:
                raise DatosInsuficientes(f"La columna {c} está casi vacía.")
            f.loc[idx, c] = f.loc[idx, c].interpolate(limit_direction="both")
            if set(anios) - set(huecos):
                avisos.append(Aviso("Alta", f"{c}: valores faltantes", "Años " + ", ".join(map(str, anios)) + ".", "Se interpolaron; complételos para mayor fiabilidad."))
            corr.append(f"{c}: interpolado en {', '.join(map(str, anios))}.")
    if not solo_saldo:
        f.loc[primero - 1] = [f.at[primero, "Patrimonio"], np.nan, np.nan]
        f = f.sort_index()
        avisos.append(Aviso("Media", "Falta el patrimonio inicial", f"No hay patrimonio de {primero - 1}.", f"Se usó el de {primero}; afecta al ROE de {primero}."))
        corr.append(f"Patrimonio de {primero - 1} igualado al de {primero}.")
        primero -= 1
    elif f.at[primero, "Patrimonio"] == f.at[primero + 1, "Patrimonio"]:
        avisos.append(Aviso("Media", f"Patrimonio {primero} idéntico al de {primero + 1}", "El saldo inicial parece copiado, no tomado de un estado financiero.",
                            f"Afecta al ROE de {primero + 1}. Reemplácelo por el saldo real de {primero}."))
    if (f["Patrimonio"] <= 0).any():
        avisos.append(Aviso("Alta", "Patrimonio negativo o cero", "Años " + ", ".join(str(a) for a in f.index[f["Patrimonio"] <= 0]) + ".", "El ROE pierde significado en esos años."))
    # Cuadratura: Patrimonio(t) vs Patrimonio(t-1) + Ganancia - Dividendos
    esp = f["Patrimonio"].shift(1) + f["Ganancia"] - f["Dividendos"]
    des = ((f["Patrimonio"] - esp) / f["Patrimonio"].abs())
    rot = des[des.abs() > 0.15]
    if len(rot):
        avisos.append(Aviso("Media", "El patrimonio no cuadra entre años", "; ".join(f"{a}: {v * 100:+.0f} %" for a, v in rot.items()) + ".",
                            "Puede ser aumento de capital, reexpresión u otros resultados integrales, o una cifra mal copiada."))
    desp = (f["Ganancia"].abs() > 3 * f["Patrimonio"].abs())
    if desp.any():
        avisos.append(Aviso("Alta", "Ganancia desproporcionada", "Años " + ", ".join(str(a) for a in f.index[desp]) + ": supera 3 veces el patrimonio.", "Revise si mezcla pesos, miles o millones."))
    return f.reset_index(names="Año")


def _auditar_pdfs(e, fin, avisos):
    n = len(e.pdfs)
    if n != 5:
        avisos.append(Aviso("Media", f"Se recibieron {n} de 5 PDF", "El protocolo pide 5 estados financieros de años alternados.",
                            "Las cifras de la tabla no se contrastaron por completo con documentos de la empresa."))
    for p in e.pdfs:
        if p.get("error"):
            avisos.append(Aviso("Alta", f"PDF sin lectura: {p['archivo']}", p["error"], "Sus cifras deben escribirse a mano."))
    anios = sorted(p["anio"] for p in e.pdfs if p.get("anio"))
    if len(anios) > 1 and any(b - a != 2 for a, b in zip(anios, anios[1:])):
        avisos.append(Aviso("Media", "Años de los PDF no alternados", "Años detectados: " + ", ".join(map(str, anios)) + ".", "Quedan años sin respaldo o duplicados."))
    ult = int(fin["Año"].max())
    if anios and max(anios) != ult:
        avisos.append(Aviso("Media", "Años desalineados", f"El último PDF es de {max(anios)} y la tabla termina en {ult}.", "Confirme que deuda e impuestos son del último año."))
    for campo in ("moneda", "unidad"):
        v = {p[campo] for p in e.pdfs if p.get(campo)}
        if len(v) > 1:
            avisos.append(Aviso("Alta", f"{campo.capitalize()} distinta entre PDF", ", ".join(sorted(v)) + ".", "Lleve todo a una misma base antes de calcular."))
        usuario = getattr(e, campo)
        if len(v) == 1 and usuario and next(iter(v)).lower() != usuario.lower():
            avisos.append(Aviso("Media", f"{campo.capitalize()} por confirmar", f"Los PDF indican «{next(iter(v))}» y usted escribió «{usuario}».", "Si no coincide, las cifras quedan en otra escala."))
    # Mismo año en dos PDF, o PDF frente a la tabla
    vistos = {}
    base = fin.set_index("Año")
    for p in e.pdfs:
        for (anio, campo), v in p.get("valores", {}).items():
            if campo not in COLS_FIN:
                continue
            ant = vistos.setdefault((anio, campo), (v, p["archivo"]))
            if ant[0] and abs(v / ant[0] - 1) > 0.005:
                avisos.append(Aviso("Media", f"{campo} {anio} difiere entre PDF", f"{ant[0]:,.0f} ({ant[1]}) y {v:,.0f} ({p['archivo']}).", "Posible reexpresión o lectura errónea."))
            if anio in base.index and pd.notna(base.at[anio, campo]) and v:
                r = base.at[anio, campo] / v
                if abs(r - 1) > 0.005 and not any(abs(r * k - 1) < 0.005 for k in (1e3, 1e-3, 1e6, 1e-6)):
                    avisos.append(Aviso("Media", f"{campo} {anio}: tabla y PDF no coinciden", f"Tabla {base.at[anio, campo]:,.0f}; PDF {v:,.0f}.", "Verifique cuál es la cifra correcta."))


def auditar(e: Entrada):
    """Devuelve (entrada corregida, avisos, correcciones aplicadas)."""
    e = copy.copy(e)
    avisos, corr = [], []
    e.fin = _auditar_finanzas(e, avisos, corr)
    e.accion = _auditar_bolsa(e.accion, "la acción", avisos, corr)
    e.indice = _auditar_bolsa(e.indice, "el índice", avisos, corr)
    det = detectar_pais(e.indice_nombre)
    if e.pais_empresa != e.pais_indice:
        avisos.append(Aviso("Alta", "País de la empresa y del índice no coinciden", f"Empresa: {e.pais_empresa}; índice: {e.pais_indice}.", "Beta, Rm y Ke mezclan mercados distintos."))
    elif det and det != e.pais_empresa:
        avisos.append(Aviso("Alta", "El índice parece de otro país", f"«{e.indice_nombre}» corresponde a {det} y la empresa es de {e.pais_empresa}.", "Beta, Rm y Ke mezclarían mercados distintos."))
    elif not det:
        avisos.append(Aviso("Baja", "País del índice no comprobable", "El nombre del índice no permite identificar su mercado.", "Se aceptó el país indicado por usted."))
    if e.accion is not None and e.indice is not None:
        a, b = set(e.accion["Fecha"]), set(e.indice["Fecha"])
        comunes = len(a & b)
        if comunes < 30:
            avisos.append(Aviso("Alta", "Fechas desalineadas", f"Solo {comunes} fechas comunes entre acción e índice.", "Beta no es confiable."))
        elif a != b:
            avisos.append(Aviso("Media" if comunes / max(len(a), len(b)) < 0.95 else "Baja", "Fechas no idénticas",
                                f"{len(a ^ b)} días están solo en una de las dos series.", f"Beta se calculó con las {comunes} fechas comunes."))
        ult, anio = max(b), int(e.fin["Año"].max())
        if abs(ult.year - anio) > 1:
            avisos.append(Aviso("Media", "Bolsa y estados financieros de épocas distintas", f"La bolsa termina en {ult.year} y los estados financieros en {anio}.", "Actualice la serie más antigua."))
    if e.sin_dato is None:
        e.sin_dato = tuple(k for k in CUENTAS if e.cuentas.get(k) is None or pd.isna(e.cuentas.get(k)))
    c = e.cuentas = {k: (0.0 if e.cuentas.get(k) is None or pd.isna(e.cuentas.get(k)) else float(e.cuentas[k])) for k in CUENTAS}
    if e.sin_dato:
        avisos.append(Aviso("Alta", "Faltan partidas del último año", "; ".join(CUENTAS[k] for k in e.sin_dato) + ".",
                            "Se calcularon como 0, así que Tax, Kd y WACC no reflejan a la empresa."))
    vacias = [CUENTAS[k] for k in CUENTAS if not c[k] and k not in e.sin_dato]
    if vacias:
        avisos.append(Aviso("Media", "Partidas en cero", "; ".join(vacias) + ".", "Se usó 0 porque así se ingresó; confirme que sea un cero real."))
    deuda, equity = abs(c["deuda_c"]) + abs(c["deuda_nc"]), e.fin["Patrimonio"].tail(2).mean()
    if deuda and equity and not 0.001 < deuda / abs(equity) < 100:
        avisos.append(Aviso("Alta", "Deuda y patrimonio en escalas distintas", f"La deuda equivale a {deuda / equity:,.4f} veces el patrimonio.", "Probable mezcla de unidades; WACC no es confiable."))
    if deuda and abs(c["costos_fin"]) / deuda > 0.35:
        avisos.append(Aviso("Media", "Costo de deuda inusual", f"Kd = {pct(abs(c['costos_fin']) / deuda)}.", "Revise costos financieros y deuda."))
    _auditar_pdfs(e, e.fin, avisos)
    return e, avisos, corr


# ----------------------------------------------------------------- PASADA 2
def _vecino(i, atip):
    """Período normal más cercano (en empate, el anterior), como hace el Excel con 2020 y 2021."""
    n = len(atip)
    for d in range(1, n):
        for j in (i - d, i + d):
            if 0 <= j < n and not atip[j]:
                return j
    return None


def _regresion(x, y):
    b1, b0 = np.polyfit(x, y, 1)
    sse, sst = ((y - b0 - b1 * x) ** 2).sum(), ((y - y.mean()) ** 2).sum()
    return b0, b1, (max(0.0, 1 - sse / sst) if sst > 1e-18 else 0.0)


def calcular(e: Entrada, f_roe=1.0, f_payout=1.0, d_wacc=0.0):
    avisos = []
    # --- mercado
    if e.rm_manual is not None and (e.indice is None or e.indice.empty):
        rm, anios = e.rm_manual, None
    elif e.indice is not None and len(e.indice) > 1:
        anios = e.anios_rm or round((e.indice["Fecha"].max() - e.indice["Fecha"].min()).days / 365.25, 2)
        if anios <= 0:
            raise DatosInsuficientes("La serie del índice no cubre un período válido.")
        rm = float(np.prod(1 + e.indice["Var"]) ** (1 / anios) - 1)
        if anios < 2:
            avisos.append(Aviso("Media", "Serie del índice corta", f"Cubre {anios} años.", "Rm anualizado es muy sensible al período."))
    else:
        raise DatosInsuficientes("Falta la tabla del índice (o escribir Rm a mano en «Opciones avanzadas»).")
    par = None
    if e.accion is not None and e.indice is not None:
        par = e.accion[["Fecha", "Var"]].merge(e.indice[["Fecha", "Var"]], on="Fecha", suffixes=("_e", "_m"))
    if par is not None and len(par) > 2 and par["Var_m"].var(ddof=0) > 0:
        beta = float(((par["Var_e"] - par["Var_e"].mean()) * (par["Var_m"] - par["Var_m"].mean())).mean() / par["Var_m"].var(ddof=0))
    elif e.beta_manual is not None:
        beta, par = e.beta_manual, None
    else:
        raise DatosInsuficientes("Falta la tabla de la acción o no coincide en fechas con el índice (o escribir Beta a mano).")
    w = 1 / (max(beta, 0) + 1)
    if beta <= 0:
        avisos.append(Aviso("Media", "Beta nulo o negativo", f"Beta = {beta:.3f}.", "Es inusual; revise la correspondencia entre acción e índice."))

    # --- ROE, payout y g
    f = e.fin
    pat, gan, div = (f[c].to_numpy(float) for c in COLS_FIN[1:])
    anio = f["Año"].to_numpy(int)[1:]
    p1, p0, gan, div = pat[1:], pat[:-1], gan[1:], div[1:]
    base = p1 + p0 / 2 if e.metodo == "excel" else (p1 + p0) / 2
    with np.errstate(divide="ignore", invalid="ignore"):
        roe = np.where(base != 0, gan / base, 0.0) * f_roe
        payout = np.where(gan != 0, div / gan, 0.0) * f_payout
    g0 = roe * (1 - payout)
    n = len(g0)
    med = np.median(roe)
    if e.suavizar == "auto":
        atip = (g0 <= 0) | (payout > 1) | (payout < 0) | ((med > 0) & (roe < 0.4 * med)) | ((med > 0) & (roe > 2.5 * med))
        if atip.sum() > n / 2:
            avisos.append(Aviso("Alta", "Demasiados años atípicos", f"{int(atip.sum())} de {n} años.", "No se suavizó ninguno; g histórica es muy inestable."))
            atip[:] = False
    elif e.suavizar == "no":
        atip = np.zeros(n, bool)
    else:
        atip = np.isin(anio, list(e.suavizar))
    g, vec = g0.copy(), [None] * n
    for i in np.where(atip)[0]:
        j = _vecino(i, atip)
        if j is not None:
            vec[i] = j
            g[i] = g0[j] * w + g0[i] * (1 - w)
    if atip.any():
        avisos.append(Aviso("Baja", "Años atípicos suavizados con Beta", ", ".join(map(str, anio[atip])) + ".",
                            "g se ponderó con el año normal más cercano, con peso 1/(1+Beta)."))
    lista = lambda c: "; ".join(f"{a}: {pct(p, 0)}" for a, p in zip(anio[c], payout[c]))
    if (payout > 1).any():
        avisos.append(Aviso("Media", "Payout mayor a 100 %", lista(payout > 1) + " de la ganancia repartida.", "La tasa g de esos años es negativa antes de suavizar."))
    if (payout < 0).any():
        avisos.append(Aviso("Media", "Dividendos en años con pérdida", lista(payout < 0) + ".", "El payout no es interpretable en esos años."))

    tabla = pd.DataFrame({"Periodo": np.arange(1, n + 1), "Año": anio, "Patrimonio inicial": p0, "Patrimonio": p1, "Ganancia": gan,
                          "Dividendos": div, "ROE": roe, "Payout": payout, "g sin ajuste": g0, "g": g, "Ajustado": atip, "Vecino": vec})

    # --- regresiones
    x, N = np.arange(1, n + 1, dtype=float), n + PROYECCIONES
    X = np.arange(1, N + 1, dtype=float)
    filas, pred = [], []
    for nombre, t in (("Lineal", lambda v: v), ("Logarítmica", np.log), ("Sinusoidal", np.sin)):
        b0, b1, r2 = _regresion(t(x), g)
        filas.append([nombre, b0, b1, r2])
        pred.append(b0 + b1 * t(X))
    mod = pd.DataFrame(filas, columns=["Modelo", "b0", "b1", "R2"])
    s = mod["R2"].sum()
    mod["Peso"] = mod["R2"] / s if s > 1e-12 else 1 / 3
    ext = (np.array(pred) * mod["Peso"].to_numpy()[:, None]).sum(axis=0)
    extrap = pd.DataFrame({"Periodo": X.astype(int), "Año": np.arange(anio[0], anio[0] + N), "Histórico": np.r_[g, [np.nan] * PROYECCIONES],
                           "Lineal": pred[0], "Logarítmica": pred[1], "Sinusoidal": pred[2], "Extrapolación": ext})
    if mod["R2"].max() < 0.30:
        avisos.append(Aviso("Media", "Las regresiones explican poco", f"El mejor R² es {mod['R2'].max():.3f} ({mod.loc[mod['R2'].idxmax(), 'Modelo']}).",
                            "La proyección equivale casi al promedio histórico con una oscilación; no la lea como pronóstico preciso."))

    # --- CAPM, WACC, valor terminal
    c = {k: abs(v) if k != "gan_ai" else v for k, v in e.cuentas.items()}
    tax = e.cuentas["impuesto"] / c["gan_ai"] if c["gan_ai"] > 0 else 0.0
    if not 0 <= tax < 1:
        avisos.append(Aviso("Media", "Tasa de impuesto no válida", f"Tax = {pct(tax)}.", "Se usó 0 %."))
        tax = 0.0
    elif c["gan_ai"] <= 0:
        avisos.append(Aviso("Media", "Sin ganancia antes de impuestos", "No se puede calcular Tax.", "Se usó 0 %."))
    deuda, equity = c["deuda_c"] + c["deuda_nc"], float(pat[-2:].mean())
    ke = e.rf + beta * (rm - e.rf)
    kd = c["costos_fin"] / deuda if deuda else 0.0
    tot = deuda + equity
    if tot <= 0:
        raise DatosInsuficientes("Deuda más patrimonio no es positivo; no se puede calcular el WACC.")
    wacc = ke * equity / tot + kd * (1 - tax) * deuda / tot + d_wacc
    if rm < e.rf:
        avisos.append(Aviso("Media", "Prima de mercado negativa", f"Rm ({pct(rm)}) es menor que Rf ({pct(e.rf)}).", "Ke baja cuando sube Beta; revise el período del índice."))
    restr = min(wacc, ke, e.gnom)
    media = float(ext.mean())
    prom = restr - 0.01 if media > restr else media
    esc = {"Promedio": prom, "Optimista": (prom + restr) / 2, "Pesimista": prom / 2}
    if prom <= 0:
        avisos.append(Aviso("Alta", "Tasa terminal nula o negativa", f"Promedio = {pct(prom)}.", "Los escenarios pierden su orden habitual."))
    vt = dict(Rm=rm, Rf=e.rf, Gnom=e.gnom, Beta=beta, w=w, Tax=tax, Ke=ke, Kd=kd, Deuda=deuda, Equity=equity, WACC=wacc,
              Restriccion=restr, Media=media, Acotado=media > restr, anios=anios, n=0 if par is None else len(par), par=par)
    gs = {f"g{i + 1}": float(ext[n + i]) for i in range(PROYECCIONES)}
    gs["gT"] = float(np.mean(list(esc.values())))
    return dict(tabla=tabla, modelos=mod, extrap=extrap, vt=vt, g=gs, escenarios=esc), avisos


# ----------------------------------------------------------------- PASADA 3
def verificar(e, r):
    """Recalcula por caminos independientes. Devuelve [(prueba, correcta)]."""
    v, t, m, ex = r["vt"], r["tabla"], r["modelos"], r["extrap"]
    n = len(t)
    p = [("Los pesos de las tres regresiones suman 1", abs(m["Peso"].sum() - 1) < 1e-9)]
    X = np.arange(1, n + PROYECCIONES + 1, dtype=float)
    alt = np.zeros(len(X))
    for k, fn in enumerate((lambda z: z, np.log, np.sin)):
        A = np.c_[np.ones(n), fn(X[:n])]
        alt += (np.c_[np.ones(len(X)), fn(X)] @ np.linalg.lstsq(A, t["g"].to_numpy(), rcond=None)[0]) * m["Peso"][k]
    p.append(("Extrapolación igual al resolverla por mínimos cuadrados matriciales", np.allclose(alt, ex["Extrapolación"], atol=1e-9)))
    if v["par"] is not None:
        p.append(("Beta igual a la pendiente de la regresión acción-índice",
                  abs(np.polyfit(v["par"]["Var_m"], v["par"]["Var_e"], 1)[0] - v["Beta"]) < 1e-9))
        if v["anios"]:
            p.append(("Rm igual al calcularlo con logaritmos",
                      abs(math.exp(np.log1p(e.indice["Var"]).sum() / v["anios"]) - 1 - v["Rm"]) < 1e-9))
    lo, hi = sorted((v["Ke"], v["Kd"] * (1 - v["Tax"])))
    p.append(("WACC entre el costo de la deuda neto y Ke", lo - 1e-12 <= v["WACC"] <= hi + 1e-12))
    p.append(("La tasa terminal no supera la restricción", max(r["escenarios"].values()) <= v["Restriccion"] + 1e-12))
    p.append(("Pesimista ≤ promedio ≤ optimista", r["escenarios"]["Pesimista"] <= r["escenarios"]["Promedio"] <= r["escenarios"]["Optimista"]))
    p.append(("Todos los resultados son números válidos", all(np.isfinite(list(r["g"].values())))))
    return p


def _sensibilidad(e):
    casos = [("Base", {}), ("ROE +10 %", dict(f_roe=1.1)), ("ROE −10 %", dict(f_roe=0.9)), ("Payout +10 %", dict(f_payout=1.1)),
             ("Payout −10 %", dict(f_payout=0.9)), ("WACC +1 pp", dict(d_wacc=0.01)), ("WACC −1 pp", dict(d_wacc=-0.01)), ("WACC −2 pp", dict(d_wacc=-0.02))]
    # Los años suavizados se fijan con el caso base para comparar lo mismo
    base, _ = calcular(e)
    e2 = copy.copy(e)
    e2.suavizar = base["tabla"].loc[base["tabla"]["Ajustado"], "Año"].tolist()
    return pd.DataFrame([{"Caso": k, **calcular(e2, **kw)[0]["g"]} for k, kw in casos])


def _comparacion(e):
    filas = []
    for m, nombre in METODOS.items():
        e2 = copy.copy(e)
        e2.metodo = m
        filas.append({"Método": nombre, **calcular(e2)[0]["g"]})
    return pd.DataFrame(filas)


def _analisis(e, r, sens):
    g, v, t, esc, m = r["g"], r["vt"], r["tabla"], r["escenarios"], r["modelos"]
    d = g["g5"] - g["g1"]
    tend = "estable" if abs(d) < 0.002 else ("creciente" if d > 0 else "decreciente")
    a0, hist = int(t["Año"].iloc[-1]), t["g"].mean()
    top = m.loc[m["R2"].idxmax()]
    txt = [f"Tendencia. La tasa interna proyectada de {e.empresa} es {tend}: pasa de {pct(g['g1'])} en {a0 + 1} a {pct(g['g5'])} en {a0 + 5}. "
           f"El promedio histórico {int(t['Año'].iloc[0])}-{a0} fue {pct(hist)}. El modelo con más peso es el {top['Modelo'].lower()} ({pct(top['Peso'], 0)}), "
           f"con un R² de {top['R2']:.3f}" + (", por lo que la proyección es orientativa." if top["R2"] < 0.3 else "."),
           f"Tasa terminal. gT es {pct(g['gT'])}, promedio de los escenarios pesimista ({pct(esc['Pesimista'])}), promedio ({pct(esc['Promedio'])}) y optimista ({pct(esc['Optimista'])}). "
           + {v["Gnom"]: "El límite lo pone el crecimiento nominal del país", v["WACC"]: "El límite lo pone el WACC", v["Ke"]: "El límite lo pone Ke"}[v["Restriccion"]]
           + f" ({pct(v['Restriccion'])})" + ("; como la media extrapolada lo superaba, se fijó un punto porcentual por debajo." if v["Acotado"] else ", y la media extrapolada queda por debajo."),
           f"Costo de capital. Con Beta de {v['Beta']:.2f} y Rm de {pct(v['Rm'])}, Ke es {pct(v['Ke'])} y el WACC {pct(v['WACC'])}. "
           f"La deuda representa {pct(v['Deuda'] / (v['Deuda'] + v['Equity']), 0)} de la financiación."]
    s = sens.set_index("Caso")
    dif = lambda c, k: (s.at[c, k] - s.at["Base", k]) * 100
    efw = [c for c in ("WACC −1 pp", "WACC −2 pp") if abs(dif(c, "gT")) > 0.005]
    txt.append(f"Sensibilidad. Un ROE 10 % menor mueve g5 en {dif('ROE −10 %', 'g5'):+.2f} puntos y un payout 10 % mayor en {dif('Payout +10 %', 'g5'):+.2f} puntos. "
               + (f"El WACC afecta a gT a partir de «{efw[0]}» ({dif(efw[0], 'gT'):+.2f} puntos)." if efw else "Bajar el WACC hasta 2 puntos no cambia gT, porque no es el límite activo."))
    rie = []
    if t["Ajustado"].any():
        rie.append("resultados inestables en " + ", ".join(map(str, t.loc[t["Ajustado"], "Año"])))
    if v["Deuda"] > v["Equity"]:
        rie.append("deuda financiera mayor que el patrimonio")
    if (t["Payout"] > 1).any():
        rie.append("años con dividendos superiores a la ganancia")
    if top["R2"] < 0.3:
        rie.append("bajo ajuste estadístico de la serie")
    if v["WACC"] - g["gT"] < 0.02:
        rie.append("margen estrecho entre WACC y gT, que dispararía un valor terminal")
    txt.append("Riesgos. " + ("; ".join(rie).capitalize() + "." if rie else "No se observan señales críticas en los datos analizados."))
    return txt


def ejecutar_bucle(entrada: Entrada, max_vueltas=3) -> Resultado:
    e, bit, todos, corr = entrada, [], {}, []
    for k in range(1, max_vueltas + 1):
        e, avisos, nuevas = auditar(e)
        bit.append((k, "Pasada 1 · Auditoría", f"{len(avisos)} hallazgos; {len(nuevas)} correcciones nuevas."))
        # El hallazgo se conserva aunque la corrección ya lo haya resuelto en la vuelta siguiente
        for a in avisos:
            if "idéntico al de" in a.tema and "Falta el patrimonio inicial" in todos:
                continue      # la igualdad la creó la propia corrección
            todos.setdefault(a.tema, a)
        corr += nuevas
        r, av2 = calcular(e)
        for a in av2:
            todos.setdefault(a.tema, a)
        bit.append((k, "Pasada 2 · Cálculo", f"gT = {pct(r['g']['gT'])}; Beta = {r['vt']['Beta']:.3f}; WACC = {pct(r['vt']['WACC'])}."))
        ver = verificar(e, r)
        mal = [p for p, ok in ver if not ok]
        bit.append((k, "Pasada 3 · Verificación", f"{len(ver) - len(mal)} de {len(ver)} pruebas correctas." + (" Se repite con los datos corregidos." if nuevas and k < max_vueltas else " Bucle cerrado.")))
        if not nuevas:
            break
    for p in mal:
        todos[p] = Aviso("Alta", "Prueba de verificación no superada", p, "Revise los datos antes de usar el resultado.")
    comp = _comparacion(e)
    if e.metodo == "excel":
        a, b = comp.iloc[0], comp.iloc[1]
        todos["_m"] = Aviso("Media", "El ROE no usa el patrimonio promedio",
                            "El método elegido divide la ganancia entre el patrimonio del año más la mitad del anterior, no entre el promedio de ambos.",
                            f"Para {e.empresa}, g5 es {pct(a['g5'])} con este método y {pct(b['g5'])} con el promedio; gT, {pct(a['gT'])} y {pct(b['gT'])}.")
    orden = {"Alta": 0, "Media": 1, "Baja": 2}
    avisos = sorted(todos.values(), key=lambda a: orden[a.nivel])
    sens = _sensibilidad(e)
    res = Resultado(e, avisos, corr, bit, ver, **r, comparacion=comp, sensibilidad=sens, analisis=_analisis(e, r, sens))
    na, nm = (sum(a.nivel == x for a in avisos) for x in ("Alta", "Media"))
    res.control = control_datos(entrada, res)
    res.fiabilidad = "Baja" if na else ("Media" if nm else "Alta")
    return res


def control_datos(o: Entrada, r: Resultado):
    """7.1 Estado de cada dato exigido. Siempre las mismas filas, calculadas con la entrada de esta empresa."""
    e, t = r.entrada, r.tabla
    anios = [int(a) for a in t["Año"]]
    f = o.fin.apply(pd.to_numeric, errors="coerce").dropna(subset=["Año"]).drop_duplicates("Año").set_index("Año")
    filas = [["Empresa", "Completo", f"{e.empresa} ({e.pais_empresa})"], ["Índice", "Completo", f"{e.indice_nombre} ({e.pais_indice})"],
             ["Moneda y unidad", "Completo", f"{e.moneda}, {e.unidad.lower()}"]]
    for c in COLS_FIN[1:]:
        req = ([anios[0] - 1] if c == "Patrimonio" else []) + anios
        est = [a for a in req if a not in f.index or pd.isna(f.at[a, c])]
        filas.append([c, "Estimado" if est else "Completo", f"{len(req) - len(est)} de {len(req)} años ingresados" + (f"; estimados: {', '.join(map(str, est))}" if est else "")])
    falta = [CUENTAS[k] for k in (e.sin_dato or ())]
    filas.append(["Deuda, costos e impuestos", "Falta" if falta else "Completo", ("Sin dato, calculado como 0: " + "; ".join(falta)) if falta else f"{len(CUENTAS)} de {len(CUENTAS)} partidas ingresadas"])
    for d, nom, man, sim in ((e.accion, "Precios de la acción", e.beta_manual, "Beta"), (e.indice, "Precios del índice", e.rm_manual, "Rm")):
        if d is not None and len(d):
            filas.append([nom, "Completo", f"{len(d)} días, {d['Fecha'].min():%d/%m/%Y} a {d['Fecha'].max():%d/%m/%Y}"])
        else:
            filas.append([nom, "Falta", "Sin tabla" + (f"; se usó {sim} escrito a mano" if man is not None else "")])
    filas.append(["Rf y crecimiento nominal", "Completo", f"{pct(e.rf)} y {pct(e.gnom)}, escritos por el usuario" if not e.es_demo else f"{pct(e.rf)} y {pct(e.gnom)}"])
    ok = [p for p in e.pdfs if not p.get("error")]
    filas.append(["PDF de respaldo", "Completo" if len(ok) == 5 else "Falta", f"{len(ok)} de 5 leídos"])
    return filas


def texto_cierre(r: Resultado):
    na = sum(a.nivel == "Alta" for a in r.avisos)
    nm = sum(a.nivel == "Media" for a in r.avisos)
    if na or nm:
        n = lambda k, s: f"{k} advertencia{'' if k == 1 else 's'} {s}{'' if k == 1 else 's'}"
        ini = f"Fiabilidad {r.fiabilidad.lower()} para {r.entrada.empresa}: hay {n(na, 'alta')} y {n(nm, 'media')}. Lea cada una antes de usar las tasas."
    else:
        ini = f"Fiabilidad alta para {r.entrada.empresa}. Los datos llegaron completos y consistentes; no se detectaron faltantes ni señales de alteración."
    return ini + (" Las pruebas automáticas detectan incoherencias, pero no demuestran que los datos sean auténticos. "
                  + ("Este informe usa datos de demostración. " if r.entrada.es_demo else "") +
                  "El resultado es académico y no constituye una recomendación de inversión.")


def texto_conclusion(r: Resultado):
    g = r.g
    return (f"Con los datos disponibles, {r.entrada.empresa} crecería internamente entre {pct(min(g[f'g{i}'] for i in range(1, 6)))} y "
            f"{pct(max(g[f'g{i}'] for i in range(1, 6)))} al año en los próximos cinco años, y la tasa terminal de referencia es {pct(g['gT'])}.")
