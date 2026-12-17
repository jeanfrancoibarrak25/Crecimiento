"""Lectura de Excel, CSV y PDF, y creación de la plantilla."""
from __future__ import annotations

import io
import re
import unicodedata
import warnings

import numpy as np
import pandas as pd

from modelo import COLS_FIN, CUENTAS, detectar_pais


def normal(t):
    t = unicodedata.normalize("NFKD", str(t)).encode("ascii", "ignore").decode().lower()
    return re.sub(r"\s+", " ", t).strip()


# ------------------------------------------------------------ números y fechas
def a_numeros(s: pd.Series) -> pd.Series:
    """Convierte una columna a número aceptando 1,234.56 · 1.234,56 · (123) · 5 %."""
    if pd.api.types.is_numeric_dtype(s):
        return s.astype(float)
    t = s.astype(str).str.replace(r"[%\s $]", "", regex=True).str.replace("−", "-")
    t = t.str.replace(r"^\((.*)\)$", r"-\1", regex=True)
    texto = t[s.map(lambda v: isinstance(v, str))]
    ambos = texto[texto.str.contains(",", regex=False) & texto.str.contains(".", regex=False)]
    if len(ambos):
        coma_decimal = (ambos.str.rfind(",") > ambos.str.rfind(".")).mean() > 0.5
    else:
        comas = texto[texto.str.contains(",", regex=False)]
        puntos = texto[texto.str.contains(".", regex=False)]
        miles = lambda z, c: len(z) > 0 and z.str.fullmatch(rf"-?[1-9]\d{{0,2}}(?:\{c}\d{{3}})+").all()
        coma_decimal = (len(comas) > 0 and not miles(comas, ",")) or miles(puntos, ".")
    es_txt = s.map(lambda v: isinstance(v, str))
    if coma_decimal:
        t = t.where(~es_txt, t.str.replace(".", "", regex=False).str.replace(",", ".", regex=False))
    else:
        t = t.where(~es_txt, t.str.replace(",", "", regex=False))
    return pd.to_numeric(t, errors="coerce")


def a_fechas(s: pd.Series, titulo="") -> pd.Series:
    if pd.api.types.is_datetime64_any_dtype(s):
        return s.dt.normalize()
    t = s.map(lambda v: "" if pd.isna(v) else (v.strftime("%Y-%m-%d") if hasattr(v, "strftime") else str(v).strip()))
    p = t.str.extract(r"^(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})")
    a, b = pd.to_numeric(p[0]), pd.to_numeric(p[1])
    if a.notna().any():
        if (a > 12).any():
            dia = True
        elif (b > 12).any():
            dia = False
        else:
            dia = normal(titulo) == "fecha" or t.str.contains(r"^\d{1,2}\.", regex=True).any()
        anio = pd.to_numeric(p[2])
        anio = anio.where(anio > 99, anio + 2000)
        f = pd.to_datetime(dict(year=anio, month=b if dia else a, day=a if dia else b), errors="coerce")
    else:
        f = pd.Series(pd.NaT, index=s.index, dtype="datetime64[ns]")
    resto = f.isna() & (t != "")
    if resto.any():
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            f = f.astype("datetime64[ns]")
            f[resto] = pd.to_datetime(t[resto], errors="coerce", format="mixed").astype("datetime64[ns]")
    return f.dt.normalize()


# ------------------------------------------------------------ tablas de bolsa
NOMBRES = {
    "Fecha": ["date", "fecha"],
    "Precio": ["price", "ultimo", "cierre", "close", "precio", "adj close", "cierre ajustado"],
    "Var": ["change %", "% var.", "% var", "var. %", "var %", "variacion %", "variacion", "cambio %", "% cambio", "var"],
}


def ordenar_bolsa(df: pd.DataFrame) -> pd.DataFrame:
    """Deja la tabla como Fecha, Precio, Var (Var en decimal)."""
    cab = {normal(c): c for c in df.columns}
    sel = {k: next((cab[n] for n in ns if n in cab), None) for k, ns in NOMBRES.items()}
    if sel["Fecha"] is None or (sel["Precio"] is None and sel["Var"] is None):
        raise ValueError("La tabla de bolsa necesita las columnas Date/Fecha y Price/Último (y, si existe, Change %).")
    df = df[df[sel["Fecha"]].notna()].reset_index(drop=True)
    out = pd.DataFrame({"Fecha": a_fechas(df[sel["Fecha"]], sel["Fecha"])})
    out["Precio"] = a_numeros(df[sel["Precio"]]) if sel["Precio"] is not None else np.nan
    if sel["Var"] is None:
        out["Var"] = np.nan
        return out
    v = a_numeros(df[sel["Var"]])
    escala = 0.01
    if not df[sel["Var"]].astype(str).str.contains("%").any() and out["Precio"].notna().sum() > 5:
        o = out.assign(v=v).sort_values("Fecha", ascending=False)
        real = o["Precio"] / o["Precio"].shift(-1) - 1
        if (o["v"] - real).abs().median() < (o["v"] * 0.01 - real).abs().median():
            escala = 1.0       # ya venía en decimal
    out["Var"] = v * escala
    return out


def _tabla_desde_hoja(bruto: pd.DataFrame) -> pd.DataFrame:
    """Ubica la fila de encabezados (Date/Fecha) dentro de una hoja cruda."""
    for i in range(min(15, len(bruto))):
        fila = [normal(x) for x in bruto.iloc[i]]
        if any(x in NOMBRES["Fecha"] for x in fila):
            d = bruto.iloc[i + 1:].copy()
            d.columns = [str(x) if pd.notna(x) else f"_{j}" for j, x in enumerate(bruto.iloc[i])]
            return d.dropna(how="all").reset_index(drop=True)
    raise ValueError("No se encontró la fila de encabezados con Date o Fecha.")


def leer_bolsa(datos: bytes, nombre: str) -> pd.DataFrame:
    if nombre.lower().endswith((".xlsx", ".xlsm")):
        return ordenar_bolsa(_tabla_desde_hoja(pd.read_excel(io.BytesIO(datos), header=None)))
    for cod in ("utf-8-sig", "latin-1"):
        try:
            txt = datos.decode(cod)
            break
        except UnicodeDecodeError:
            continue
    linea = txt.split("\n", 1)[0]
    sep = max([",", ";", "\t"], key=linea.count)
    return ordenar_bolsa(pd.read_csv(io.StringIO(txt), sep=sep, dtype=str))


# ------------------------------------------------------------ Excel completo
PARAMS = [("empresa", "Empresa", ""), ("indice_nombre", "Índice bursátil", ""), ("pais_empresa", "País de la empresa", ""),
          ("pais_indice", "País del índice", ""), ("moneda", "Moneda", ""), ("unidad", "Unidad", ""),
          ("rf", "Tasa libre de riesgo Rf (%)", None), ("gnom", "Crecimiento nominal del país (%)", None)]


def _es_modelo(hojas):
    n = [normal(h) for h in hojas]
    return any("informacion y calculos" in h for h in n) and any("valor terminal" in h for h in n)


def leer_excel(datos: bytes) -> dict:
    """Lee la plantilla de la app o el propio «Dashboard Crecimiento Tasa g.xlsx»."""
    hojas = pd.read_excel(io.BytesIO(datos), sheet_name=None, header=None)
    if _es_modelo(hojas):
        return _leer_modelo(hojas)
    por = {normal(k): v for k, v in hojas.items()}
    buscar = lambda *c: next((v for k, v in por.items() if any(x in k for x in c)), None)
    fin, cue, par = buscar("finanz"), buscar("cuenta"), buscar("parametro")
    if fin is None:
        raise ValueError("No se reconoce el Excel. Use la plantilla de la app o el archivo «Dashboard Crecimiento Tasa g.xlsx».")
    r = {"param": {}, "cuentas": {}, "accion": None, "indice": None}
    ini = next((i for i in range(min(15, len(fin))) if any(normal(x) in ("ano", "anio", "year") for x in fin.iloc[i])), None)
    if ini is None:
        raise ValueError("La hoja Finanzas necesita los encabezados Año, Patrimonio, Ganancia y Dividendos.")
    f = fin.iloc[ini + 1:, :4].copy()
    f.columns = COLS_FIN
    r["fin"] = f.apply(a_numeros).dropna(subset=["Año"]).reset_index(drop=True)
    if cue is not None:
        etq = {normal(v): k for k, v in CUENTAS.items()}
        for _, fila in cue.iterrows():
            k = etq.get(normal(fila.iloc[0]))
            if k:
                r["cuentas"][k] = a_numeros(pd.Series([fila.iloc[1]]))[0]
    if par is not None:
        etq = {normal(v): k for k, v, _ in PARAMS}
        for _, fila in par.iterrows():
            k = etq.get(normal(fila.iloc[0]))
            if k and pd.notna(fila.iloc[1]):
                r["param"][k] = a_numeros(pd.Series([fila.iloc[1]]))[0] / 100 if k in ("rf", "gnom") else str(fila.iloc[1]).strip()
    for k in ("accion", "indice"):
        h = buscar(k)
        if h is not None and len(h.dropna(how="all")) > 2:
            r[k] = ordenar_bolsa(_tabla_desde_hoja(h))
    return r


def _leer_modelo(hojas):
    por = {normal(k): v for k, v in hojas.items()}
    ic = next(v for k, v in por.items() if "informacion y calculos" in k)
    vt = next(v for k, v in por.items() if "valor terminal" in k)
    datos = {}
    for i in range(len(ic) - 2):
        txt = " ".join(normal(x) for x in ic.iloc[i] if isinstance(x, str))
        campo = "Dividendos" if "dividendos" in txt else "Ganancia" if txt.startswith("ganancia") else "Patrimonio" if txt.startswith("patrimonio") else None
        if not campo or campo in datos:
            continue
        an, va = pd.to_numeric(ic.iloc[i + 1], errors="coerce"), pd.to_numeric(ic.iloc[i + 2], errors="coerce")
        ok = an.between(1990, 2100) & va.notna()
        datos[campo] = pd.Series(va[ok].values, index=an[ok].astype(int).values)
    if len(datos) < 3:
        raise ValueError("No se encontraron las filas de patrimonio, ganancia y dividendos en «Información y Cálculos».")
    fin = pd.DataFrame(datos).rename_axis("Año").reset_index()[COLS_FIN]
    r = {"fin": fin, "param": {}, "cuentas": {}, "accion": None, "indice": None}
    etq = {normal(v): k for k, v in CUENTAS.items()}
    for i in range(min(30, len(vt))):
        for j in range(vt.shape[1]):
            c = normal(vt.iat[i, j])
            if c in etq and j + 1 < vt.shape[1]:
                r["cuentas"][etq[c]] = float(pd.to_numeric(vt.iat[i, j + 1], errors="coerce"))
            if c == "rf":
                r["param"]["rf"] = float(vt.iat[i, j - 1])
            if c.startswith("crecimiento nominal"):
                r["param"]["gnom"] = float(vt.iat[i, j - 1])
    ini = [(i, j) for i in range(min(5, len(vt))) for j in range(vt.shape[1]) if normal(vt.iat[i, j]) in NOMBRES["Fecha"]]
    for k, (i, j) in zip(("indice", "accion"), ini):
        d = vt.iloc[i + 1:, j:j + 7].dropna(how="all").copy()
        d.columns = [str(x) for x in vt.iloc[i, j:j + 7]]
        r[k] = ordenar_bolsa(d.reset_index(drop=True))
    return r


def plantilla(r: dict | None = None) -> bytes:
    """Plantilla vacía, o rellena con el diccionario que devuelve leer_excel."""
    import xlsxwriter
    r = r or {}
    bio = io.BytesIO()
    wb = xlsxwriter.Workbook(bio, {"in_memory": True, "nan_inf_to_errors": True})
    cab = wb.add_format({"bold": True, "bg_color": "#12324F", "font_color": "white", "text_wrap": True, "valign": "vcenter", "border": 1})
    cel = wb.add_format({"bg_color": "#FFF8E1", "border": 1, "num_format": "#,##0.####"})
    ano = wb.add_format({"bg_color": "#FFF8E1", "border": 1, "num_format": "0"})
    nota = wb.add_format({"italic": True, "font_color": "#666666", "text_wrap": True, "valign": "top"})
    fec = wb.add_format({"bg_color": "#FFF8E1", "num_format": "yyyy-mm-dd"})

    def poner(h, f, c, v, fmt):
        h.write_blank(f, c, None, fmt) if v is None or (isinstance(v, float) and np.isnan(v)) else h.write(f, c, v, fmt)

    h = wb.add_worksheet("Parametros")
    h.set_column(0, 0, 38); h.set_column(1, 1, 34); h.set_column(2, 2, 60)
    h.write_row(0, 0, ["Parámetro", "Valor"], cab)
    for i, (k, t, d) in enumerate(PARAMS, 1):
        h.write(i, 0, t)
        v = r.get("param", {}).get(k, d)
        poner(h, i, 1, v * 100 if k in ("rf", "gnom") and v is not None else v, cel)
    h.write(1, 2, "Llene las celdas amarillas de todas las hojas y suba el archivo a la app.", nota)
    h.write(7, 2, "En puntos porcentuales: 6.04 significa 6.04 %.", nota)
    h = wb.add_worksheet("Finanzas")
    h.set_column(0, 0, 10); h.set_column(1, 3, 26); h.set_column(5, 5, 60)
    h.write_row(0, 0, COLS_FIN, cab)
    fin = r.get("fin")
    for i in range(max(16, 0 if fin is None else len(fin))):
        for j, c in enumerate(COLS_FIN):
            v = float(fin[c].iloc[i]) if fin is not None and i < len(fin) else None
            poner(h, i + 1, j, v, ano if j == 0 else cel)
    h.write(0, 5, "Primera fila: año anterior al primero analizado, solo con Patrimonio (saldo inicial).\n"
                  "Patrimonio y ganancia: atribuibles a los propietarios de la controladora. Todo en la misma unidad.", nota)
    h = wb.add_worksheet("Cuentas")
    h.set_column(0, 0, 44); h.set_column(1, 1, 24); h.set_column(2, 2, 50)
    h.write_row(0, 0, ["Partida del último año", "Valor"], cab)
    for i, (k, t) in enumerate(CUENTAS.items(), 1):
        h.write(i, 0, t)
        poner(h, i, 1, r.get("cuentas", {}).get(k), cel)
    h.write(1, 2, "Misma unidad que la hoja Finanzas. Si el valor es cero, escriba 0.", nota)
    for nom, k in (("Accion", "accion"), ("Indice", "indice")):
        h = wb.add_worksheet(nom)
        h.set_column(0, 2, 16); h.set_column(4, 4, 60)
        h.write_row(0, 0, ["Date", "Price", "Change %"], cab)
        h.write(0, 4, "Pegue aquí la serie histórica (p. ej. de Investing.com). «Change %» en puntos: 1.43 significa 1.43 %.", nota)
        d = r.get(k)
        if d is not None:
            for i, (f, p, v) in enumerate(d[["Fecha", "Precio", "Var"]].itertuples(index=False), 1):
                h.write_datetime(i, 0, f.to_pydatetime(), fec)
                poner(h, i, 1, p, cel)
                poner(h, i, 2, round(v * 100, 6), cel)
    wb.close()
    return bio.getvalue()


# ------------------------------------------------------------ PDF
_PROP = r"atribuibles? a (?:los )?(?:propietarios|accionistas|tenedores)"
PATRONES = {
    "Patrimonio": rf"^patrimonio(?: neto)? {_PROP}",
    "Ganancia": rf"^(?:ganancia|utilidad|resultado)s?(?: ?\(?perdidas?\)?)?(?: neta)?,? {_PROP}",
    "Dividendos": r"^(?:dividendos|distribucion de dividendos|emision de dividendos)",
    "deuda_nc": r"^otros pasivos financieros,? no corrientes",
    "deuda_c": r"^otros pasivos financieros,? corrientes",
    "costos_fin": r"^(?:costos|gastos) financieros",
    "gan_ai": r"^(?:ganancia|utilidad|resultado)s?(?: ?\(?perdidas?\)?)?,? antes de(?:l)? impuestos?",
    "impuesto": r"^(?:\(?gasto\)?|gastos?)(?: \(ingresos?\))?(?: \(beneficio\))? por impuestos?|^impuestos? (?:a la renta|a las ganancias)",
}
_NUM = re.compile(r"(?<![\w.,])\(?-?\d{1,3}(?:[.,]\d{3})+\)?(?![\w.,]\d)|(?<=\s)[-–—](?=\s|$)")


def _numeros(linea):
    out = []
    for x in _NUM.findall(linea):
        if x in "-–—":
            out.append(0.0)
        else:
            v = float(re.sub(r"[^\d]", "", x))
            out.append(-v if x.startswith(("(", "-")) else v)
    return out


def _anio_pdf(textos, nombre):
    """Año de cierre: primero la portada, luego el nombre del archivo."""
    cab = normal(" ".join(textos[:8]))
    a = [int(x) for x in re.findall(r"31 (?:de )?diciembre (?:de |del )?(20\d\d)", cab)]
    if a:
        return max(a)
    a = [int(x) for x in re.findall(r"31[-/.]12[-/.](20\d\d)", cab)] or [int(x) for x in re.findall(r"(?<!\d)(20\d\d)(?!\d)", nombre)]
    return max(a) if a else None


def leer_pdf(datos: bytes, nombre: str) -> dict:
    """Busca las partidas del modelo. Cada valor queda con su página para poder revisarlo."""
    import pdfplumber
    import pypdfium2 as pdfium
    ficha = {"archivo": nombre, "anio": None, "moneda": None, "unidad": None, "valores": {}, "paginas": {}, "error": None}
    try:
        doc = pdfium.PdfDocument(datos)
        textos = []
        for i in range(len(doc)):
            pag = doc[i]
            tp = pag.get_textpage()
            textos.append(tp.get_text_range())
            tp.close(); pag.close()
        doc.close()
    except Exception as ex:  # noqa: BLE001
        ficha["error"] = f"No se pudo abrir ({type(ex).__name__}); puede estar dañado o protegido."
        return ficha
    if sum(map(len, textos)) < 200 * max(1, min(len(textos), 5)):
        ficha["error"] = "Parece escaneado: no contiene texto que se pueda leer."
        return ficha
    anio = ficha["anio"] = _anio_pdf(textos, nombre)
    cab = normal(" ".join(textos[:15]))
    for m, pat in (("Pesos chilenos", r"pesos chilenos|\bm\$"), ("Dólares", r"dolares|us\$"), ("Soles", r"\bsoles\b|s/\.? ?\(?000"), ("Pesos mexicanos", r"pesos mexicanos"),
                   ("Pesos colombianos", r"pesos colombianos"), ("Reales", r"\breales\b")):
        if re.search(pat, cab):
            ficha["moneda"] = m
            break
    ficha["unidad"] = "Millones" if re.search(r"\bmillones de|\bmm\$", cab) and not re.search(r"\bmiles de|\bm\$", cab) else "Miles" if re.search(r"\bmiles de|\bm\$|\(000\)", cab) else None
    if not anio:
        ficha["error"] = "No se pudo identificar el año de cierre."
        return ficha
    claves = re.compile(r"propietarios|accionistas|pasivos financieros|financieros|impuesto|dividendos")
    punt = []
    for i, t in enumerate(textos):
        n = normal(t)
        if not claves.search(n):
            continue
        estado = sum(bool(re.search(p, n)) for p in (r"total (?:de )?pasivos", r"total (?:de )?activos", r"ganancia bruta|utilidad bruta", r"estados? (?:consolidados? )?de (?:situacion|resultados?|cambios)",
                                                     r"participaciones no controladoras", r"saldo inicial|patrimonio al (?:inicio|comienzo)"))
        punt.append((-estado, i))
    pags = sorted(i for _, i in sorted(punt)[:14])
    divid = []
    with pdfplumber.open(io.BytesIO(datos)) as pdf:
        for i in pags:
            previa = ""
            for linea in (pdf.pages[i].extract_text() or "").split("\n"):
                nums, n = _numeros(linea), normal(linea)
                grandes = [x for x in nums if x]
                if not grandes:
                    previa = n if not re.search(r"\d{3}", n) else ""
                    continue
                for campo, pat in PATRONES.items():
                    if not (re.search(pat, n) or (previa and re.search(pat, f"{previa} {n}"))):
                        continue
                    if campo == "Dividendos":
                        # Cambios en el patrimonio: ..., controladora, no controladoras, total
                        if len(nums) >= 3 and len(divid) < 2:
                            divid.append((abs(nums[-3]), i + 1))
                    elif (anio, campo) not in ficha["valores"]:
                        for k, v in enumerate(nums[:2]):
                            v = v if campo in ("Patrimonio", "Ganancia", "gan_ai") else abs(v)
                            ficha["valores"][(anio - k, campo)] = v
                            ficha["paginas"][(anio - k, campo)] = i + 1
                    break
                previa = ""
    for k, (v, pg) in enumerate(divid):
        ficha["valores"][(anio - k, "Dividendos")] = v
        ficha["paginas"][(anio - k, "Dividendos")] = pg
    if not ficha["valores"]:
        ficha["error"] = "No se reconocieron las partidas; el formato del documento es distinto al esperado."
    return ficha


def unir_pdfs(fichas):
    """Convierte las fichas en tabla financiera, cuentas del último año y detalle para revisión."""
    val, det = {}, []
    for f in sorted(fichas, key=lambda x: x["anio"] or 0):
        for (a, c), v in f["valores"].items():
            val[(a, c)] = v       # el PDF más reciente prevalece (cifra reexpresada)
            det.append({"PDF": f["archivo"], "Año": a, "Partida": CUENTAS.get(c, c), "Valor": v, "Página": f["paginas"][(a, c)]})
    anios = sorted({a for a, c in val if c in COLS_FIN})
    fin = pd.DataFrame([[a] + [val.get((a, c), np.nan) for c in COLS_FIN[1:]] for a in anios], columns=COLS_FIN)
    ult = max(anios) if anios else None
    return fin, {k: val[(ult, k)] for k in CUENTAS if (ult, k) in val}, pd.DataFrame(det)


def pais_por_nombre(nombre):
    return detectar_pais(nombre)
