"""Dashboard de crecimiento g y valor terminal. Ejecutar:  streamlit run app.py"""
import hashlib
import re

import altair as alt
import numpy as np
import pandas as pd
import streamlit as st

import aislamiento as ais
import informes as inf
import lectura as lec
import modelo as mod
from modelo import COLS_FIN, CUENTAS, METODOS, PAISES, pct

st.set_page_config(page_title="Crecimiento g y valor terminal", page_icon="📈", layout="wide")
ss = st.session_state


def cargar(datos, clave, caso_nuevo=True):
    """Instala los datos de un caso. Un caso nuevo no hereda nada: ni campos, ni archivos, ni resultados."""
    ss.datos = {"fin": pd.DataFrame({c: pd.Series(dtype=float) for c in COLS_FIN}), "cuentas": {}, "param": {}, "accion": None, "indice": None, **datos}
    ss.clave, ss.version = clave, ss.get("version", 0) + 1
    if caso_nuevo:
        ss.caso = ss.get("caso", 0) + 1       # forma parte de la clave de cada campo y cargador
    for k in ("res", "editado", "titular"):
        ss.pop(k, None)
    p = datos.get("param", {})
    for k in ("empresa", "indice_nombre", "moneda", "unidad"):
        ss[f"p_{k}"] = p.get(k) or ""
    for k in ("pais_empresa", "pais_indice"):
        ss[f"p_{k}"] = p.get(k) if p.get(k) in PAISES else None
    for k in ("rf", "gnom"):
        ss[f"p_{k}"] = float(p[k]) * 100 if p.get(k) is not None else None


@st.cache_data(show_spinner=False)
def _excel(b):
    return lec.leer_excel(b)


@st.cache_data(show_spinner=False)
def _bolsa(b, n):
    return lec.leer_bolsa(b, n)


@st.cache_data(show_spinner=False)
def _pdf(b, n):
    return lec.leer_pdf(b, n)


@st.cache_data(show_spinner=False)
def _plantilla():
    return lec.plantilla()


huella = lambda *bs: hashlib.md5(b"".join(bs)).hexdigest()

st.title("📈 Crecimiento g y valor terminal")
st.caption("Llene las tablas o suba un Excel. La app audita los datos, calcula g1 a g5 y gT, verifica el resultado y entrega el informe.")

with st.sidebar:
    st.header("Datos")
    fuente = st.radio("¿Cómo quiere ingresarlos?", ["Subir un Excel", "Llenar las tablas", "Ver el ejemplo"])
    st.download_button("Descargar plantilla Excel", _plantilla(), "plantilla_crecimiento_g.xlsx", width="stretch")
    st.header("Cálculo")
    metodo = st.radio("Fórmula del ROE", list(METODOS), format_func=METODOS.get,
                      help="El Excel base divide la ganancia entre (Pat_t + Pat_t-1/2). El promedio correcto es (Pat_t + Pat_t-1)/2. El informe compara ambos.")
    autor = st.text_input("Autor del informe")

# ---------------------------------------------------------------- 1. Datos
es_demo = fuente == "Ver el ejemplo"
if es_demo:
    if ss.get("clave") != "ejemplo":
        cargar(_excel(ais.EJEMPLO.read_bytes()), "ejemplo")
    st.info("Está viendo el ejemplo (Parque Arauco). Es de solo lectura: para analizar otra empresa, elija «Subir un Excel» o «Llenar las tablas».")
elif fuente == "Subir un Excel":
    arch = st.file_uploader("Plantilla llena o el archivo «Dashboard Crecimiento Tasa g.xlsx»", type=["xlsx", "xlsm"], key=f"excel_{ss.get('archivo_n', 0)}")
    if not arch:
        ss.pop("clave", None)      # al volver a subir el archivo se recargan todos los campos
        st.info("Suba el Excel para continuar. Si no lo tiene, descargue la plantilla en la barra lateral.")
        st.stop()
    h = huella(arch.getvalue())
    if ss.get("clave") != h:
        try:
            cargar(_excel(arch.getvalue()), h)
        except Exception as ex:  # noqa: BLE001
            st.error(f"No se pudo leer el Excel. {ex}")
            st.stop()
elif ss.get("clave") != "manual":
    cargar({}, "manual")

if not es_demo and st.button("Nueva empresa (borrar todo)"):
    ss.pop("clave", None)
    ss.archivo_n = ss.get("archivo_n", 0) + 1
    st.rerun()
d, caso = ss.datos, ss.caso
with st.sidebar.expander("Opciones avanzadas"):
    suav = st.selectbox("Años atípicos", ["Detectar y suavizar", "No suavizar", "Elegir los años"], key=f"suav_{caso}")
    anios_rm = st.number_input("Años del índice (0 = según las fechas)", 0.0, 50.0, 0.0, 0.5, key=f"anios_{caso}")
    st.caption("Solo si no tiene las tablas de bolsa:")
    rm_man = st.number_input("Rm anual (%)", value=None, format="%.2f", key=f"rm_{caso}")
    beta_man = st.number_input("Beta", value=None, format="%.4f", key=f"beta_{caso}")
t1, t2, t3, t4 = st.tabs(["1 · Empresa y tasas", "2 · Estados financieros", "3 · Tablas de bolsa", "4 · PDF de respaldo"])

with t4:
    st.write("Suba los 5 estados financieros de años alternados (por ejemplo 2016, 2018, 2020, 2022 y 2024). "
             "La app busca las partidas e indica la página de cada una. **Revise siempre los valores extraídos.**")
    subidos = st.file_uploader("Estados financieros en PDF", type=["pdf"], accept_multiple_files=True, key=f"pdf_{caso}", disabled=es_demo)
    fichas = []
    for i, a in enumerate(subidos or []):
        with st.spinner(f"Leyendo {a.name}…"):
            fichas.append(_pdf(a.getvalue(), a.name))
    if fichas:
        pfin, pcue, det = lec.unir_pdfs(fichas)
        for f in fichas:
            if f["error"]:
                st.warning(f"{f['archivo']}: {f['error']}")
        if len(det):
            st.dataframe(det, hide_index=True, width="stretch", column_config={"Valor": st.column_config.NumberColumn(format="localized"), "Año": st.column_config.NumberColumn(format="%d")})
            if st.button("Pasar estos valores a las tablas"):
                par = {k: ss.get(f"p_{k}") for k in ("empresa", "indice_nombre", "moneda", "unidad", "pais_empresa", "pais_indice")}
                par.update({k: ss[f"p_{k}"] / 100 for k in ("rf", "gnom") if ss.get(f"p_{k}") is not None})
                for k in ("moneda", "unidad"):
                    par[k] = par[k] or next((f[k] for f in fichas if f[k]), "")
                ult = int(pfin["Año"].max()) if len(pfin) else 0
                fin_act, cue_act = ss.get("editado", {}).get(ss.version, (d["fin"], d["cuentas"]))   # respeta lo escrito a mano
                viejo = fin_act.dropna(subset=["Año"])
                viejo = viejo[viejo[COLS_FIN[1:]].notna().any(axis=1)]
                une = pfin.set_index("Año").combine_first(viejo.set_index("Año")).reset_index()[COLS_FIN]
                cue = {**cue_act, **(pcue if not len(viejo) or ult >= viejo["Año"].max() else {})}
                ss.pendiente = ({"fin": une, "cuentas": cue, "param": par, "accion": d["accion"], "indice": d["indice"]}, ss.clave)
                st.rerun()
if "pendiente" in ss:          # se aplica antes de dibujar los campos
    cargar(*ss.pop("pendiente"), caso_nuevo=False)
    d = ss.datos
v = ss.version

with t1:
    a, b = st.columns(2)
    empresa = a.text_input("Empresa", key="p_empresa", disabled=es_demo)
    indice_nombre = b.text_input("Índice bursátil", key="p_indice_nombre", disabled=es_demo, placeholder="IPSA, S&P/BVL…")
    pais_e = a.selectbox("País de la empresa", PAISES, index=None, placeholder="Elija un país", key="p_pais_empresa", disabled=es_demo)
    pais_i = b.selectbox("País del índice", PAISES, index=None, placeholder="Elija un país", key="p_pais_indice", disabled=es_demo)
    moneda = a.text_input("Moneda", key="p_moneda", disabled=es_demo, placeholder="Pesos chilenos")
    unidad = b.text_input("Unidad", key="p_unidad", disabled=es_demo, placeholder="Miles")
    rf = a.number_input("Tasa libre de riesgo Rf (%)", key="p_rf", disabled=es_demo, value=None, format="%.2f", help="Rendimiento del bono soberano a largo plazo del país (banco central).")
    gnom = b.number_input("Crecimiento nominal del país (%)", key="p_gnom", disabled=es_demo, value=None, format="%.2f", help="Crecimiento real del PIB más inflación esperada.")

with t2:
    st.write("Atribuible a los propietarios de la controladora, todo en la misma unidad. La primera fila es el saldo inicial: solo lleva patrimonio.")
    base = d["fin"][COLS_FIN].astype(float)
    if base.empty:
        u = pd.Timestamp.today().year - 1
        base = pd.DataFrame({"Año": np.arange(u - 10, u + 1, dtype=float), **{c: np.nan for c in COLS_FIN[1:]}})
    fin = st.data_editor(base, num_rows="dynamic", hide_index=True, width="stretch", key=f"fin_{v}", disabled=es_demo,
                         column_config={"Año": st.column_config.NumberColumn(format="%d", step=1), **{c: st.column_config.NumberColumn(format="localized") for c in COLS_FIN[1:]}})
    st.write("**Partidas del último año.** Deje vacío lo que no tenga; escriba 0 solo si el valor es cero.")
    cdf = pd.DataFrame({"Partida": list(CUENTAS.values()), "Valor": [d["cuentas"].get(k, np.nan) for k in CUENTAS]}).astype({"Valor": float})
    ced = st.data_editor(cdf, hide_index=True, width="stretch", disabled=True if es_demo else ["Partida"], key=f"cue_{v}", column_config={"Valor": st.column_config.NumberColumn(format="localized")})
    cuentas = dict(zip(CUENTAS, ced["Valor"]))
    ss.editado = {v: (fin, cuentas)}

with t3:
    st.write("Use la serie histórica diaria de ambos (por ejemplo, la descarga de Investing.com), con las mismas fechas.")
    series = {}
    for col, k, nom in zip(st.columns(2), ("accion", "indice"), ("la empresa", "el índice")):
        with col:
            up = st.file_uploader(f"Tabla de {nom} (.csv o .xlsx)", type=["csv", "xlsx"], key=f"up_{k}_{caso}", disabled=es_demo)
            df = d[k]
            if up:
                try:
                    df = _bolsa(up.getvalue(), up.name)
                    otro = mod.detectar_pais(up.name) if k == "indice" else None
                    if otro and otro != pais_i:
                        st.warning(f"Por el nombre del archivo, el índice parece de {otro}.")
                except Exception as ex:  # noqa: BLE001
                    st.error(f"No se pudo leer la tabla. {ex}")
                    df = None
            if df is None:
                with st.expander("O pegue los datos aquí"):
                    peg = st.data_editor(pd.DataFrame({"Fecha": pd.Series([""] * 5, dtype=str), "Precio": pd.Series([""] * 5, dtype=str)}), num_rows="dynamic", hide_index=True, key=f"peg_{k}_{v}", width="stretch")
                    peg = peg[peg["Fecha"].fillna("").str.strip() != ""]
                    if len(peg) > 1:
                        df = lec.ordenar_bolsa(peg)
            if df is not None and len(df):
                st.success(f"{len(df):,} días: {df['Fecha'].min():%d/%m/%Y} a {df['Fecha'].max():%d/%m/%Y}")
                st.dataframe(df.head(200).assign(Var=df["Var"] * 100), hide_index=True, height=220, width="stretch",
                             column_config={"Fecha": st.column_config.DateColumn(format="DD/MM/YYYY"), "Var": st.column_config.NumberColumn("Var. %", format="%.2f")})
            series[k] = df

elegidos = "auto" if suav.startswith("Detectar") else "no"
if suav == "Elegir los años":
    ops = sorted({int(x) for x in fin["Año"].dropna()})
    elegidos = st.multiselect("Años que se suavizan con Beta", ops)

# ---------------------------------------------------------------- 2. Bucle
firma = huella(fin.to_json().encode(), ced.to_json().encode(), repr((es_demo, empresa, indice_nombre, pais_e, pais_i, moneda, unidad, rf, gnom, metodo, elegidos, anios_rm, rm_man, beta_man, autor)).encode(),
               repr([(f["archivo"], sorted(f["valores"].items())) for f in fichas]).encode(), *[b"" if s is None else pd.util.hash_pandas_object(s).values.tobytes() for s in series.values()])
st.divider()
nombre, confirma = empresa.strip(), True
if ss.get("titular") and nombre and nombre != ss.titular:
    confirma = st.checkbox(f"Confirmo que todas las tablas cargadas son de {nombre} y no de {ss.titular}", key=f"conf_{caso}_{nombre}")
    if not confirma:
        st.warning(f"Cambió el nombre de {ss.titular} a {nombre}, pero las tablas siguen siendo las mismas. Confirme, o pulse «Nueva empresa (borrar todo)».")
if st.button("Ejecutar el modelo", type="primary", width="stretch", disabled=not confirma) or (es_demo and "res" not in ss):
    ss.pop("res", None)
    try:
        with st.spinner("Auditando, calculando y verificando…"):
            paq = ais.generar(mod.Entrada(
                fin=fin, cuentas=cuentas, rf=None if rf is None else rf / 100, gnom=None if gnom is None else gnom / 100, accion=series["accion"], indice=series["indice"],
                empresa=nombre, indice_nombre=indice_nombre.strip(), pais_empresa=pais_e or "", pais_indice=pais_i or "", moneda=moneda.strip(), unidad=unidad.strip(),
                anios_rm=anios_rm, metodo=metodo, suavizar=elegidos, rm_manual=None if rm_man is None else rm_man / 100, beta_manual=beta_man, pdfs=fichas, es_demo=es_demo), autor)
            ss.res, ss.titular = (firma, paq), nombre
    except ais.EntradaInvalida as ex:
        st.error("No se generó el informe:\n\n" + "\n".join(f"- {q}" for q in ex.motivos))
        st.stop()
    except mod.DatosInsuficientes as ex:
        st.error(str(ex))
        st.stop()
if "res" not in ss:
    st.stop()
if ss.res[0] != firma:             # un resultado viejo nunca se muestra junto a datos nuevos
    st.warning("Cambió algún dato u opción. Pulse «Ejecutar el modelo» para ver el resultado actualizado.")
    st.stop()
r, w, p, x = ss.res[1].resultado, ss.res[1].word, ss.res[1].pdf, ss.res[1].excel

# ---------------------------------------------------------------- 3. Dashboard
st.header(("Ejemplo: d" if es_demo else "D") + f"ashboard de {r.entrada.empresa}")
a0 = int(r.tabla["Año"].iloc[-1])
for i, (c, (k, val)) in enumerate(zip(st.columns(6), r.g.items()), 1):
    c.metric(f"{k} ({a0 + i})" if k != "gT" else "gT (terminal)", pct(val))

eje = alt.Axis(format=".1%", title=None, gridColor="#e6e6e6", domain=False, ticks=False)
c1, c2 = st.columns(2)
with c1:
    st.subheader("Extrapolación")
    lg = r.extrap.rename(columns={"Histórico": "g histórica"}).melt("Año", ["g histórica", "Extrapolación"], "Serie", "Tasa").dropna()
    st.altair_chart(alt.Chart(lg).mark_line(point=alt.OverlayMarkDef(size=60), strokeWidth=2).encode(
        x=alt.X("Año:O", title=None, axis=alt.Axis(labelAngle=0, labelOverlap=True)), y=alt.Y("Tasa:Q", axis=eje),
        color=alt.Color("Serie:N", sort=["g histórica", "Extrapolación"], scale=alt.Scale(domain=["g histórica", "Extrapolación"], range=[inf.AZUL, inf.NARANJA]), legend=alt.Legend(orient="top", title=None)),
        tooltip=["Año:O", "Serie:N", alt.Tooltip("Tasa:Q", format=".2%")]).properties(height=320), width="stretch")
with c2:
    st.subheader("Valor terminal por escenario")
    vt = pd.DataFrame([(k, p_, y) for k, z in r.escenarios.items() for p_, y in (("Inicio", 0.0), ("Valor terminal", z))], columns=["Escenario", "Punto", "Tasa"])
    esc = list(inf.COLOR_ESC)
    st.altair_chart(alt.Chart(vt).mark_line(point=alt.OverlayMarkDef(size=60), strokeWidth=2).encode(
        x=alt.X("Punto:N", title=None, axis=alt.Axis(labelAngle=0)), y=alt.Y("Tasa:Q", axis=eje),
        color=alt.Color("Escenario:N", scale=alt.Scale(domain=esc, range=list(inf.COLOR_ESC.values())), legend=alt.Legend(orient="top", title=None)),
        tooltip=["Escenario:N", alt.Tooltip("Tasa:Q", format=".2%")]).properties(height=320), width="stretch")
    st.caption(" · ".join(f"{k}: {pct(z)}" for k, z in r.escenarios.items()))

st.subheader("Análisis")
for q in r.analisis:
    t, _, resto = q.partition(". ")
    st.markdown(f"**{t}.** {resto}")

with st.expander("Ver cálculos: ROE, regresiones, CAPM, WACC y sensibilidad"):
    f = lambda df, pc, **k: st.dataframe(df.style.format({c: "{:.2%}" for c in pc} | k, na_rep="—"), hide_index=True, width="stretch")
    f(r.tabla[["Año", "ROE", "Payout", "g sin ajuste", "g", "Ajustado"]], ["ROE", "Payout", "g sin ajuste", "g"])
    f(r.modelos, ["Peso"], b0="{:.5f}", b1="{:.5f}", R2="{:.4f}")
    z = r.vt
    st.dataframe(pd.DataFrame([[k, pct(z[c]) if c != "Beta" else f"{z[c]:.4f}"] for k, c in (("Rm", "Rm"), ("Rf", "Rf"), ("Beta", "Beta"), ("Ke", "Ke"), ("Kd", "Kd"), ("Tax", "Tax"), ("WACC", "WACC"), ("Crecimiento nominal", "Gnom"), ("Restricción", "Restriccion"), ("Media extrapolada", "Media"))], columns=["Concepto", "Valor"]), hide_index=True, width="stretch")
    f(r.extrap, ["Histórico", "Lineal", "Logarítmica", "Sinusoidal", "Extrapolación"])
    f(r.comparacion, list(r.g)); f(r.sensibilidad, list(r.g))
with st.expander("Ver el bucle de ejecución y las verificaciones"):
    st.dataframe(pd.DataFrame(r.bitacora, columns=["Vuelta", "Pasada", "Resultado"]), hide_index=True, width="stretch")
    for q in r.correcciones:
        st.write("🔧", q)
    for q, ok in r.verificaciones:
        st.write("✅" if ok else "❌", q)

st.subheader("⚠️ Advertencia")
{"Baja": st.error, "Media": st.warning, "Alta": st.success}[r.fiabilidad](mod.texto_cierre(r))
st.markdown("**7.1 Estado de los datos**")
st.table(pd.DataFrame([[{"Completo": "✅", "Estimado": "🟠", "Falta": "🔴"}[q[1]] + " " + q[1], q[0], q[2]] for q in r.control], columns=["Estado", "Dato", "Detalle"]).set_index("Estado"))
if r.avisos:
    st.markdown("**7.2 Hallazgos y efecto en el resultado**")
    st.table(pd.DataFrame([[{"Alta": "🔴", "Media": "🟠", "Baja": "🔵"}[a.nivel] + " " + a.nivel, f"**{a.tema}.** {a.detalle}", a.efecto] for a in r.avisos],
                          columns=["Nivel", "Hallazgo", "Efecto en el resultado"]).set_index("Nivel"))

st.subheader("Conclusión")
st.write(mod.texto_conclusion(r))
st.subheader("Descargar el informe")
n = re.sub(r"[^\w-]+", "_", r.entrada.empresa).strip("_") or "empresa"
n = ("EJEMPLO_" if es_demo else "") + n
a, b, c = st.columns(3)
a.download_button("Word", w, f"informe_{n}.docx", width="stretch")
b.download_button("PDF", p, f"informe_{n}.pdf", mime="application/pdf", width="stretch")
c.download_button("Excel", x, f"informe_{n}.xlsx", width="stretch")
