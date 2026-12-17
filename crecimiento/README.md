# Crecimiento g y valor terminal

App de Streamlit que automatiza el libro `Dashboard Crecimiento Tasa g.xlsx`: recibe tablas, un Excel o PDF, calcula g1 a g5 y gT, y entrega el informe en Word, PDF o Excel.

## Publicarla
1. En GitHub, cree un repositorio nuevo (por ejemplo `dashboard-crecimiento-g`).
2. Descomprima el ZIP. En el repositorio pulse **Add file → Upload files** y arrastre **los archivos sueltos**, no la carpeta. `app.py` debe quedar en la raíz.
3. En <https://share.streamlit.io> pulse **Create app**, elija el repositorio, la rama `main` y el archivo `app.py`, y pulse **Deploy**.

En su computadora: `pip install -r requirements.txt` y luego `streamlit run app.py`.

## Usarla
1. Elija **Subir un Excel** (la plantilla de la app o el propio dashboard), **Llenar las tablas** o **Ver el ejemplo**.
2. Complete empresa, índice, países, moneda, unidad, Rf y el crecimiento nominal del país. La app no los busca: tómelos del banco central.
3. Opcional: suba los 5 PDF de estados financieros. Revise los valores extraídos antes de pasarlos a las tablas.
4. Pulse **Ejecutar el modelo** y descargue el informe.

## El bucle (hasta 3 vueltas)
| Pasada | Qué hace |
|---|---|
| 1. Auditoría | Faltantes, años no alternados, país, moneda y unidad, precios ilógicos, variaciones extremas, «Change %» contra precio, cuadre del patrimonio |
| 2. Cálculo | ROE, payout, g, tres regresiones ponderadas por R², Beta, CAPM, WACC, restricción y escenarios |
| 3. Verificación | Recalcula por otro camino. Si la auditoría corrigió algo, se repite todo |

## Fórmulas
- g = ROE × (1 − payout)
- Año atípico (g ≤ 0, payout fuera de 0-100 %, o ROE menor al 40 % o mayor al 250 % de la mediana): g = g del año normal más cercano × w + g propia × (1 − w), con w = 1/(1 + Beta). Reproduce el ajuste manual de 2020 y 2021 del Excel.
- Rm = Π(1 + r)^(1/años) − 1; Beta = covarianza / varianza poblacional; Ke = Rf + Beta × (Rm − Rf)
- Restricción = mínimo entre WACC, Ke y crecimiento nominal
- Promedio = media extrapolada, o restricción − 1 punto si la supera; optimista = media entre promedio y restricción; pesimista = promedio / 2; gT = media de los tres

## Diferencias con el Excel original
- **ROE.** El Excel usa `Ganancia/(Pat_t + Pat_t-1/2)`. Faltan paréntesis para que sea un promedio. La app replica el Excel por defecto y ofrece la versión corregida; el informe muestra ambas.
- **Columnas ŷ** logarítmica y sinusoidal: en el Excel están intercambiados b0 y b1. No afecta a g1-g5 ni a gT, porque la extrapolación usa los coeficientes correctos.

## Límites
Los PDF escaneados no se leen. La extracción busca los nombres de partidas NIIF habituales; si un documento usa otros, escriba esas cifras a mano. Uso académico; no es una recomendación de inversión.

## Separación entre el ejemplo y su empresa
- El ejemplo es de solo lectura, y sus informes salen marcados como EJEMPLO.
- Cada empresa es un caso nuevo: no hereda campos, PDF, tablas, opciones ni resultados. **Nueva empresa (borrar todo)** empieza de cero.
- Si un dato obligatorio falta, la app lo pide; no pone un valor por defecto.
- Si alguna cifra o serie es idéntica a la del ejemplo, la app no genera el informe e indica cuál reemplazar.
- El punto 7 se arma con reglas fijas: 7.1 muestra el estado de cada dato y 7.2, los hallazgos. Los mismos datos dan siempre el mismo texto.
- Pruebas: `pip install pytest` y `python -m pytest -q`.

## Archivos
`aislamiento.py` validación y única vía de exportación · `test_aislamiento.py` pruebas · `app.py` interfaz · `modelo.py` cálculo y auditoría · `lectura.py` Excel, CSV y PDF · `informes.py` Word, PDF y Excel · `datos_ejemplo.xlsx` ejemplo
