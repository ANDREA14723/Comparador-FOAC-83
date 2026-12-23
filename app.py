# -*- coding: utf-8 -*-
"""
TRAZABILIDAD FO-AC-83 MES A MES

Sube los FO-AC-83 (Reporte de personal) de varios meses de un mismo contrato.
La app arma la trazabilidad de cada persona (cédula) mes a mes y muestra las
alertas: retirados que vuelven a aparecer como ingreso o antiguo, personas que
desaparecen sin reportar retiro, nuevos que ya estaban, antiguos sin historia,
cuadro resumen que no cuadra, periodos sin reporte, etc.

Ejecutar:  streamlit run app.py
"""
import pandas as pd
import streamlit as st

import foac83 as F

st.set_page_config(page_title="Trazabilidad FO-AC-83", page_icon="🔁", layout="wide")
st.title("🔁 Trazabilidad mes a mes del FO-AC-83")
st.caption("Compara los reportes de personal de un contrato y evidencia errores entre un mes y otro. "
           "Versión en línea: los archivos que subas viajan a un servidor externo. Usa solo datos de prueba.")

archivos = st.file_uploader("Sube los FO-AC-83 en Excel (todos los meses que quieras comparar)",
                            type=["xlsx", "xlsm"], accept_multiple_files=True)
if not archivos:
    st.info("Puedes subir los archivos en cualquier orden: la app los ordena por el periodo del informe "
            "(celdas DESDE / HASTA del formato).")
    st.stop()


@st.cache_data(show_spinner=False)
def leer(nombre, data):
    return F.leer_foac83(data, nombre)


with st.spinner("Leyendo reportes…"):
    reportes = [leer(a.name, a.getvalue()) for a in archivos]

malos = [r for r in reportes if r["errores"] or not r["personas"]]
for r in malos:
    st.error(f"**{r['archivo']}**: " + ("; ".join(r["errores"]) or "no se encontró personal."))
reportes = [r for r in reportes if r not in malos]
if not reportes:
    st.stop()

contratos = sorted({r["contrato_clave"] for r in reportes})
if len(contratos) > 1:
    st.warning("Subiste reportes de **varios contratos**. Elige cuál revisar.")
    contrato = st.selectbox("Contrato", contratos)
    reportes = [r for r in reportes if r["contrato_clave"] == contrato]
else:
    contrato = contratos[0]

# periodos repetidos
vistos = {}
for r in sorted(reportes, key=lambda r: r["desde"] or r["hasta"] or F.dt.date.min):
    if r["periodo"] in vistos:
        st.warning(f"El periodo **{r['periodo']}** está en dos archivos: {vistos[r['periodo']]} y {r['archivo']}. "
                   f"Se usa el último.")
    vistos[r["periodo"]] = r["archivo"]
reportes = list({r["periodo"]: r for r in sorted(reportes, key=lambda r: r["desde"] or r["hasta"] or F.dt.date.min)}.values())

t = F.trazabilidad(reportes)
reps = t["reportes"]
alertas = t["alertas"]

st.subheader(f"Contrato {contrato} · {reps[-1].get('contratista') or ''}")
st.caption("Periodos: " + " → ".join(f"{r['periodo']} ({r['desde']:%d/%m} a {r['hasta']:%d/%m})"
                                       if r["desde"] and r["hasta"] else r["periodo"] for r in reps))
n_alta = int((alertas["Severidad"] == "ALTA").sum()) if not alertas.empty else 0
n_media = int((alertas["Severidad"] == "MEDIA").sum()) if not alertas.empty else 0
c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("Reportes", len(reps))
c2.metric("Personas distintas", t.get("personas", len(t["matriz"])))
c3.metric("Activos último mes", int(t["movimientos"]["Activos al cierre (N+A)"].iloc[-1]))
c4.metric("🔴 Alertas altas", n_alta)
c5.metric("🟡 Alertas medias", n_media)

st.download_button("⬇️ Descargar trazabilidad en Excel", F.excel_trazabilidad(t),
                   file_name=f"trazabilidad_FOAC83_{contrato}.xlsx",
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")

tab1, tab2, tab5, tab6, tab7, tab3, tab4 = st.tabs(["🚨 Alertas", "🔁 Trazabilidad por persona", "🔎 Comparar campo por campo",
                                                    "↔️ Comparar dos informes", "🏢 Vinculación y empleador",
                                                    "📊 Movimientos por mes", "📁 Reportes cargados"])

COLOR_SEV = {"ALTA": "background-color:#FDE2E2", "MEDIA": "background-color:#FFF4CC",
             "BAJA": "background-color:#E8F0FB", "INFO": "background-color:#F2F2F2"}


def estilo(df, func, cols):
    try:
        return df.style.map(func, subset=cols)
    except AttributeError:
        return df.style.applymap(func, subset=cols)


with tab1:
    if alertas.empty:
        st.success("No se encontraron alertas. 🎉")
    else:
        a1, a2, a3 = st.columns(3)
        sev = a1.multiselect("Severidad", ["ALTA", "MEDIA", "BAJA", "INFO"], default=["ALTA", "MEDIA"])
        tipos = sorted(alertas["Tipo de alerta"].unique())
        tipo = a2.multiselect("Tipo de alerta", tipos)
        per = a3.multiselect("Periodo", [p for p in t["periodos"] if p in set(alertas["Periodo"])])
        df = alertas[alertas["Severidad"].isin(sev)] if sev else alertas
        if tipo:
            df = df[df["Tipo de alerta"].isin(tipo)]
        if per:
            df = df[df["Periodo"].isin(per)]
        resumen = alertas.groupby(["Severidad", "Tipo de alerta"]).size().reset_index(name="Cantidad")
        resumen["_o"] = resumen["Severidad"].map({"ALTA": 0, "MEDIA": 1, "BAJA": 2, "INFO": 3})
        with st.expander("Resumen de alertas por tipo", expanded=True):
            st.dataframe(estilo(resumen.sort_values(["_o", "Cantidad"], ascending=[True, False]).drop(columns="_o"),
                                lambda v: COLOR_SEV.get(v, ""), ["Severidad"]),
                         hide_index=True, use_container_width=True)
        st.dataframe(estilo(df.drop(columns=["Archivo"]), lambda v: COLOR_SEV.get(v, ""), ["Severidad"]),
                     hide_index=True, use_container_width=True, height=min(700, 38 * (len(df) + 1) + 4))

with tab2:
    st.caption("**N** nuevo · **A** antiguo · **R** retiro · **IR** ingreso-retiro · **I** inactivo · "
               "**R→N** retiro e ingreso en el mismo mes · **·rot** personal rotativo · vacío = no aparece en ese reporte. "
               "Quien tiene dos cargos sale en **una fila por cargo** (columna Cargos: 1 de 2, 2 de 2).")
    m = t["matriz"].copy()
    b1, b2 = st.columns([2, 1])
    q = b1.text_input("Buscar por nombre o cédula")
    solo = b2.checkbox("Solo personas con alertas", value=False)
    if q:
        qn = F.norm(q)
        m = m[m["Nombre"].map(F.norm).str.contains(qn, regex=False) | m["Clave"].map(
            lambda k: any((F.solo_digitos(q) or "§") in c for c in t["cedulas"].get(k, {})))]
    if solo:
        m = m[m["Alertas"] > 0]
    COLOR_COD = {"N": "#C6EFCE", "A": "#DDEBF7", "R": "#F8CBAD", "IR": "#FFE699", "I": "#D9D9D9", "R→N": "#E4DFEC", "R→IR": "#E4DFEC", "A+N": "#D9EAD3"}

    def col_cod(v):
        base = str(v).replace("·rot", "")
        return f"background-color:{COLOR_COD[base]};text-align:center" if base in COLOR_COD else ""

    st.dataframe(estilo(m.drop(columns=["Clave"], errors="ignore"), col_cod, t["periodos"]), hide_index=True, use_container_width=True,
                 height=min(700, 38 * (len(m) + 1) + 4))

    st.markdown("#### Historial de una persona")
    mp = m.drop_duplicates("Clave")  # la matriz trae una fila por cargo; aquí va una por persona
    opciones = [f"{r['Nombre']} · {r['Cédula']}" for _, r in mp.iterrows()]
    claves = dict(zip(opciones, mp["Clave"]))
    if opciones:
        sel = st.selectbox("Persona", opciones)
        clave = claves[sel]
        ced = sel.split("·")[-1].strip()
        filas = []
        for per in t["periodos"]:
            actual = t["historial"][clave].get(per)
            # si se retiró y volvió a ingresar en el mismo mes se muestran las dos filas
            previa = [actual["retiro_mismo_mes"]] if actual and actual.get("retiro_mismo_mes") else []
            for p in previa + (F._filas(actual) or [None]):
                fila = {"Periodo": per, "Sección": p["seccion"] + (" (rotativo)" if p["grupo"] == "ROTATIVO" else "")
                        if p else "— no aparece —"}
                fila["Cédula"] = p["cedula"] if p else ""
                for k, etq, _, _ in F.CAMPOS:
                    fila[etq] = (p["cargo"] if k == "cargo" else F.mostrar(p, k)) if p else ""
                fila["Fecha retiro"] = f"{p['fecha_retiro']:%d/%m/%Y}" if p and p["fecha_retiro"] else ""
                fila["Examen egreso"] = F.mostrar(p, "apto_egreso") if p else ""
                fila["Fila"] = p["fila"] if p else ""
                filas.append(fila)
        hdf = pd.DataFrame(filas)

        def marca_cambio(col):
            vals = [v for v in col if v not in ("", None)]
            if col.name in ("Periodo", "Sección", "Fila") or not F.varia(vals, col.name):
                return [""] * len(col)
            return ["background-color:#FFE699" if v not in ("", None) else "" for v in col]
        st.caption("En amarillo: datos que no son iguales en todos los informes donde aparece la persona.")
        st.dataframe(hdf.style.apply(marca_cambio), hide_index=True, use_container_width=True)
        if not alertas.empty:
            nom_sel = sel.split("·")[0].strip()
            ap = alertas[alertas["Cédula"].isin(list(t["cedulas"].get(clave, {ced: []}))) & alertas["Nombre"].map(
                lambda n: not n or F._parecido_nombre(n, nom_sel) >= 0.5)]
            for _, a in ap.iterrows():
                icono = {"ALTA": "🔴", "MEDIA": "🟡", "BAJA": "🔵", "INFO": "⚪"}[a["Severidad"]]
                st.markdown(f"{icono} **{a['Periodo']} · {a['Tipo de alerta']}:** {a['Detalle']}")

with tab3:
    mv = t["movimientos"].copy()
    mv["Desde"] = mv["Desde"].map(lambda d: f"{d:%d/%m/%Y}" if d else "")
    mv["Hasta"] = mv["Hasta"].map(lambda d: f"{d:%d/%m/%Y}" if d else "")
    st.dataframe(mv.drop(columns=["Archivo"]), hide_index=True, use_container_width=True)
    st.caption("**Esperado** = activos del mes anterior + nuevos − los que estaban activos y salieron "
               "(retiro o ingreso-retiro). Si la **Diferencia** no es 0, alguien entró o salió sin reportarse bien.")
    graf = t["movimientos"].set_index("Periodo")[["Nuevos", "Retiros", "Activos al cierre (N+A)"]]
    st.bar_chart(graf, stack=False)

with tab4:
    st.dataframe(pd.DataFrame([{
        "Archivo": r["archivo"], "Hoja": r.get("hoja", ""), "Periodo": r["periodo"],
        "Desde": f"{r['desde']:%d/%m/%Y}" if r["desde"] else "", "Hasta": f"{r['hasta']:%d/%m/%Y}" if r["hasta"] else "",
        "Contrato": r["contrato"], "Contratista": r.get("contratista", ""), "Personas en la lista": len(r["personas"]),
        "Cuadro resumen": r["resumen"].get("total", ""), "Celda TOTAL": r.get("total_formato", "")} for r in reps]),
        hide_index=True, use_container_width=True)


# ------------------------------------------------------------------ comparación campo por campo
ETQS = [e for _, e, _, _ in F.CAMPOS]
datos = t.get("datos", pd.DataFrame())
cambios = t.get("cambios", pd.DataFrame())

with tab5:
    st.caption("Compara cada dato de cada persona entre todos los informes: empleador, tipo de vinculación, cargo, "
               "fechas, ARL, EPS, AFP, examen de ingreso y radicados de hoja de vida y documentos de ingreso.")
    if datos.empty:
        st.info("No hay datos para comparar.")
    else:
        conteo = (cambios.groupby("Campo").agg(Personas=("Cédula", "nunique"), Cambios=("Cédula", "size")).reindex(ETQS)
                  .fillna(0).astype(int).reset_index() if not cambios.empty else pd.DataFrame({"Campo": ETQS, "Personas": 0, "Cambios": 0}))
        conteo["Resultado"] = conteo["Personas"].map(lambda n: "✅ Igual en todos los informes" if n == 0 else f"⚠️ Cambia en {n} persona(s)")
        st.dataframe(conteo, hide_index=True, use_container_width=True, height=38 * (len(conteo) + 1) + 4)

        c1, c2 = st.columns([1, 1])
        campo = c1.selectbox("Ver un campo persona por persona", ETQS, index=ETQS.index("Empleador"))
        solo_c = c2.checkbox("Solo personas en las que cambia", value=False)
        piv = datos.pivot_table(index=["Clave"], columns="Periodo", values=campo, aggfunc="first").reindex(columns=t["periodos"])
        ficha = datos.drop_duplicates("Clave", keep="last").set_index("Clave")
        piv.insert(0, "Nombre", ficha["Nombre"].reindex(piv.index))
        piv.insert(0, "Cédula", ficha["Cédula"].reindex(piv.index))
        piv = piv.reset_index(drop=True).fillna("")
        piv["¿Cambia?"] = piv[t["periodos"]].apply(lambda r: "CAMBIA" if F.varia(list(r), campo) else "Igual", axis=1)
        if solo_c:
            piv = piv[piv["¿Cambia?"] == "CAMBIA"]
        st.dataframe(estilo(piv.sort_values(["¿Cambia?", "Nombre"]), lambda v: "background-color:#F8CBAD;font-weight:bold"
                            if v == "CAMBIA" else ("background-color:#C6EFCE" if v == "Igual" else ""), ["¿Cambia?"]),
                     hide_index=True, use_container_width=True, height=min(700, 38 * (len(piv) + 1) + 4))

        st.markdown("#### Lista de todos los cambios")
        if cambios.empty:
            st.success("Ningún dato cambió entre informes. 🎉")
        else:
            st.dataframe(estilo(cambios, lambda v: COLOR_SEV.get(v, ""), ["Severidad"]), hide_index=True,
                         use_container_width=True, height=min(600, 38 * (len(cambios) + 1) + 4))

with tab6:
    if len(t["periodos"]) < 2:
        st.info("Sube al menos dos informes para compararlos.")
    else:
        c1, c2, c3 = st.columns(3)
        pa = c1.selectbox("Informe A", t["periodos"], index=len(t["periodos"]) - 2)
        pb = c2.selectbox("Informe B", t["periodos"], index=len(t["periodos"]) - 1)
        opciones_g = ["Radicados"] + [g for g in F.GRUPOS_CAMPOS if g != "Radicados"] + ["Todo"]
        grupo = c3.selectbox("Qué comparar", opciones_g)
        solo_d = st.checkbox("Solo personas con diferencias", value=False, key="solo_d")
        ks = [k for k, *_ in F.CAMPOS if k != "nombre"] if grupo == "Todo" else F.GRUPOS_CAMPOS[grupo]
        res = F.comparar_par(t, pa, pb, ks)
        comp = res["tabla"]
        (st.success if res["cambian"] == 0 else st.warning)(res["mensaje"])
        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("En ambos informes", res["personas"])
        m2.metric("Celdas que cambian", res["cambian"])
        m3.metric("Personas con cambio", res["personas_con_cambio"])
        m4.metric("HV registrado como DI", res["hv_como_di"])
        m5.metric(f"Nuevos en {pb}", len(res["solo_b"]))
        if not comp.empty:
            if solo_d:
                comp = comp[comp["Diferencias"] != ""]

            def pinta(v):
                return {"CAMBIA": "background-color:#FFE699;font-weight:bold", "OK": "background-color:#C6EFCE",
                        "SÍ - REVISAR": "background-color:#F8CBAD;font-weight:bold"}.get(v, "")
            cols_m = [c for c in comp.columns if c.startswith("¿")]
            st.caption("**OK** = igual en los dos informes · **CAMBIA** = distinto · "
                       "**SÍ - REVISAR** = el radicado de salida de documentos de ingreso es el mismo de la hoja de vida.")
            st.dataframe(estilo(comp, pinta, cols_m), hide_index=True, use_container_width=True,
                         height=min(700, 38 * (len(comp) + 1) + 4))
        if not res["solo_a"].empty or not res["solo_b"].empty:
            x1, x2 = st.columns(2)
            x1.markdown(f"**Solo en {pa}** (no comparables)")
            x1.dataframe(res["solo_a"], hide_index=True, use_container_width=True)
            x2.markdown(f"**Solo en {pb}** (nuevos, no comparables)")
            x2.dataframe(res["solo_b"], hide_index=True, use_container_width=True)

with tab7:
    st.markdown("#### Tipo de vinculación por informe")
    st.dataframe(t.get("vinculacion", pd.DataFrame()), hide_index=True, use_container_width=True)
    st.markdown("#### Empleadores")
    st.caption("Cada persona se cuenta con el último informe en que aparece. La ARL de los trabajadores laborales la escoge "
               "el empleador, por eso todos los laborales de una misma empresa deberían estar en la misma ARL.")
    emp = t.get("empleadores", pd.DataFrame())
    if not emp.empty:
        st.dataframe(estilo(emp, lambda v: "background-color:#FFE699" if v == "NO" else "",
                            ["Es el contratista / interventor del formato"]), hide_index=True, use_container_width=True)
    if not alertas.empty:
        ae = alertas[alertas["Tipo de alerta"].isin(["Mismo empleador escrito de dos formas", "Empleador escrito distinto",
                                                    "Cambió: Empleador", "Cambió: Tipo de vinculación",
                                                    "Laborales del mismo empleador en ARL distintas"])]
        if ae.empty:
            st.success("Nadie cambió de empleador ni de tipo de vinculación entre informes.")
        else:
            st.dataframe(estilo(ae.drop(columns=["Archivo"]), lambda v: COLOR_SEV.get(v, ""), ["Severidad"]),
                         hide_index=True, use_container_width=True)
