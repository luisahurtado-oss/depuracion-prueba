"""
app.py — Página web del gestor de depuración (Streamlit).
El equipo entra al link, sube el Excel del día y descarga la base depurada.
Las reglas viven en depurador.py; esta página solo muestra y descarga.
"""
from datetime import datetime

import streamlit as st

import depurador as dp

st.set_page_config(page_title="Depurador de datos bancarios", page_icon="🧹", layout="wide")

st.title("🧹 Depurador de datos bancarios para devoluciones")
st.markdown(
    "Sube la base del día **en Excel (.xlsx)** tal como sale del sistema. "
    "La herramienta corrige lo que puede y te dice qué registros hay que revisar a mano."
)

with st.expander("¿Qué revisa la herramienta?"):
    st.markdown(
        f"""
- **Nombre:** quita símbolos, números, emojis y espacios de más; repara tildes dañadas (Ã±, Ã©).
- **Teléfono:** deja 10 dígitos que empiecen por 3; quita +57, espacios y guiones.
- **Identificación:** quita puntos y letras (CC); marca vacías o en 0.
- **Cuenta:** quita guiones, espacios y el dígito de verificación; debe tener entre {dp.CUENTA_MIN} y {dp.CUENTA_MAX} dígitos.
- **Banco:** unifica el nombre y detecta Nequi/Daviplata reportados como Bancolombia/Davivienda.

En el Excel de salida: 🟨 **amarillo** = corregido automáticamente · 🟥 **rojo** = revisar a mano.
"""
    )

archivo = st.file_uploader("Arrastra aquí el archivo o haz clic para buscarlo", type=["xlsx"])

if archivo is not None:
    try:
        df = dp.leer_excel(archivo)
    except Exception as error:
        st.error(f"No pude leer el archivo. ¿Es un Excel .xlsx válido? Detalle: {error}")
        st.stop()

    if df.empty:
        st.warning("El archivo no tiene registros.")
        st.stop()

    with st.spinner(f"Depurando {len(df)} registros..."):
        try:
            depurado, cambiadas, errores = dp.depurar(df)
        except ValueError as error:
            st.error(str(error))
            st.info("Revisa que el archivo tenga los mismos encabezados de siempre.")
            st.stop()
        excel, tabla_resumen = dp.generar_excel(depurado, cambiadas, errores)

    total = len(depurado)
    listos = int((depurado["Estado depuración"] == "LISTO").sum())
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Registros", total)
    c2.metric(f"✅ Listos para devolución ({listos / total:.0%})", listos)
    c3.metric(f"⚠️ Para revisar ({(total - listos) / total:.0%})", total - listos)
    c4.metric("Celdas corregidas solas", len(cambiadas))

    nombre_salida = f"Base_depurada_{datetime.now():%Y-%m-%d_%H%M}.xlsx"
    st.download_button(
        "⬇️ Descargar base depurada (Excel)",
        data=excel,
        file_name=nombre_salida,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    pestana_revisar, pestana_listos, pestana_resumen = st.tabs(
        [f"⚠️ Para revisar ({total - listos})", f"✅ Listos ({listos})", "📊 Resumen"]
    )
    columnas_clave = [dp.COLUMNAS["nombre"], "Observaciones depuración"] + [
        c for k, c in dp.COLUMNAS.items() if k != "nombre" and c in depurado.columns]
    with pestana_revisar:
        st.dataframe(depurado.loc[depurado["Estado depuración"] == "REVISAR", columnas_clave],
                     use_container_width=True, hide_index=True)
    with pestana_listos:
        st.dataframe(depurado.loc[depurado["Estado depuración"] == "LISTO", columnas_clave],
                     use_container_width=True, hide_index=True)
    with pestana_resumen:
        st.dataframe(tabla_resumen, use_container_width=True, hide_index=True)

    st.caption("Los datos se procesan solo mientras la página está abierta; la herramienta no guarda los archivos.")
