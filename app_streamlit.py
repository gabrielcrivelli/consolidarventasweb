# app_streamlit.py
import io
import tempfile
from datetime import datetime
from pathlib import Path

import streamlit as st

from core_consolidacion import (
    parsear_nombre_archivo,
    consolidar_datos,
    generar_reportes,
    MESES_ES,
)

st.set_page_config(
    page_title="Consolidador de Ventas",
    layout="wide",
)

st.title("Consolidador de Ventas (Web)")

st.markdown(
    """
Subí los archivos Excel de ventas (1 archivo = 1 mes x sucursal), 
elige el año, los meses a procesar y las hojas de salida. 
Al final podrás descargar un Excel consolidado listo para análisis.
"""
)

# === Entrada: archivos ===
uploaded_files = st.file_uploader(
    "Archivos Excel de entrada",
    type=["xls", "xlsx"],
    accept_multiple_files=True,
    help="Puedes subir varios archivos a la vez",
)

col1, col2 = st.columns(2)

# === Parámetros de tiempo ===
with col1:
    anio_sel = st.number_input("Año a procesar", min_value=2000, max_value=2028, value=datetime.now().year, step=1)
    meses_sel = st.multiselect(
        "Meses a procesar",
        options=MESES_ES,
        default=MESES_ES,  # por defecto todos
    )

# === Opciones de salida ===
with col2:
    st.subheader("Hojas a generar")
    habilitar_ranking = st.checkbox("Ranking de Ventas", value=True)
    habilitar_por_sucursal = st.checkbox("Ventas por Sucursal", value=True)
    habilitar_matriz = st.checkbox("Matriz por Departamento", value=True)
    habilitar_evolucion = st.checkbox("Evolución Mensual", value=True)
    habilitar_especiales = st.checkbox("Categorías Especiales", value=True)

# === Filtros categorías especiales ===
with st.expander("Opciones avanzadas: Categorías Especiales"):
    deps_text = st.text_input(
        "Departamentos (separados por coma)",
        help="Ej: ELECTRO, ELECTRODOMESTICOS, FERRETERIA",
    )
    marcas_text = st.text_input(
        "Marcas (separadas por coma)",
        help="Ej: COCA COLA, PEPSI",
    )

deps = [d.strip() for d in deps_text.split(",") if d.strip()]
marcas = [m.strip() for m in marcas_text.split(",") if m.strip()]
filtros_especiales = {"departamentos": deps, "marcas": marcas} if (deps or marcas) else None

# === Orden de columnas del consolidado ===
st.subheader("Orden de columnas del consolidado")

# Armamos una lista base de columnas posibles para el consolidado
columnas_basicas = ["IdArticulo", "Marca", "Descripcion", "Departamento", "SubFamilia", "Familia"]
columnas_meses = [f"{m} {anio_sel}" for m in meses_sel]
columnas_totales = ["TOTAL CORRIENTES", "TOTAL HIPER", "TOTAL CONSOLIDADO"]

columnas_candidatas = columnas_basicas + columnas_meses + columnas_totales

columnas_default = columnas_basicas + columnas_meses + columnas_totales

columnas_consolidado = st.multiselect(
    "Selecciona y ordena las columnas (el orden aquí será el orden en el Excel final)",
    options=columnas_candidatas,
    default=columnas_default,
    help="Puedes quitar columnas o cambiar el orden arrastrando en esta lista.",
)

st.markdown("---")

procesar = st.button("Procesar y generar Excel consolidado")

if procesar:
    if not uploaded_files:
        st.error("Debes subir al menos un archivo Excel.")
    elif not meses_sel:
        st.error("Debes seleccionar al menos un mes.")
    elif not columnas_consolidado:
        st.error("Debes seleccionar al menos una columna para el consolidado.")
    else:
        try:
            with st.spinner("Procesando archivos..."):
                # Guardar uploads como archivos temporales para reutilizar consolidar_datos()
                with tempfile.TemporaryDirectory() as tmpdir:
                    archivos_info = []
                    problemas = []

                    for up in uploaded_files:
                        nombre = up.name
                        parsed = parsear_nombre_archivo(nombre)
                        if not parsed:
                            problemas.append(f"No se pudo interpretar mes/año/sucursal desde: {nombre}")
                            continue
                        mes_txt, anio_arch, sucursal = parsed

                        # Filtrar por año y meses seleccionados
                        if anio_arch != anio_sel:
                            problemas.append(f"{nombre}: año {anio_arch} distinto del seleccionado {anio_sel}, se omite.")
                            continue
                        if mes_txt not in meses_sel:
                            problemas.append(f"{nombre}: mes {mes_txt} no está entre los meses seleccionados, se omite.")
                            continue

                        tmp_path = Path(tmpdir) / nombre
                        with open(tmp_path, "wb") as f:
                            f.write(up.read())

                        archivos_info.append(
                            {
                                "ruta": str(tmp_path),
                                "mes": mes_txt,
                                "anio": anio_arch,
                                "sucursal": sucursal or "DESCONOCIDA",
                            }
                        )

                    if not archivos_info:
                        st.error("Ningún archivo válido después de aplicar filtros de año/mes.")
                        if problemas:
                            st.warning("Detalles:\n\n" + "\n".join(problemas))
                        st.stop()

                    if problemas:
                        with st.expander("Archivos omitidos / advertencias"):
                            for p in problemas:
                                st.write("• " + p)

                    df = consolidar_datos(archivos_info)

                # Generar Excel en memoria
                buffer = io.BytesIO()
                generar_reportes(
                    df,
                    buffer,
                    columnas_consolidado=columnas_consolidado,
                    habilitar_ranking=habilitar_ranking,
                    habilitar_por_sucursal=habilitar_por_sucursal,
                    habilitar_matriz=habilitar_matriz,
                    habilitar_evolucion=habilitar_evolucion,
                    habilitar_especiales=habilitar_especiales,
                    filtros_especiales=filtros_especiales,
                )
                buffer.seek(0)

            ts = datetime.now().strftime("%Y%m%d_%H%M")
            filename = f"Ventas_Consolidadas_Web_{anio_sel}_{ts}.xlsx"

            st.success("Proceso completado. Descarga el archivo abajo.")
            st.download_button(
                "📥 Descargar Excel consolidado",
                data=buffer,
                file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

        except Exception as e:
            st.error(f"Ocurrió un error durante el procesamiento: {e}")
