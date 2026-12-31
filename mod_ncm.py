import io
import re
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
import pandas as pd
import streamlit as st

def _norm_cod(val):
    return "" if pd.isna(val) else re.sub(r"[\s\-\.]", "", str(val)).upper()

def _norm_ncm(val):
    return "" if pd.isna(val) else re.sub(r"[^0-9A-Za-z]", "", str(val)).upper()

def _buscar_col(cols, nombres):
    lista = list(cols)
    for n in nombres:
        for i, c in enumerate(lista):
            if str(c).strip().upper() == n.upper():
                return i
    return 0

def mostrar():
    st.subheader("Comparador de Códigos/NCM contra Catálogo")

    col1, col2 = st.columns(2)
    with col1:
        archivo_a = st.file_uploader("1. Subí el PRIMER Excel (Base / Referencia)", type=["xlsx", "xls"], key="ncm_a")
    with col2:
        archivo_b = st.file_uploader("2. Subí el SEGUNDO Excel (Planilla a controlar)", type=["xlsx", "xls"], key="ncm_b")

    if archivo_a and archivo_b:
        try:
            df_a = pd.read_excel(archivo_a, dtype=str)
            df_b = pd.read_excel(archivo_b, dtype=str)

            st.divider()
            st.markdown("**Configuración de Columnas**")

            c1, c2 = st.columns(2)
            with c1:
                col_cod_a = st.selectbox("Columna de CÓDIGO en Excel 1 (Base):", df_a.columns, index=_buscar_col(df_a.columns, ["Codigo", "Código", "MODELO"]), key="ncm_coda")
                col_ncm_a = st.selectbox("Columna de NCM en Excel 1 (Base):", df_a.columns, index=_buscar_col(df_a.columns, ["P.Arancelaria", "P. Arancelaria", "NCM"]), key="ncm_ncma")
            with c2:
                idx_cod_b = list(df_b.columns).index(col_cod_a) if col_cod_a in df_b.columns else _buscar_col(df_b.columns, ["Codigo", "Código", "MODELO"])
                idx_ncm_b = list(df_b.columns).index(col_ncm_a) if col_ncm_a in df_b.columns else _buscar_col(df_b.columns, ["P.Arancelaria", "P. Arancelaria", "NCM"])

                col_cod_b = st.selectbox("Columna de CÓDIGO en Excel 2 (A controlar):", df_b.columns, index=idx_cod_b, key="ncm_codb")
                col_ncm_b = st.selectbox("Columna de NCM en Excel 2 (A controlar):", df_b.columns, index=idx_ncm_b, key="ncm_ncmb")

            if st.button("Procesar y Generar Control", type="primary", key="ncm_btn"):
                with st.spinner("Comparando planillas..."):
                    df_a_proc = df_a.copy()
                    df_a_proc["_cod_norm"] = df_a_proc[col_cod_a].apply(_norm_cod)
                    df_a_proc["_ncm_norm"] = df_a_proc[col_ncm_a].apply(_norm_ncm)
                    df_a_proc = df_a_proc[df_a_proc["_cod_norm"] != ""].drop_duplicates(subset=["_cod_norm", "_ncm_norm"])

                    res_a = (
                        df_a_proc.groupby("_cod_norm", as_index=False)
                        .agg({
                            col_ncm_a: lambda x: " / ".join(x.dropna().astype(str).unique()),
                            "_ncm_norm": lambda x: list(x.dropna().unique()),
                        })
                        .rename(columns={col_ncm_a: "NCM_Original_1", "_ncm_norm": "_lista_ncm_1"})
                    )

                    df_b_proc = df_b.copy()
                    df_b_proc["Fila_Excel_2"] = df_b_proc.index + 2
                    df_b_proc["_cod_norm"] = df_b_proc[col_cod_b].apply(_norm_cod)
                    df_b_proc["_ncm_norm"] = df_b_proc[col_ncm_b].apply(_norm_ncm)
                    df_b_proc = df_b_proc[df_b_proc["_cod_norm"] != ""]

                    res_b = df_b_proc[["Fila_Excel_2", "_cod_norm", col_cod_b, col_ncm_b, "_ncm_norm"]].rename(
                        columns={col_cod_b: "Codigo_Excel_2", col_ncm_b: "NCM_Original_2", "_ncm_norm": "NCM_Limpia_2"}
                    )

                    comparacion = pd.merge(res_b, res_a, on="_cod_norm", how="left", indicator=True)

                    def evaluar(fila):
                        if fila["_merge"] == "left_only":
                            return "NO ESTA EN EXCEL 1"
                        n2 = str(fila["NCM_Limpia_2"])
                        for n1 in fila["_lista_ncm_1"]:
                            n1_str = str(n1)
                            largo = min(len(n1_str), len(n2))
                            if n1_str[:largo] == n2[:largo]:
                                return "OK"
                        return "DIFIERE NCM"

                    comparacion["Estado"] = comparacion.apply(evaluar, axis=1)
                    comparacion["NCM_Limpia_1"] = comparacion["_lista_ncm_1"].apply(lambda x: " / ".join(x) if isinstance(x, list) else "")

                    orden = {"DIFIERE NCM": 0, "NO ESTA EN EXCEL 1": 1, "OK": 2}
                    comparacion["_orden"] = comparacion["Estado"].map(orden)
                    comparacion = comparacion.sort_values(by=["_orden", "Fila_Excel_2"])

                    salida = comparacion[["Fila_Excel_2", "Codigo_Excel_2", "NCM_Original_2", "NCM_Original_1", "NCM_Limpia_2", "NCM_Limpia_1", "Estado"]]

                    buffer_temporal = io.BytesIO()
                    salida.to_excel(buffer_temporal, index=False)
                    buffer_temporal.seek(0)

                    wb = load_workbook(buffer_temporal)
                    ws = wb.active
                    ws.auto_filter.ref = ws.dimensions
                    ws.freeze_panes = "A2"

                    encabezado_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
                    for cell in ws[1]:
                        cell.fill = encabezado_fill
                        cell.font = Font(bold=True)

                    rojo = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
                    amarillo = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
                    verde = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")

                    for row in range(2, ws.max_row + 1):
                        estado = ws.cell(row=row, column=7).value
                        color = verde if estado == "OK" else (rojo if estado == "DIFIERE NCM" else amarillo)
                        for col in range(1, 8):
                            ws.cell(row=row, column=col).fill = color

                    for col in ws.columns:
                        max_len = max(len(str(cell.value or "")) for cell in col)
                        ws.column_dimensions[col[0].column_letter].width = max_len + 5

                    output_final = io.BytesIO()
                    wb.save(output_final)
                    output_final.seek(0)

                    st.success("¡Control finalizado con éxito!")
                    m1, m2, m3 = st.columns(3)
                    m1.metric("Difiere NCM", (salida["Estado"] == "DIFIERE NCM").sum())
                    m2.metric("No está en Excel 1", (salida["Estado"] == "NO ESTA EN EXCEL 1").sum())
                    m3.metric("OK", (salida["Estado"] == "OK").sum())

                    st.download_button(
                        label="📥 Descargar Control_Planilla_2.xlsx",
                        data=output_final,
                        file_name="Control_Planilla_2.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="ncm_dl"
                    )
                    st.dataframe(salida, use_container_width=True)

        except Exception as e:
            st.error(f"Ocurrió un error al leer los archivos: {e}")
