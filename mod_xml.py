import io
import re
import xml.etree.ElementTree as ET
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
import pandas as pd
import streamlit as st

def _norm_cod(val):
    return "" if pd.isna(val) else re.sub(r"[\s\-\.]", "", str(val)).upper()

def _norm_ncm(val):
    return "" if pd.isna(val) else re.sub(r"[^0-9A-Za-z]", "", str(val)).upper()

def _parse_num(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    s = re.sub(r"[^\d,\.\-]", "", str(val).strip())
    if not s:
        return None
    if s.startswith("."):
        s = "0" + s
    elif s.startswith(","):
        s = "0." + s[1:]
    elif "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None

def _norm_cant(val):
    num = _parse_num(val)
    if num is not None:
        return str(int(num)) if num.is_integer() else str(round(num, 6))
    return "" if pd.isna(val) else str(val).strip().upper()

def _norm_unidad(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip().upper()
    s = re.sub(r"^\d+\s*[-–\.]?\s*", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    mapa = {
        "UN": "UNIDAD", "UND": "UNIDAD", "UNID": "UNIDAD", "UNIDAD": "UNIDAD", "UNIDADES": "UNIDAD",
        "M": "METRO", "MT": "METRO", "MTS": "METRO", "METRO": "METRO", "METROS": "METRO",
        "KG": "KILOGRAMO", "KGS": "KILOGRAMO", "KILOGRAMO": "KILOGRAMO", "KILOGRAMOS": "KILOGRAMO",
        "QUILOGRAMA": "KILOGRAMO", "QUILOGRAMAS": "KILOGRAMO",
        "PAR": "PAR", "PARES": "PAR",
        "JGO": "JUEGO", "JUEGO": "JUEGO", "JUEGOS": "JUEGO",
    }
    return mapa.get(s, s)

def _idx_col(cols, objetivo):
    lista = list(cols)
    obj = objetivo.strip().upper()
    for i, c in enumerate(lista):
        if str(c).strip().upper() == obj:
            return i
    return 0

def _extraer_df_xml(xml_bytes):
    root = ET.fromstring(xml_bytes)
    filas = []

    for elem in root.iter():
        if elem.tag.split("}")[-1] == "Goods":
            datos_item = {}
            for hijo in elem:
                datos_item[hijo.tag.split("}")[-1]] = (hijo.text or "").strip()

            orden = datos_item.get("GoodsOrderNo", "")
            ncm = datos_item.get("GoodsItemCode", "")
            desc = datos_item.get("GoodsItemName", "")
            cant = datos_item.get("GoodsItemWeightAmount", "")
            uni = datos_item.get("GoodsItemMeasureUnit", "")
            valor = datos_item.get("GoodsItemValue", "")

            match_cod = re.search(r"\bcod\.?\s+([A-Za-z0-9\-\/\.]+)", desc, re.IGNORECASE)
            modelo = match_cod.group(1).strip(".,;:") if match_cod else ""

            filas.append({
                "ITEM": orden,
                "MODELO": modelo,
                "NCM": ncm,
                "CANTIDAD": cant,
                "MONTO FOB": valor,
                "UNIDAD DECLARADA": uni,
                "DESCRIPCION_XML": desc
            })

    return pd.DataFrame(filas)

def mostrar():
    st.subheader("Comparador: Excel Base (Subitem) vs. XML Certificado de Origen")

    col1, col2 = st.columns(2)
    with col1:
        archivo_a = st.file_uploader("1. Subí el PRIMER Excel (Base / Referencia)", type=["xlsx", "xls"], key="xml_a")
    with col2:
        archivo_b = st.file_uploader("2. Subí el archivo XML (Certificado de Origen Digital)", type=["xml"], key="xml_b")

    if archivo_a and archivo_b:
        try:
            xls_a = pd.ExcelFile(archivo_a)
            hoja_subitem = next((h for h in xls_a.sheet_names if h.strip().lower() == "subitem"), None)
            if hoja_subitem is None:
                st.error(f"No se encontró la pestaña 'Subitem' en el primer Excel. Pestañas disponibles: {', '.join(xls_a.sheet_names)}")
                st.stop()

            df_a = pd.read_excel(xls_a, sheet_name=hoja_subitem, dtype=str)
            df_b = _extraer_df_xml(archivo_b.read())

            if df_b.empty:
                st.error("No se encontraron ítems (<Goods>) dentro del archivo XML subido.")
                st.stop()

            st.info(f"XML leído correctamente: se detectaron **{len(df_b)}** ítems en el Certificado de Origen.")

            with st.expander("Verificar columnas del Excel Base (Pestaña Subitem)", expanded=False):
                st.markdown(f"**Excel 1 (Pestaña: {hoja_subitem})**")
                item_a = st.selectbox("ITEM (Ex 1):", df_a.columns, index=_idx_col(df_a.columns, "ITEM"), key="xml_ia")
                mod_a = st.selectbox("MODELO (Ex 1):", df_a.columns, index=_idx_col(df_a.columns, "MODELO"), key="xml_ma")
                ncm_a = st.selectbox("NCM (Ex 1):", df_a.columns, index=_idx_col(df_a.columns, "NCM"), key="xml_na")
                cant_a = st.selectbox("CANTIDAD (Ex 1):", df_a.columns, index=_idx_col(df_a.columns, "CANTIDAD"), key="xml_ca")
                fob_a = st.selectbox("MONTO FOB (Ex 1):", df_a.columns, index=_idx_col(df_a.columns, "MONTO FOB"), key="xml_fa")
                uni_a = st.selectbox("UNIDAD DECLARADA (Ex 1):", df_a.columns, index=_idx_col(df_a.columns, "UNIDAD DECLARADA"), key="xml_ua")

            if st.button("Procesar y Comparar Excel vs XML", type="primary", key="xml_btn"):
                with st.spinner("Analizando Excel Base contra XML..."):
                    dfa = df_a.copy().reset_index(drop=True)
                    dfa["_id_ex1"] = dfa.index
                    dfa["_ubic"] = "Ítem " + dfa[item_a].fillna("S/N").astype(str).str.strip() + " (Fila " + (dfa.index + 2).astype(str) + ")"
                    dfa["_mod"] = dfa[mod_a].apply(_norm_cod)
                    dfa = dfa[dfa["_mod"] != ""].copy()
                    dfa["_ncm"] = dfa[ncm_a].apply(_norm_ncm)
                    dfa["_cant"] = dfa[cant_a].apply(_norm_cant)
                    dfa["_fob_num"] = dfa[fob_a].apply(_parse_num)
                    dfa["_uni"] = dfa[uni_a].apply(_norm_unidad)

                    dfa["_reg"] = dfa.apply(lambda r: {
                        "id_ex1": r["_id_ex1"],
                        "ubic": r["_ubic"],
                        "ncm_o": str(r[ncm_a]) if pd.notna(r[ncm_a]) else "",
                        "cant_o": str(r[cant_a]) if pd.notna(r[cant_a]) else "",
                        "fob_o": str(r[fob_a]) if pd.notna(r[fob_a]) else "",
                        "uni_o": str(r[uni_a]) if pd.notna(r[uni_a]) else "",
                        "ncm_n": r["_ncm"],
                        "cant_n": r["_cant"],
                        "fob_num": r["_fob_num"],
                        "uni_n": r["_uni"]
                    }, axis=1)
                    res_a = dfa.groupby("_mod", as_index=False).agg({"_reg": list})

                    dfb = df_b.copy().reset_index(drop=True)
                    dfb["Orden_XML"] = pd.to_numeric(dfb["ITEM"], errors="coerce").fillna(pd.Series(dfb.index + 1)).astype(int)
                    dfb["_mod"] = dfb["MODELO"].apply(_norm_cod)
                    dfb["_ncm_b"] = dfb["NCM"].apply(_norm_ncm)
                    dfb["_cant_b"] = dfb["CANTIDAD"].apply(_norm_cant)
                    dfb["_fob_num_b"] = dfb["MONTO FOB"].apply(_parse_num)
                    dfb["_uni_b"] = dfb["UNIDAD DECLARADA"].apply(_norm_unidad)

                    comp = pd.merge(dfb, res_a, on="_mod", how="left", indicator=True)

                    def ncm_ok(n1, n2):
                        if not n1 and not n2:
                            return True
                        if not n1 or not n2:
                            return False
                        l = min(len(n1), len(n2))
                        return n1[:l] == n2[:l]

                    def fob_ok(f1, f2):
                        if f1 is None and f2 is None:
                            return True
                        if f1 is None or f2 is None:
                            return False
                        return abs(f1 - f2) <= 0.01

                    usados_ex1 = set()
                    resultados_por_idx = {}

                    for idx_xml, f in comp.iterrows():
                        if f["_mod"] == "" or f["_merge"] == "left_only":
                            continue
                        for r in f["_reg"]:
                            if r["id_ex1"] in usados_ex1:
                                continue
                            if (
                                ncm_ok(r["ncm_n"], f["_ncm_b"])
                                and r["cant_n"] == f["_cant_b"]
                                and fob_ok(r["fob_num"], f["_fob_num_b"])
                                and r["uni_n"] == f["_uni_b"]
                            ):
                                usados_ex1.add(r["id_ex1"])
                                resultados_por_idx[idx_xml] = {
                                    "Orden_XML": f["Orden_XML"],
                                    "MODELO": f["MODELO"],
                                    "Ubicacion_en_Excel_1": r["ubic"],
                                    "Estado": "OK",
                                    "Detalle_Diferencias": "Todo coincide",
                                    "NCM_XML": f["NCM"], "NCM_Ex1": r["ncm_o"],
                                    "CANTIDAD_XML": f["CANTIDAD"], "CANTIDAD_Ex1": r["cant_o"],
                                    "FOB_XML": f["MONTO FOB"], "FOB_Ex1": r["fob_o"],
                                    "UNIDAD_XML": f["UNIDAD DECLARADA"], "UNIDAD_Ex1": r["uni_o"]
                                }
                                break
                    for idx_xml, f in comp.iterrows():
                        if idx_xml in resultados_por_idx:
                            continue

                        ncm2 = f["NCM"]
                        cant2 = f["CANTIDAD"]
                        fob2 = f["MONTO FOB"]
                        uni2 = f["UNIDAD DECLARADA"]

                        if f["_mod"] == "" or f["_merge"] == "left_only":
                            detalle = "Sin código 'cod ...' en XML" if f["_mod"] == "" else "MODELO inexistente en Excel 1"
                            resultados_por_idx[idx_xml] = {
                                "Orden_XML": f["Orden_XML"],
                                "MODELO": f["MODELO"] or f["DESCRIPCION_XML"][:40],
                                "Ubicacion_en_Excel_1": "NO ENCONTRADO",
                                "Estado": "NO ESTA EN EXCEL 1",
                                "Detalle_Diferencias": detalle,
                                "NCM_XML": ncm2, "NCM_Ex1": "",
                                "CANTIDAD_XML": cant2, "CANTIDAD_Ex1": "",
                                "FOB_XML": fob2, "FOB_Ex1": "",
                                "UNIDAD_XML": uni2, "UNIDAD_Ex1": ""
                            }
                            continue

                        regs = f["_reg"]
                        regs_disponibles = [r for r in regs if r["id_ex1"] not in usados_ex1]

                        if not regs_disponibles:
                            ref = regs[0]
                            resultados_por_idx[idx_xml] = {
                                "Orden_XML": f["Orden_XML"],
                                "MODELO": f["MODELO"],
                                "Ubicacion_en_Excel_1": "YA ASIGNADO (" + ", ".join([r["ubic"] for r in regs]) + ")",
                                "Estado": "NO ESTA EN EXCEL 1",
                                "Detalle_Diferencias": "Ítem repetido en XML sin fila libre en Excel 1",
                                "NCM_XML": ncm2, "NCM_Ex1": ref["ncm_o"],
                                "CANTIDAD_XML": cant2, "CANTIDAD_Ex1": ref["cant_o"],
                                "FOB_XML": fob2, "FOB_Ex1": ref["fob_o"],
                                "UNIDAD_XML": uni2, "UNIDAD_Ex1": ref["uni_o"]
                            }
                            continue

                        mejor, min_err = regs_disponibles[0], 5
                        for r in regs_disponibles:
                            err = (
                                (0 if ncm_ok(r["ncm_n"], f["_ncm_b"]) else 1)
                                + (0 if r["cant_n"] == f["_cant_b"] else 1)
                                + (0 if fob_ok(r["fob_num"], f["_fob_num_b"]) else 1)
                                + (0 if r["uni_n"] == f["_uni_b"] else 1)
                            )
                            if err < min_err:
                                min_err, mejor = err, r

                        usados_ex1.add(mejor["id_ex1"])
                        difs = []
                        if not ncm_ok(mejor["ncm_n"], f["_ncm_b"]):
                            difs.append("NCM")
                        if mejor["cant_n"] != f["_cant_b"]:
                            difs.append("CANTIDAD")
                        if not fob_ok(mejor["fob_num"], f["_fob_num_b"]):
                            difs.append("MONTO FOB")
                        if mejor["uni_n"] != f["_uni_b"]:
                            difs.append("UNIDAD DECLARADA")

                        resultados_por_idx[idx_xml] = {
                            "Orden_XML": f["Orden_XML"],
                            "MODELO": f["MODELO"],
                            "Ubicacion_en_Excel_1": mejor["ubic"],
                            "Estado": "DIFIERE DATOS",
                            "Detalle_Diferencias": "Difiere en: " + ", ".join(difs),
                            "NCM_XML": ncm2, "NCM_Ex1": mejor["ncm_o"],
                            "CANTIDAD_XML": cant2, "CANTIDAD_Ex1": mejor["cant_o"],
                            "FOB_XML": fob2, "FOB_Ex1": mejor["fob_o"],
                            "UNIDAD_XML": uni2, "UNIDAD_Ex1": mejor["uni_o"]
                        }

                    filas_out = [resultados_por_idx[i] for i in range(len(comp))]
                    df_out = pd.DataFrame(filas_out)
                    df_out["_ord"] = df_out["Estado"].map({"DIFIERE DATOS": 0, "NO ESTA EN EXCEL 1": 1, "OK": 2})
                    df_out = df_out.sort_values(by=["_ord", "Orden_XML"]).drop(columns=["_ord"])

                    buf = io.BytesIO()
                    df_out.to_excel(buf, index=False)
                    buf.seek(0)
                    wb = load_workbook(buf)
                    ws = wb.active
                    ws.auto_filter.ref = ws.dimensions
                    ws.freeze_panes = "A2"

                    fill_head = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
                    for cell in ws[1]:
                        cell.fill = fill_head
                        cell.font = Font(bold=True)

                    fill_verde = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                    fill_rojo = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
                    fill_amarillo = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")

                    cols_map = {name: idx + 1 for idx, name in enumerate(df_out.columns)}
                    num_cols = len(df_out.columns)

                    for row in range(2, ws.max_row + 1):
                        est = ws.cell(row=row, column=cols_map["Estado"]).value
                        det = str(ws.cell(row=row, column=cols_map["Detalle_Diferencias"]).value or "")

                        if est == "NO ESTA EN EXCEL 1":
                            for col in range(1, num_cols + 1):
                                ws.cell(row=row, column=col).fill = fill_amarillo
                        else:
                            for col in range(1, num_cols + 1):
                                ws.cell(row=row, column=col).fill = fill_verde
                            if est == "DIFIERE DATOS":
                                ws.cell(row=row, column=cols_map["Estado"]).fill = fill_rojo
                                ws.cell(row=row, column=cols_map["Detalle_Diferencias"]).fill = fill_rojo
                                if "NCM" in det:
                                    ws.cell(row=row, column=cols_map["NCM_XML"]).fill = fill_rojo
                                    ws.cell(row=row, column=cols_map["NCM_Ex1"]).fill = fill_rojo
                                if "CANTIDAD" in det:
                                    ws.cell(row=row, column=cols_map["CANTIDAD_XML"]).fill = fill_rojo
                                    ws.cell(row=row, column=cols_map["CANTIDAD_Ex1"]).fill = fill_rojo
                                if "MONTO FOB" in det:
                                    ws.cell(row=row, column=cols_map["FOB_XML"]).fill = fill_rojo
                                    ws.cell(row=row, column=cols_map["FOB_Ex1"]).fill = fill_rojo
                                if "UNIDAD DECLARADA" in det:
                                    ws.cell(row=row, column=cols_map["UNIDAD_XML"]).fill = fill_rojo
                                    ws.cell(row=row, column=cols_map["UNIDAD_Ex1"]).fill = fill_rojo

                    for col in ws.columns:
                        max_l = max(len(str(cell.value or "")) for cell in col)
                        ws.column_dimensions[col[0].column_letter].width = min(max_l + 5, 45)

                    out_final = io.BytesIO()
                    wb.save(out_final)
                    out_final.seek(0)

                    st.success("¡Control Excel vs XML finalizado!")
                    m1, m2, m3 = st.columns(3)
                    m1.metric("Difiere Datos", (df_out["Estado"] == "DIFIERE DATOS").sum())
                    m2.metric("No está en Excel 1", (df_out["Estado"] == "NO ESTA EN EXCEL 1").sum())
                    m3.metric("OK", (df_out["Estado"] == "OK").sum())

                    st.download_button(
                        label="📥 Descargar Control_Excel_vs_XML.xlsx",
                        data=out_final,
                        file_name="Control_Excel_vs_XML.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="xml_dl"
                    )
                    st.dataframe(df_out, use_container_width=True)

        except Exception as e:
            st.error(f"Ocurrió un error al procesar los archivos: {e}")
