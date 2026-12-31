import io
import re
import openpyxl
import pandas as pd
import pdfplumber
import streamlit as st

def limpiar_numero(txt):
    if not txt:
        return 0.0
    s = re.sub(r"[^\d,\.]", "", str(txt))
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        val = float(s)
        return int(val) if val.is_integer() else val
    except ValueError:
        return txt

def mapear_unidad(u, convertir=True):
    u_clean = u.strip().upper().rstrip(".")
    if not convertir:
        return u_clean
    mapa = {
        "UN": "UNIDAD", "UND": "UNIDAD", "UNID": "UNIDAD", "U": "UNIDAD",
        "M": "METRO", "MT": "METRO", "MTS": "METRO",
        "M2": "METRO CUADRADO", "MT2": "METRO CUADRADO",
        "M3": "METRO CUBICO", "MT3": "METRO CUBICO",
        "KG": "KILOGRAMO", "KGS": "KILOGRAMO",
        "G": "GRAMO", "GR": "GRAMO", "GRS": "GRAMO",
        "L": "LITRO", "LT": "LITRO", "LTS": "LITRO",
        "ML": "MILILITRO",
        "PAR": "PAR", "PR": "PAR",
        "JGO": "JUEGO", "JG": "JUEGO",
        "CJ": "CONJUNTO", "CJT": "CONJUNTO",
        "PZA": "PIEZA", "PC": "PIEZA", "PCS": "PIEZA",
        "ROL": "ROLLO", "RL": "ROLLO",
        "CJA": "CAJA", "CX": "CAJA"
    }
    return mapa.get(u_clean, u_clean)

def extraer_datos_pdf(pdf_bytes, conv_u=True):
    lista_ncms_pos = []
    lista_cants_pos = []
    lista_vals_pos = []
    palabras_desc_todas = []

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for num_pag, page in enumerate(pdf.pages, start=1):
            page_sin_marca = page.filter(
                lambda obj: obj.get("object_type") != "char" or obj.get("size", 10) < 16
            )
            w_page = page.width
            words = page_sin_marca.extract_words(keep_blank_chars=False, use_text_flow=False)

            y_inicio = None
            for w in words:
                x_rel = w["x0"] / w_page
                if w["text"] == "Produtos" and 0.25 <= x_rel <= 0.50 and 220 <= w["top"] <= 310:
                    y_inicio = w["bottom"] + 1.5
                    break

            if y_inicio is None:
                y_inicio = 252

            y_fin = 585
            for w in words:
                if w["text"] == "Normas" and w["top"] > 450:
                    y_fin = min(y_fin, w["top"] - 2)

            palabras_tabla = [
                w for w in words
                if y_inicio <= w["top"] <= y_fin and (w["x0"] / w_page) < 0.80
            ]

            w_ncm = [w for w in palabras_tabla if 0.08 <= (w["x0"] / w_page) < 0.205]
            w_desc = [w for w in palabras_tabla if 0.205 <= (w["x0"] / w_page) < 0.56]
            w_cant = [w for w in palabras_tabla if 0.56 <= (w["x0"] / w_page) < 0.70]
            w_val = [w for w in palabras_tabla if 0.70 <= (w["x0"] / w_page) < 0.80]

            for w in sorted(w_ncm, key=lambda x: x["top"]):
                m = re.search(r"\b\d{4}\.\d{2}\.\d{2}(?:\.\d{3}[A-Z])?\b", w["text"])
                if m:
                    lista_ncms_pos.append((num_pag, w["top"], m.group(0)))

            w_cant.sort(key=lambda x: (x["top"], x["x0"]))
            lin_c, top_c = [], None
            for w in w_cant:
                if top_c is None or abs(w["top"] - top_c) <= 3.5:
                    lin_c.append(w)
                else:
                    txt_c = " ".join(x["text"] for x in sorted(lin_c, key=lambda k: k["x0"]))
                    mcu = re.search(r"([\d\.,]+)\s*[-–]?\s*([A-Za-z]+)", txt_c)
                    if mcu:
                        lista_cants_pos.append((num_pag, top_c, limpiar_numero(mcu.group(1)), mapear_unidad(mcu.group(2), conv_u)))
                    lin_c, top_c = [w], w["top"]
                if top_c is None:
                    top_c = w["top"]
            if lin_c:
                txt_c = " ".join(x["text"] for x in sorted(lin_c, key=lambda k: k["x0"]))
                mcu = re.search(r"([\d\.,]+)\s*[-–]?\s*([A-Za-z]+)", txt_c)
                if mcu:
                    lista_cants_pos.append((num_pag, top_c, limpiar_numero(mcu.group(1)), mapear_unidad(mcu.group(2), conv_u)))

            for w in sorted(w_val, key=lambda x: x["top"]):
                if re.search(r"\d", w["text"]):
                    lista_vals_pos.append((num_pag, w["top"], limpiar_numero(w["text"])))

            w_desc.sort(key=lambda x: (x["top"], x["x0"]))
            renglones_desc = []
            lin_d, top_d = [], None
            for w in w_desc:
                if top_d is None or abs(w["top"] - top_d) <= 3.5:
                    lin_d.append(w)
                else:
                    renglones_desc.append(sorted(lin_d, key=lambda k: k["x0"]))
                    lin_d, top_d = [w], w["top"]
                if top_d is None:
                    top_d = w["top"]
            if lin_d:
                renglones_desc.append(sorted(lin_d, key=lambda k: k["x0"]))

            for renglon in renglones_desc:
                for w in renglon:
                    if w["text"] in ("Fax", "Telefone", "E-mail", "BRASIL") and w["top"] < 260:
                        continue
                    palabras_desc_todas.append((num_pag, w["top"], w["text"]))

    filas_extraidas = []
    i = 0
    while i < len(palabras_desc_todas):
        pag_w, top_w, txt_w = palabras_desc_todas[i]

        if re.match(r"^cod\.?$", txt_w, re.IGNORECASE) and (i + 1 < len(palabras_desc_todas)):
            _, _, sig_txt = palabras_desc_todas[i + 1]
            modelo = sig_txt.strip(".,;:")

            ncm_encontrada = ""
            for p_n, t_n, cod_n in lista_ncms_pos:
                if p_n < pag_w or (p_n == pag_w and t_n <= top_w + 4.0):
                    ncm_encontrada = cod_n
                else:
                    break

            cant_encontrada, unidad_encontrada = "", ""
            mejor_dist_c = 999
            for p_c, t_c, c_val, u_val in lista_cants_pos:
                if p_c == pag_w and abs(t_c - top_w) < mejor_dist_c and abs(t_c - top_w) <= 8.0:
                    mejor_dist_c = abs(t_c - top_w)
                    cant_encontrada, unidad_encontrada = c_val, u_val

            val_encontrado = ""
            mejor_dist_v = 999
            for p_v, t_v, v_val in lista_vals_pos:
                if p_v == pag_w and abs(t_v - top_w) < mejor_dist_v and abs(t_v - top_w) <= 8.0:
                    mejor_dist_v = abs(t_v - top_w)
                    val_encontrado = v_val

            filas_extraidas.append({
                "ITEM": len(filas_extraidas) + 1,
                "NCM": ncm_encontrada,
                "MODELO": modelo,
                "CANTIDAD": cant_encontrada,
                "MONTO FOB": val_encontrado,
                "UNIDAD DECLARADA": unidad_encontrada
            })
            i += 2
            continue

        i += 1

    return pd.DataFrame(filas_extraidas)

def mostrar():
    st.subheader("Extractor de Certificado de Origen MERCOSUL a Excel")

    convertir_unidades = st.checkbox(
        "Convertir abreviaturas de unidad (UN -> UNIDAD, M -> METRO, KG -> KILOGRAMO, etc.)",
        value=True,
        key="pdf_conv"
    )

    col1, col2 = st.columns(2)
    with col1:
        archivo_pdf = st.file_uploader("1. Subí el PDF del Certificado de Origen", type=["pdf"], key="pdf_up")
    with col2:
        archivo_excel = st.file_uploader("2. Subí tu plantilla Excel vacía (opcional)", type=["xlsx"], key="pdf_tpl")

    if archivo_pdf:
        if st.button("Extraer Datos del PDF", type="primary", key="pdf_btn"):
            with st.spinner("Leyendo páginas del Certificado de Origen..."):
                df_res = extraer_datos_pdf(archivo_pdf.read(), convertir_unidades)

                if df_res.empty:
                    st.warning("No se encontraron códigos con 'cod ...' en el PDF.")
                else:
                    st.success(f"¡Se extrajeron {len(df_res)} productos correctamente!")

                    output = io.BytesIO()
                    if archivo_excel:
                        wb = openpyxl.load_workbook(archivo_excel)
                        ws = wb.active
                        headers = [str(cell.value or "").strip().upper() for cell in ws[1]]
                        for idx_fila, row_data in df_res.iterrows():
                            fila_excel = idx_fila + 2
                            for col_name, val in row_data.items():
                                if col_name in headers:
                                    col_idx = headers.index(col_name) + 1
                                    ws.cell(row=fila_excel, column=col_idx, value=val)
                        wb.save(output)
                    else:
                        with pd.ExcelWriter(output, engine="openpyxl") as writer:
                            df_res.to_excel(writer, index=False, sheet_name="Datos_Certificado")

                    output.seek(0)

                    st.download_button(
                        label="📥 Descargar Excel Completado",
                        data=output,
                        file_name="Certificado_Extraido.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="pdf_dl"
                    )
                    st.dataframe(df_res, use_container_width=True)
