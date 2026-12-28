import io
import re
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Control de Planillas (MODELO / NCM / CANTIDAD)", layout="wide")
st.title("Comparador de Planillas: MODELO, NCM, CANTIDAD y UNIDAD")

# --- FUNCIONES DE NORMALIZACIÓN ---
def normalizar_codigo(val):
  if pd.isna(val):
    return ""
  return re.sub(r"[\s\-\.]", "", str(val)).upper()

def normalizar_ncm(val):
  if pd.isna(val):
    return ""
  return re.sub(r"[^0-9A-Za-z]", "", str(val)).upper()

def normalizar_cantidad(val):
  if pd.isna(val):
    return ""
  s = str(val).strip().replace(" ", "")
  if "," in s and "." in s:
    if s.rfind(",") > s.rfind("."):
      s = s.replace(".", "").replace(",", ".")
    else:
      s = s.replace(",", "")
  elif "," in s:
    s = s.replace(",", ".")
  try:
    num = float(s)
    if num.is_integer():
      return str(int(num))
    return str(round(num, 6))
  except ValueError:
    return s.upper()

def normalizar_texto(val):
  if pd.isna(val):
    return ""
  return re.sub(r"\s+", " ", str(val).strip().upper())

def buscar_columna_por_defecto(columnas, nombre_objetivo, fallback_idx=0):
  cols_list = list(columnas)
  if nombre_objetivo in cols_list:
    return cols_list.index(nombre_objetivo)
  obj_clean = nombre_objetivo.strip().upper()
  for idx, col in enumerate(cols_list):
    if str(col).strip().upper() == obj_clean:
      return idx
  return min(fallback_idx, len(cols_list) - 1)

# --- INTERFAZ DE CARGA ---
col1, col2 = st.columns(2)
with col1:
  archivo_a = st.file_uploader(
      "1. Subí el PRIMER Excel (Base / Referencia)", type=["xlsx", "xls"]
  )
with col2:
  archivo_b = st.file_uploader(
      "2. Subí el SEGUNDO Excel (Planilla a controlar)", type=["xlsx", "xls"]
  )

if archivo_a and archivo_b:
  try:
    df_a = pd.read_excel(archivo_a, dtype=str)
    df_b = pd.read_excel(archivo_b, dtype=str)

    st.divider()
    with st.expander("Verificar o cambiar columnas detectadas", expanded=False):
      c1, c2 = st.columns(2)
      with c1:
        st.markdown("**Excel 1 (Base)**")
        item_a = st.selectbox(
            "Columna ITEM (Excel 1):",
            df_a.columns,
            index=buscar_columna_por_defecto(df_a.columns, "ITEM", 0),
        )
        mod_a = st.selectbox(
            "Columna MODELO (Excel 1):",
            df_a.columns,
            index=buscar_columna_por_defecto(df_a.columns, "MODELO", 0),
        )
        ncm_a = st.selectbox(
            "Columna NCM (Excel 1):",
            df_a.columns,
            index=buscar_columna_por_defecto(df_a.columns, "NCM", 0),
        )
        cant_a = st.selectbox(
            "Columna CANTIDAD (Excel 1):",
            df_a.columns,
            index=buscar_columna_por_defecto(df_a.columns, "CANTIDAD", 0),
        )
        uni_a = st.selectbox(
            "Columna UNIDAD DECLARADA (Excel 1):",
            df_a.columns,
            index=buscar_columna_por_defecto(df_a.columns, "UNIDAD DECLARADA", 0),
        )

      with c2:
        st.markdown("**Excel 2 (A controlar)**")
        item_b = st.selectbox(
            "Columna ITEM (Excel 2):",
            df_b.columns,
            index=buscar_columna_por_defecto(df_b.columns, "ITEM", 0),
        )
        mod_b = st.selectbox(
            "Columna MODELO (Excel 2):",
            df_b.columns,
            index=buscar_columna_por_defecto(df_b.columns, "MODELO", 0),
        )
        ncm_b = st.selectbox(
            "Columna NCM (Excel 2):",
            df_b.columns,
            index=buscar_columna_por_defecto(df_b.columns, "NCM", 0),
        )
        cant_b = st.selectbox(
            "Columna CANTIDAD (Excel 2):",
            df_b.columns,
            index=buscar_columna_por_defecto(df_b.columns, "CANTIDAD", 0),
        )
        uni_b = st.selectbox(
            "Columna UNIDAD DECLARADA (Excel 2):",
            df_b.columns,
            index=buscar_columna_por_defecto(df_b.columns, "UNIDAD DECLARADA", 0),
        )

    if st.button("Procesar y Comparar Planillas", type="primary"):
      with st.spinner("Comparando MODELO, NCM, CANTIDAD y UNIDAD..."):
        # --- PREPARAR EXCEL 1 (BASE) ---
        df_a_proc = df_a.copy()
        df_a_proc["_Fila_Ex1"] = (df_a_proc.index + 2).astype(str)
        df_a_proc["_Item_Ex1"] = df_a_proc[item_a].fillna("S/N").astype(str).str.strip()
        df_a_proc["_Ubicacion_1"] = (
            "Ítem " + df_a_proc["_Item_Ex1"] + " (Fila " + df_a_proc["_Fila_Ex1"] + ")"
        )

        df_a_proc["_mod_norm"] = df_a_proc[mod_a].apply(normalizar_codigo)
        df_a_proc = df_a_proc[df_a_proc["_mod_norm"] != ""].copy()

        df_a_proc["_ncm_norm"] = df_a_proc[ncm_a].apply(normalizar_ncm)
        df_a_proc["_cant_norm"] = df_a_proc[cant_a].apply(normalizar_cantidad)
        df_a_proc["_uni_norm"] = df_a_proc[uni_a].apply(normalizar_texto)

        def armar_registro_1(row):
          return {
              "ubicacion": row["_Ubicacion_1"],
              "ncm_orig": str(row[ncm_a]) if pd.notna(row[ncm_a]) else "",
              "cant_orig": str(row[cant_a]) if pd.notna(row[cant_a]) else "",
              "uni_orig": str(row[uni_a]) if pd.notna(row[uni_a]) else "",
              "ncm_norm": row["_ncm_norm"],
              "cant_norm": row["_cant_norm"],
              "uni_norm": row["_uni_norm"],
          }

        df_a_proc["_reg_1"] = df_a_proc.apply(armar_registro_1, axis=1)
        res_a = df_a_proc.groupby("_mod_norm", as_index=False).agg({"_reg_1": list})

        # --- PREPARAR EXCEL 2 (A CONTROLAR) ---
        df_b_proc = df_b.copy()
        df_b_proc["Fila_Excel_2"] = df_b_proc.index + 2
        df_b_proc["Item_Excel_2"] = df_b_proc[item_b].fillna("").astype(str).str.strip()
        df_b_proc["_mod_norm"] = df_b_proc[mod_b].apply(normalizar_codigo)
        df_b_proc = df_b_proc[df_b_proc["_mod_norm"] != ""].copy()

        df_b_proc["_ncm_norm_b"] = df_b_proc[ncm_b].apply(normalizar_ncm)
        df_b_proc["_cant_norm_b"] = df_b_proc[cant_b].apply(normalizar_cantidad)
        df_b_proc["_uni_norm_b"] = df_b_proc[uni_b].apply(normalizar_texto)

        # --- CRUCE LEFT ---
        comparacion = pd.merge(
            df_b_proc, res_a, on="_mod_norm", how="left", indicator=True
        )

        def ncm_coincide(n1_str, n2_str):
          if not n1_str and not n2_str:
            return True
          if not n1_str or not n2_str:
            return False
          largo = min(len(n1_str), len(n2_str))
          return n1_str[:largo] == n2_str[:largo]

        resultados = []
        for _, fila in comparacion.iterrows():
          item_2_val = fila["Item_Excel_2"]
          fila_2_val = fila["Fila_Excel_2"]
          mod_2_val = fila[mod_b]
          ncm_2_orig = fila[ncm_b] if pd.notna(fila[ncm_b]) else ""
          cant_2_orig = fila[cant_b] if pd.notna(fila[cant_b]) else ""
          uni_2_orig = fila[uni_b] if pd.notna(fila[uni_b]) else ""

          if fila["_merge"] == "left_only":
            resultados.append({
                "Item_Excel_2": item_2_val,
                "Fila_Excel_2": fila_2_val,
                "MODELO": mod_2_val,
                "Ubicacion_en_Excel_1": "NO ENCONTRADO",
                "Estado": "NO ESTA EN EXCEL 1",
                "Detalle_Diferencias": "El MODELO no existe en Excel 1",
                "NCM_Ex2": ncm_2_orig,
                "NCM_Ex1": "",
                "CANTIDAD_Ex2": cant_2_orig,
                "CANTIDAD_Ex1": "",
                "UNIDAD_Ex2": uni_2_orig,
                "UNIDAD_Ex1": "",
            })
            continue

          registros_1 = fila["_reg_1"]
          ncm_2_n = fila["_ncm_norm_b"]
          cant_2_n = fila["_cant_norm_b"]
          uni_2_n = fila["_uni_norm_b"]

          coincidencia_exacta = None
          mejor_candidato = registros_1[0]
          menor_errores = 4

          for reg in registros_1:
            err_ncm = 0 if ncm_coincide(reg["ncm_norm"], ncm_2_n) else 1
            err_cant = 0 if reg["cant_norm"] == cant_2_n else 1
            err_uni = 0 if reg["uni_norm"] == uni_2_n else 1
            total_err = err_ncm + err_cant + err_uni

            if total_err == 0:
              coincidencia_exacta = reg
              break
            if total_err < menor_errores:
              menor_errores = total_err
              mejor_candidato = reg

          todas_ubicaciones = " | ".join([r["ubicacion"] for r in registros_1])

          if coincidencia_exacta:
            resultados.append({
                "Item_Excel_2": item_2_val,
                "Fila_Excel_2": fila_2_val,
                "MODELO": mod_2_val,
                "Ubicacion_en_Excel_1": coincidencia_exacta["ubicacion"],
                "Estado": "OK",
                "Detalle_Diferencias": "Todo coincide",
                "NCM_Ex2": ncm_2_orig,
                "NCM_Ex1": coincidencia_exacta["ncm_orig"],
                "CANTIDAD_Ex2": cant_2_orig,
                "CANTIDAD_Ex1": coincidencia_exacta["cant_orig"],
                "UNIDAD_Ex2": uni_2_orig,
                "UNIDAD_Ex1": coincidencia_exacta["uni_orig"],
            })
          else:
            difs = []
            if not ncm_coincide(mejor_candidato["ncm_norm"], ncm_2_n):
              difs.append("NCM")
            if mejor_candidato["cant_norm"] != cant_2_n:
              difs.append("CANTIDAD")
            if mejor_candidato["uni_norm"] != uni_2_n:
              difs.append("UNIDAD DECLARADA")

            resultados.append({
                "Item_Excel_2": item_2_val,
                "Fila_Excel_2": fila_2_val,
                "MODELO": mod_2_val,
                "Ubicacion_en_Excel_1": todas_ubicaciones,
                "Estado": "DIFIERE DATOS",
                "Detalle_Diferencias": "Difiere en: " + ", ".join(difs),
                "NCM_Ex2": ncm_2_orig,
                "NCM_Ex1": mejor_candidato["ncm_orig"],
                "CANTIDAD_Ex2": cant_2_orig,
Usa el código con precaución.
"CANTIDAD_Ex1": mejor_candidato["cant_orig"],
"UNIDAD_Ex2": uni_2_orig,
"UNIDAD_Ex1": mejor_candidato["uni_orig"],
})
df_salida = pd.DataFrame(resultados)
# Ordenar errores arriba manteniendo orden original
orden = {"DIFIERE DATOS": 0, "NO ESTA EN EXCEL 1": 1, "OK": 2}
df_salida["_orden"] = df_salida["Estado"].map(orden)
df_salida = df_salida.sort_values(
by=["_orden", "Fila_Excel_2"]
).drop(columns=["_orden"])
# --- GENERAR EXCEL CON FORMATO ---
buffer_temp = io.BytesIO()
df_salida.to_excel(buffer_temp, index=False)
buffer_temp.seek(0)
wb = load_workbook(buffer_temp)
ws = wb.active
ws.auto_filter.ref = ws.dimensions
ws.freeze_panes = "A2"
encabezado_fill = PatternFill(
start_color="D9E1F2", end_color="D9E1F2", fill_type="solid"
)
for cell in ws[1]:
cell.fill = encabezado_fill
cell.font = Font(bold=True)
rojo = PatternFill(
start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"
)
amarillo = PatternFill(
start_color="FFEB9C", end_color="FFEB9C", fill_type="solid"
)
verde = PatternFill(
start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"
)
col_estado_idx = list(df_salida.columns).index("Estado") + 1
max_col = len(df_salida.columns)
for row in range(2, ws.max_row + 1):
estado = ws.cell(row=row, column=col_estado_idx).value
color = (
verde
if estado == "OK"
else (rojo if estado == "DIFIERE DATOS" else amarillo)
)
for col in range(1, max_col + 1):
ws.cell(row=row, column=col).fill = color
for col in ws.columns:
max_len = max(len(str(cell.value or "")) for cell in col)
ws.column_dimensions[col[0].column_letter].width = min(
max_len + 5, 45
)
output_final = io.BytesIO()
wb.save(output_final)
output_final.seek(0)
# --- RESULTADOS EN PANTALLA ---
st.success("¡Control finalizado!")
m1, m2, m3 = st.columns(3)
m1.metric("Difiere Datos", (df_salida["Estado"] == "DIFIERE DATOS").sum())
m2.metric(
"No está en Excel 1",
(df_salida["Estado"] == "NO ESTA EN EXCEL 1").sum(),
)
m3.metric("OK", (df_salida["Estado"] == "OK").sum())
st.download_button(
label="📥 Descargar Control_Completo.xlsx",
data=output_final,
file_name="Control_Completo.xlsx",
mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
st.dataframe(df_salida, use_container_width=True)
except Exception as e:
st.error(f"Ocurrió un error al procesar las planillas: {e}")