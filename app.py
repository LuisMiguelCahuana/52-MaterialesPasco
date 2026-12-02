import streamlit as st
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from datetime import datetime, date
from io import BytesIO
import gspread
import hashlib

st.set_page_config(page_title="Extracción de materiales - Pasco", page_icon="🧰", layout="wide")

HOJAS_ORIGEN = ["MC-UB PAS", "MC-UR PAS"]
FILA_ENCABEZADOS = 3
FILA_INICIO = 4

COLUMNAS_SALIDA = [
    "unidad_negocio", "periodo", "fecha", "suministro", "cuadrilla", "zona",
    "material electrocentro", "cantidad",
    "material menudos global micha", "cantidad menudos", "hoja_origen"
]

# Materiales identificados por los encabezados reales de la fila 3.
# Electrocentro: CV:ED (100:134); menudos: EF:GE (136:187).
RANGO_ELECTROCENTRO = range(100, 135)
RANGO_MENUDOS = range(136, 188)


def limpio(v):
    if v is None:
        return ""
    return " ".join(str(v).replace("\n", " ").split()).strip()


def valido(v):
    if v is None:
        return False
    if isinstance(v, str):
        return bool(v.strip())
    if isinstance(v, (int, float)):
        return v != 0
    return True


def extraer(archivo, periodo):
    """
    Procesa cada hoja en una sola lectura secuencial.
    ITEM (columna A) identifica el registro y SUMINISTRO es obligatorio.
    Los datos generales se repiten en cada fila de material para que
    ninguna línea de salida quede vacía desde suministro en adelante.
    """
    archivo.seek(0)
    wb = load_workbook(archivo, data_only=True, read_only=True)

    faltantes = [s for s in HOJAS_ORIGEN if s not in wb.sheetnames]
    if faltantes:
        wb.close()
        raise ValueError("No se encontraron las hojas requeridas: " + ", ".join(faltantes))

    registros = []
    resumen_control = []

    for nombre_hoja in HOJAS_ORIGEN:
        ws = wb[nombre_hoja]

        encabezado_fila = next(
            ws.iter_rows(min_row=3, max_row=3, min_col=1, max_col=187, values_only=True)
        )
        encabezados_e = [
            (col, limpio(encabezado_fila[col - 1]))
            for col in range(100, 135)
            if limpio(encabezado_fila[col - 1])
        ]
        encabezados_m = [
            (col, limpio(encabezado_fila[col - 1]))
            for col in range(136, 188)
            if limpio(encabezado_fila[col - 1])
        ]

        filas_item = 0
        filas_con_suministro = 0
        filas_sin_suministro = 0
        filas_con_material = 0

        for numero_fila, fila in enumerate(
            ws.iter_rows(min_row=4, max_col=187, values_only=True), start=4
        ):
            item = fila[0]  # A: ITEM
            if item is None or str(item).strip() == "":
                continue
            filas_item += 1

            # Identificación tomada directamente de los encabezados de fila 3.
            suministro = fila[1]   # B: SUMINISTRO
            nombre_tecnico = fila[10]  # K: TÉCNICO RESPONSABLE
            servicio = fila[4]     # E: SERVICIO ELECTRICO
            fecha = fila[11]       # L: FECHA DE EJECUCIÓN

            # No se exporta un registro si no tiene suministro. Se informa
            # en el control de calidad para que el origen pueda corregirse.
            if suministro is None or str(suministro).strip() == "":
                filas_sin_suministro += 1
                continue
            filas_con_suministro += 1

            mats_e = [
                (nombre, fila[col - 1])
                for col, nombre in encabezados_e
                if valido(fila[col - 1])
            ]
            mats_m = [
                (nombre, fila[col - 1])
                for col, nombre in encabezados_m
                if valido(fila[col - 1])
            ]

            if not mats_e and not mats_m:
                continue
            filas_con_material += 1

            # Se emparejan las listas por orden de aparición. En cada fila
            # se repiten los datos de suministro, fecha, técnico y servicio.
            total = max(len(mats_e), len(mats_m))
            for i in range(total):
                nom_e, cant_e = mats_e[i] if i < len(mats_e) else ("", "")
                nom_m, cant_m = mats_m[i] if i < len(mats_m) else ("", "")
                registros.append({
                    "unidad_negocio": "Pasco",
                    "periodo": int(periodo),
                    "fecha": fecha,
                    "suministro": suministro,
                    "cuadrilla": nombre_tecnico,
                    "zona": servicio,
                    "material electrocentro": nom_e,
                    "cantidad": cant_e,
                    "material menudos global micha": nom_m,
                    "cantidad menudos": cant_m,
                    "hoja_origen": nombre_hoja,
                })

        resumen_control.append({
            "hoja": nombre_hoja,
            "ITEM detectados": filas_item,
            "ITEM con suministro": filas_con_suministro,
            "ITEM sin suministro (omitidos)": filas_sin_suministro,
            "ITEM con materiales": filas_con_material,
        })

    wb.close()

    detalle = pd.DataFrame(registros, columns=COLUMNAS_SALIDA)

    # Comprobación estricta: la salida nunca debe contener suministro vacío.
    if not detalle.empty:
        vacios = detalle["suministro"].isna() | detalle["suministro"].astype(str).str.strip().eq("")
        if vacios.any():
            raise ValueError(
                f"Se detectaron {int(vacios.sum())} filas de salida sin suministro. "
                "Se detuvo la exportación para evitar generar un Excel incompleto."
            )

    def resumen(col_mat, col_cant):
        if detalle.empty:
            return pd.DataFrame(columns=["material", "cantidad total"])
        d = detalle.loc[
            detalle[col_mat].astype(str).str.strip() != "",
            [col_mat, col_cant]
        ].copy()
        d[col_cant] = pd.to_numeric(d[col_cant], errors="coerce").fillna(0)
        return (
            d.groupby(col_mat, as_index=False)[col_cant].sum()
            .rename(columns={col_mat: "material", col_cant: "cantidad total"})
            .sort_values("material")
            .reset_index(drop=True)
        )

    return (
        detalle,
        resumen("material electrocentro", "cantidad"),
        resumen("material menudos global micha", "cantidad menudos"),
        pd.DataFrame(resumen_control),
    )


def dar_formato(ws, anchos):
    borde = Side(style="thin", color="B7C9D6")
    for celda in ws[1]:
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = PatternFill("solid", fgColor="17365D")
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        celda.border = Border(bottom=borde)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 32
    for col, ancho in anchos.items():
        ws.column_dimensions[col].width = ancho
    for fila in ws.iter_rows(min_row=2):
        for celda in fila:
            celda.alignment = Alignment(vertical="center", wrap_text=True)


def generar_excel(detalle, electro, menudos):
    bio = BytesIO()
    wb = Workbook()
    hojas = [
        ("Detalle materiales", detalle, {"A":16,"B":12,"C":21,"D":14,"E":34,"F":24,"G":48,"H":14,"I":60,"J":16,"K":18}),
        ("Resumen Electrocentro", electro, {"A":65,"B":20}),
        ("Resumen Menudos", menudos, {"A":65,"B":20}),
    ]
    for idx, (nombre, df, anchos) in enumerate(hojas):
        ws = wb.active if idx == 0 else wb.create_sheet()
        ws.title = nombre
        ws.append(COLUMNAS_SALIDA if idx == 0 else list(df.columns))
        for registro in df.itertuples(index=False, name=None):
            ws.append([None if pd.isna(v) else v for v in registro])
        dar_formato(ws, anchos)
        if idx == 0:
            for celda in ws["C"][1:]:
                if isinstance(celda.value, (datetime, date)):
                    celda.number_format = "yyyy-mm-dd hh:mm:ss"
            for celda in ws["B"][1:]:
                celda.number_format = "0"
    wb.save(bio)
    bio.seek(0)
    return bio.getvalue()


GOOGLE_SHEET_ID = "1gNq2nuNGfogcgcq7gsIqmQ5BZmMuWiSgAbDLpytJTIY"
GOOGLE_WORKSHEET_NAME = "MATERIALES"
GOOGLE_SHEETS_URL = "https://docs.google.com/spreadsheets/d/1gNq2nuNGfogcgcq7gsIqmQ5BZmMuWiSgAbDLpytJTIY/edit?gid=1959921993#gid=1959921993"


def guardar_google(detalle, modo):
    if detalle.empty:
        raise ValueError("No hay registros para guardar.")
    if "gcp_service_account" not in st.secrets:
        raise RuntimeError("Faltan las credenciales gcp_service_account en Streamlit Secrets.")
    cliente = gspread.service_account_from_dict(dict(st.secrets["gcp_service_account"]))
    documento = cliente.open_by_key(GOOGLE_SHEET_ID)
    hoja = documento.worksheet(GOOGLE_WORKSHEET_NAME)
    existentes = hoja.row_values(1)

    if modo == "Reemplazar toda la hoja":
        hoja.clear()
        hoja.append_row(COLUMNAS_SALIDA, value_input_option="RAW")
    elif not existentes:
        hoja.append_row(COLUMNAS_SALIDA, value_input_option="RAW")
    else:
        if existentes[:len(COLUMNAS_SALIDA)] != COLUMNAS_SALIDA:
            raise ValueError("Los encabezados de MATERIALES no coinciden con las 11 columnas esperadas.")

    filas = []
    for reg in detalle[COLUMNAS_SALIDA].itertuples(index=False, name=None):
        fila = []
        for v in reg:
            if pd.isna(v):
                fila.append("")
            elif isinstance(v, (datetime, date, pd.Timestamp)):
                fila.append(v.strftime("%Y-%m-%d %H:%M:%S"))
            else:
                fila.append(v.item() if hasattr(v, "item") else v)
        filas.append(fila)
    if filas:
        hoja.append_rows(filas, value_input_option="USER_ENTERED")
    return len(filas)


st.title("🧰 Extracción de materiales – Pasco")
st.write("Procesa conjuntamente las hojas MC-UB PAS y MC-UR PAS y genera el Excel con el formato Pasco.xlsx.")

archivo = st.file_uploader("1. Carga VALORIZACIÓN OCTUBRE 2026 - CP UU.EE. PASCO.xlsx", type=["xlsx"])
periodo = st.text_input("2. Digita el periodo (formato AAAAMM)", placeholder="Ejemplo: 202610", max_chars=6).strip()
periodo_ok = len(periodo) == 6 and periodo.isdigit() and 1 <= int(periodo[4:6]) <= 12

if st.button("Extraer materiales", type="primary", use_container_width=True):
    if archivo is None:
        st.error("Primero carga el archivo de valorización.")
    elif not periodo_ok:
        st.error("Ingresa un periodo válido de seis dígitos, por ejemplo 202610.")
    else:
        try:
            with st.spinner("Extrayendo materiales de MC-UB PAS y MC-UR PAS..."):
                detalle, electro, menudos, control = extraer(archivo, periodo)
                st.session_state["pasco_detalle"] = detalle
                st.session_state["pasco_electro"] = electro
                st.session_state["pasco_menudos"] = menudos
                st.session_state["pasco_control"] = control
                st.session_state["pasco_archivo"] = archivo.name
                st.session_state.pop("pasco_guardado", None)
        except Exception as e:
            st.error(f"No se pudo procesar el archivo: {e}")

if "pasco_detalle" in st.session_state:
    detalle = st.session_state["pasco_detalle"]
    electro = st.session_state["pasco_electro"]
    menudos = st.session_state["pasco_menudos"]
    control = st.session_state["pasco_control"]
    with st.expander("Control de extracción por ITEM y hoja", expanded=True):
        st.dataframe(control, use_container_width=True, hide_index=True)
        if "ITEM sin suministro (omitidos)" in control.columns and control["ITEM sin suministro (omitidos)"].sum() > 0:
            st.warning(
                f"Se omitieron {int(control['ITEM sin suministro (omitidos)'].sum())} ITEM "
                "porque la columna SUMINISTRO está vacía en el archivo original."
            )
    st.success(f"Extracción completada: {len(detalle):,} filas.")
    c1,c2,c3=st.columns(3)
    c1.metric("Registros extraídos", f"{len(detalle):,}")
    c2.metric("Materiales Electrocentro", f"{len(electro):,}")
    c3.metric("Materiales menudos", f"{len(menudos):,}")
    t1,t2,t3=st.tabs(["Detalle materiales","Resumen Electrocentro","Resumen Menudos"])
    with t1:
        st.dataframe(detalle, use_container_width=True, height=420)
    with t2:
        st.dataframe(electro, use_container_width=True, hide_index=True)
    with t3:
        st.dataframe(menudos, use_container_width=True, hide_index=True)

    st.subheader("Almacenamiento en Google Sheets")
    st.caption("Destino: pestaña MATERIALES. Elige cómo deseas guardar los registros.")
    modo = st.radio("¿Cómo deseas guardar los registros?",
                    ["Reemplazar toda la hoja","Agregar al final"], horizontal=True)
    if modo == "Reemplazar toda la hoja":
        st.warning("Se eliminará todo el contenido actual de MATERIALES antes de cargar los registros de Pasco.")
        confirmar = st.checkbox("Confirmo que deseo reemplazar toda la hoja MATERIALES")
    else:
        st.info("Se conservará todo el contenido actual y los nuevos registros se añadirán al final.")
        confirmar = True

    if st.button("☁️ Guardar en Google Sheets – MATERIALES",
                 use_container_width=True, disabled=not confirmar):
        try:
            with st.spinner("Guardando en Google Sheets..."):
                total = guardar_google(detalle, modo)
            st.success(f"Se guardaron {total:,} filas en MATERIALES.")
            st.markdown(f"[Abrir Google Sheets]({GOOGLE_SHEETS_URL})")
        except Exception as e:
            st.error(f"No se pudo guardar en Google Sheets: {e}")

    excel = generar_excel(detalle, electro, menudos)
    st.download_button("⬇️ Descargar Excel de materiales", data=excel,
                       file_name=f"Extraccion_Materiales_Pasco_{periodo}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       type="primary", use_container_width=True)

st.caption("Fuentes: MC-UB PAS y MC-UR PAS. El Excel conserva los 11 encabezados del modelo Pasco.xlsx.")
