import streamlit as st
import pandas as pd
import openpyxl
import io, os, math, datetime

# --- CONFIGURACIÓN DE PÁGINA ---
st.set_page_config(page_title="Generador de Bitácoras de Combustible", page_icon="⛽", layout="wide")
st.title("⛽ Generador Automatizado de Bitácoras de Combustible")
st.caption("Dirección de Desarrollo Urbano y Medio Ambiente | H. Ayuntamiento de Campeche")

RUTAS_PLANTILLA_LOCAL = [
    "7.DESARROLLO URBANO Y MED AMBIENTE.xlsx",
    "plantilla.xlsx",
    "1.FORMATO BITACORA 2024 - 2027 OK (1).xlsx",
    "1.FORMATO BITACORA 2024 - 2027.xlsx",
]
plantilla_detectada = next((r for r in RUTAS_PLANTILLA_LOCAL if os.path.exists(r)), None)

# --- CATÁLOGO DE VEHÍCULOS (placas vigentes 2026, sin guiones) ---
PLACAS_ACTIVAS = {
    "85GWU7", "86GWU7", "86GWU8", "87GWU8",   # Desarrollo Urbano (4 motos)
    "DFT565C",                                  # Jetta Desarrollo Urbano
    "88GWU7", "88GWU8", "89GWU8", "90GWU8",    # Inspección (4 motos)
    "91GWU7",                                   # Suzuki diligencias
    "CN2633B",                                  # RAM (única camioneta)
}

MAPEO_PLACAS = {
    "85GWU7": "85GWU7", "41GMP6": "85GWU7",
    "86GWU7": "86GWU7", "42GMP6": "86GWU7",
    "86GWU8": "86GWU8", "43GMP6": "86GWU8",
    "87GWU8": "87GWU8", "44GMP6": "87GWU8",
    "88GWU7": "88GWU7", "55GMP6": "88GWU7",
    "88GWU8": "88GWU8", "48GMP6": "88GWU8",
    "89GWU7": "89GWU7", "49GMP6": "89GWU7",
    "89GWU8": "89GWU8", "50GMP6": "89GWU8",
    "90GWU8": "90GWU8", "30GMP6": "90GWU8",
    "90GWU7": "90GWU7", "38GMP6": "90GWU7",
    "91GWU7": "91GWU7", "51GMP6": "91GWU7",
    "CN2633B": "CN2633B", "CP4880A": "CN2633B",
    "DFT565C": "DFT565C", "DJJ982A": "DFT565C",
    "93GWU7": "93GWU7", "32GMP6": "93GWU7",
    "CN2632B": "CN2632B", "CP4881A": "CN2632B",
}

MARCAS_POR_PLACA = {
    "85GWU7": "SUZUKI 113cc", "86GWU7": "SUZUKI 113cc",
    "86GWU8": "SUZUKI 113cc", "87GWU8": "SUZUKI 2019",
    "88GWU7": "HONDA CGL125", "88GWU8": "SUZUKI 2019",
    "89GWU8": "SUZUKI 2019", "90GWU8": "HONDA 2022",
    "91GWU7": "SUZUKI 2020", "CN2633B": "RAM 701",
    "DFT565C": "JETTA CLASICO",
}

ANIOS_POR_PLACA = {
    "85GWU7": 2020, "86GWU7": 2020, "86GWU8": 2020, "87GWU8": 2019,
    "88GWU7": 2013, "88GWU8": 2019, "89GWU8": 2019, "90GWU8": 2022,
    "91GWU7": 2020, "CN2633B": 2020, "DFT565C": 2013,
}

PRECIOS = {"MAGNA": 23.99, "PREMIUM": 26.95, "DIESEL": 27.00}
NOMBRES_DIAS = {
    0: "Lunes", 1: "Martes", 2: "Miércoles", 3: "Jueves",
    4: "Viernes", 5: "Sábado", 6: "Domingo"
}

# --- FUNCIONES AUXILIARES ---
def normalizar_placa(p):
    if p is None:
        return ""
    return str(p).replace("-", "").replace(" ", "").upper().strip()

def placa_a_vigente(p):
    return MAPEO_PLACAS.get(normalizar_placa(p), normalizar_placa(p))

def detectar_tipo_plantilla(wb):
    if not wb:
        return "BITACORA"
    if "BITACORA VEHICULOS" in wb.sheetnames:
        return "BITACORA"
    ws0 = wb[wb.sheetnames[0]]
    for row in ws0.iter_rows(max_row=10, values_only=True):
        for cell in row:
            if cell and "PEMEX" in str(cell).upper():
                return "PEMEX"
    if len(wb.sheetnames) > 3:
        return "PEMEX"
    return "BITACORA"

def extraer_info_hoja(ws):
    info = {"serie": "", "tipo": "", "anio": "", "placa": ""}
    for r in range(1, 30):
        v = ws.cell(row=r, column=1).value
        if v and "NUMERO DE SERIE" in str(v).upper():
            fr = r + 1
            info["serie"] = ws.cell(row=fr, column=1).value or ""
            info["tipo"] = ws.cell(row=fr, column=4).value or "MOTOCICLETA"
            info["anio"] = ws.cell(row=fr, column=7).value or ""
            info["placa"] = ws.cell(row=fr, column=8).value or ""
            break
    return info

def obtener_max_litros(tipo_str):
    t = str(tipo_str).upper()
    if "JETTA" in t or "VOLKSWAGEN" in t or "V.W." in t or "AUTOMOVIL" in t:
        return 41.0
    if "JIMNY" in t:
        return 41.0
    if "RAM" in t or "CAMIONETA" in t or "PICK" in t or "NISSAN" in t:
        return 83.36
    if "MOTOCARRO" in t:
        return 12.0
    if "MOTOCICLETA" in t or "MOTO" in t:
        return 8.33
    if any(b in t for b in ["SUZUKI", "HONDA", "DINAMO", "CGL", "U5", "113CC", "125", "149"]):
        return 8.33
    return 15.0

def extraer_vehiculos_pemex(wb):
    vehiculos = []
    for sname in wb.sheetnames:
        if sname.upper().endswith(" R"):
            continue
        placa_actual = placa_a_vigente(sname)
        es_activo = placa_actual in PLACAS_ACTIVAS
        info = extraer_info_hoja(wb[sname])
        tipo = MARCAS_POR_PLACA.get(placa_actual, info["tipo"]) or info["tipo"]
        max_litros = obtener_max_litros(tipo)
        vehiculos.append({
            "hoja": sname, "placa": placa_actual, "tipo": tipo,
            "total_litros": 0.0, "max_litros_carga": max_litros,
            "activo": es_activo, "combustible": "MAGNA",
            "anio": ANIOS_POR_PLACA.get(placa_actual, info["anio"]),
        })
    df = pd.DataFrame(vehiculos)
    if not df.empty:
        df = df[["placa", "tipo", "total_litros", "max_litros_carga",
                 "activo", "combustible", "hoja", "anio"]]
    return df

def extraer_info_bitacora(wb):
    hoja = "BITACORA VEHICULOS" if "BITACORA VEHICULOS" in wb.sheetnames else wb.sheetnames[0]
    ws = wb[hoja]
    placa = ws["L9"].value or ws["C9"].value or ""
    tipo = ws["E9"].value or ""
    anio = ws["I9"].value or ""
    return {
        "placa": placa_a_vigente(placa) if placa else "",
        "tipo": tipo,
        "anio": anio,
        "hoja": hoja,
    }

def build_df_bitacora(placas_sel):
    rows = []
    for p in placas_sel:
        tipo = MARCAS_POR_PLACA.get(p, "VEHICULO")
        rows.append({
            "placa": p,
            "tipo": tipo,
            "total_litros": 0.0,
            "max_litros_carga": obtener_max_litros(tipo),
            "activo": True,
            "combustible": "MAGNA",
            "hoja": p,
            "anio": ANIOS_POR_PLACA.get(p, ""),
        })
    return pd.DataFrame(rows)

def encontrar_filas_datos_pemex(ws):
    fila_header = None
    for r in range(1, 40):
        v = ws.cell(row=r, column=1).value
        if v and "11 FECHA DE SUMINISTRO" in str(v).upper():
            fila_header = r
            break
    if fila_header is None:
        return None, None
    fila_ini = fila_header + 2
    fila_total = None
    for r in range(fila_ini, fila_ini + 60):
        v = ws.cell(row=r, column=1).value
        if v and "17 TOTAL" in str(v).upper():
            fila_total = r
            break
    fila_fin = (fila_total - 1) if fila_total else fila_ini + 30
    return fila_ini, fila_fin

# --- FUNCIONES DE REPARTO Y BALANCEO ---
def repartir_bolsa_global(df, bolsa_total, tope_mensual_camioneta=260.0, tope_mensual_auto=200.0):
    df_res = df.copy()
    activos_mask = df_res["activo"] == True
    if not activos_mask.any() or bolsa_total <= 0:
        df_res["total_litros"] = 0.0
        return df_res

    topes_mensuales = pd.Series(index=df_res[activos_mask].index, dtype=float)
    for idx, row in df_res[activos_mask].iterrows():
        tipo_u = str(row["tipo"]).upper()
        if "RAM" in tipo_u or "CAMIONETA" in tipo_u:
            topes_mensuales[idx] = tope_mensual_camioneta
        elif "JETTA" in tipo_u or "VOLKSWAGEN" in tipo_u or "AUTOMOV" in tipo_u:
            topes_mensuales[idx] = tope_mensual_auto
        else:
            topes_mensuales[idx] = 9999.0

    pesos = df_res.loc[activos_mask, "max_litros_carga"].apply(math.sqrt)
    asignaciones = pd.Series(0.0, index=df_res[activos_mask].index)
    remanente = float(bolsa_total)
    disponibles = asignaciones.index.tolist()

    while remanente > 0.01 and disponibles:
        suma_pesos = pesos.loc[disponibles].sum()
        if suma_pesos <= 0:
            break
        nuevos_disponibles = []
        repartido_en_ronda = 0.0
        for idx in disponibles:
            cuota = (pesos[idx] / suma_pesos) * remanente
            espacio = topes_mensuales[idx] - asignaciones[idx]
            if cuota >= espacio:
                asignaciones[idx] = topes_mensuales[idx]
                repartido_en_ronda += espacio
            else:
                asignaciones[idx] += cuota
                repartido_en_ronda += cuota
                nuevos_disponibles.append(idx)
        remanente = round(remanente - repartido_en_ronda, 4)
        disponibles = nuevos_disponibles

    if remanente > 0.01:
        extra = remanente / len(asignaciones)
        asignaciones += extra

    asignaciones = asignaciones.round(2)
    diferencia = round(bolsa_total - asignaciones.sum(), 2)
    motos_idx = [i for i in asignaciones.index if "MOTOCICLETA" in str(df_res.loc[i, "tipo"]).upper()]
    idx_ajuste = motos_idx[-1] if motos_idx else asignaciones.index[-1]
    asignaciones.loc[idx_ajuste] = round(asignaciones.loc[idx_ajuste] + diferencia, 2)

    df_res["total_litros"] = 0.0
    df_res.loc[activos_mask, "total_litros"] = asignaciones
    return df_res

def balancear_litros(total_litros, max_litros):
    if total_litros <= 0:
        return []
    n_cargas = math.ceil(total_litros / max_litros)
    step = 10 if max_litros >= 40 else (5 if max_litros >= 15 else 1)
    total_int = int(total_litros)
    cents = round(total_litros - total_int, 2)
    for cand_high in range(int(max_litros), max(int(total_litros / n_cargas) - 1, step - 1), -step):
        cand_low = cand_high - step
        if cand_low <= 0:
            continue
        diff = total_int - n_cargas * cand_low
        if diff >= 0 and diff % step == 0:
            k = diff // step
            if 0 <= k <= n_cargas:
                highs = [cand_high] * k
                lows = [cand_low] * (n_cargas - k)
                alternated = []
                while highs or lows:
                    if highs:
                        alternated.append(highs.pop(0))
                    if lows:
                        alternated.append(lows.pop(0))
                alternated[-1] = round(alternated[-1] + cents, 2)
                return alternated
    base = round(total_litros / n_cargas, 2)
    loads = [base] * (n_cargas - 1)
    loads.append(round(total_litros - sum(loads), 2))
    return loads

def asignar_fechas_alternadas(fechas_disponibles, n_cargas):
    if n_cargas <= 0 or not fechas_disponibles:
        return []
    if n_cargas >= len(fechas_disponibles):
        return fechas_disponibles[:n_cargas]
    pares = fechas_disponibles[0::2]
    impares = fechas_disponibles[1::2]
    if n_cargas <= len(pares):
        step = len(pares) / n_cargas
        return sorted([pares[min(int(round(i * step)), len(pares) - 1)] for i in range(n_cargas)])
    else:
        faltantes = n_cargas - len(pares)
        step = len(impares) / faltantes
        extra = [impares[min(int(round(i * step)), len(impares) - 1)] for i in range(faltantes)]
        return sorted(pares + extra)

# --- FUNCIONES DE ESCRITURA ---
def escribir_pemex(ws, datos, fechas, litros):
    fila_ini, fila_fin = encontrar_filas_datos_pemex(ws)
    if not fila_ini:
        return False
    n = min(len(fechas), len(litros), fila_fin - fila_ini + 1)
    for i in range(n):
        r = fila_ini + i
        ws.cell(row=r, column=1).value = fechas[i].strftime("%Y-%m-%d")
        ws.cell(row=r, column=5).value = round(float(litros[i]), 2)
        ws.cell(row=r, column=5).number_format = '0.00'
        ws.cell(row=r, column=7).value = "N/F"
        ws.cell(row=r, column=4).value = datos.get("combustible", "MAGNA")
    for r in range(fila_ini + n, fila_fin + 1):
        ws.cell(row=r, column=1).value = None
        ws.cell(row=r, column=5).value = None
        ws.cell(row=r, column=7).value = None
    return True

def escribir_bitacora_interna(wb, datos, fechas, litros, fecha_entrega, destino, responsable, km_ini, rendimiento):
    hoja = "BITACORA VEHICULOS" if "BITACORA VEHICULOS" in wb.sheetnames else wb.sheetnames[0]
    ws = wb[hoja]
    ws["B9"] = datos.get("placa", "")
    ws["D9"] = datos.get("tipo", "")
    ws["K9"] = datos.get("placa", "")
    fila_ini, fila_fin = 13, 24
    n = min(len(fechas), len(litros), fila_fin - fila_ini + 1)
    precio = PRECIOS.get(datos.get("combustible", "MAGNA"), 23.99)
    km = km_ini
    for i in range(n):
        r = fila_ini + i
        ws.cell(row=r, column=2).value = fechas[i].strftime("%d/%m/%Y")
        ws.cell(row=r, column=3).value = round(float(litros[i]), 2)
        ws.cell(row=r, column=4).value = precio
        ws.cell(row=r, column=5).value = round(litros[i] * precio, 2)
        ws.cell(row=r, column=6).value = km
        km_fin = km + round(litros[i] * rendimiento)
        ws.cell(row=r, column=7).value = km_fin
        ws.cell(row=r, column=8).value = rendimiento
        ws.cell(row=r, column=9).value = responsable
        km = km_fin
    for r in range(fila_ini + n, fila_fin + 1):
        for c in range(2, 10):
            ws.cell(row=r, column=c).value = None
    ws["D25"] = round(sum(litros[:n]), 2)
    ws["E25"] = round(sum(litros[:n]) * precio, 2)
    ws["B27"] = fecha_entrega
    ws["B28"] = destino
    ws["B29"] = f"Responsable: {responsable}"
    return n > 0

# --- BARRA LATERAL ---
with st.sidebar:
    st.header("⚙️ Estado de la Plantilla")
    if plantilla_detectada:
        st.success(f"✅ Plantilla detectada: `{os.path.basename(plantilla_detectada)}`")
    else:
        st.warning("⚠️ Sube una plantilla:")
    uploaded_file = st.file_uploader("Reemplazar plantilla (opcional)", type=["xlsx"])

    st.markdown("---")
    st.header("📅 Configuración del Periodo")
    fecha_ini = st.date_input("Inicio", datetime.date(2026, 9, 26))
    fecha_fin = st.date_input("Fin", datetime.date(2026, 10, 25))

    dias_autorizados = [0, 1, 3, 4]
    fechas_teoricas = []
    cur = fecha_ini
    while cur <= fecha_fin:
        if cur.weekday() in dias_autorizados:
            fechas_teoricas.append(cur)
        cur += datetime.timedelta(days=1)

    st.markdown("---")
    st.header("🚫 Días Inhábiles")
    opciones_dias = [f"{d.strftime('%Y-%m-%d')} ({NOMBRES_DIAS[d.weekday()]})" for d in fechas_teoricas]
    dias_inhabiles = st.multiselect("Excluir:", options=opciones_dias)
    fechas_excluidas = {op.split(" ")[0] for op in dias_inhabiles}
    fechas_disponibles = [d for d in fechas_teoricas if d.strftime("%Y-%m-%d") not in fechas_excluidas]
    st.info(f"📅 **{len(fechas_disponibles)} fechas activas**")

    st.markdown("---")
    st.header("📝 Textos del Formato")
    fecha_entrega_txt = st.text_input("Fecha en Bitácora", "25 DE OCTUBRE DE 2026")
    destino_txt = st.text_input("Destino o Uso", "RECORRIDOS OPERATIVOS")
    responsable_txt = st.text_input("Responsable Operativo", "OPERADOR ASIGNADO")

    st.markdown("---")
    st.header("🚗 Odómetro (opcional)")
    km_inicial = st.number_input("Odómetro Inicial", value=0, step=1,
                                 help="0 = dejar columnas de odómetro en blanco")
    rendimiento = st.number_input("Rendimiento (km/l)", value=14, step=1)

if not fechas_disponibles:
    st.error("⚠️ Excluiste todas las fechas. Desmarca al menos una.")
    st.stop()

# --- DETECCIÓN DE PLANTILLA ---
wb_temp = None
if uploaded_file:
    wb_temp = openpyxl.load_workbook(uploaded_file)
elif plantilla_detectada:
    wb_temp = openpyxl.load_workbook(plantilla_detectada)

tipo_plantilla = detectar_tipo_plantilla(wb_temp)
st.markdown(f"### 🧾 Plantilla detectada: **{tipo_plantilla}**")

# --- SELECTOR DE TIPO DE BITÁCORA ---
st.subheader("1. ¿Qué bitácora se generará?")
opciones_bit = ["PEMEX (Safin)", "Bitácora interna (por vehículo)"]
default_idx = 0 if tipo_plantilla == "PEMEX" else 1
tipo_sel = st.radio(
    "Formato de salida:",
    opciones_bit,
    index=default_idx,
    horizontal=True,
    help="PEMEX = formato de suministro (hojas por vehículo con '11 FECHA DE SUMINISTRO'). "
         "Interna = formato de bitácora por vehículo (hoja 'BITACORA VEHICULOS')."
)
tipo_bitacora = "PEMEX" if tipo_sel.startswith("PEMEX") else "BITACORA"

if tipo_bitacora != tipo_plantilla:
    st.error(
        f"⚠️ La plantilla cargada es de tipo **{tipo_plantilla}**, pero elegiste generar **{tipo_bitacora}**. "
        "Sube la plantilla correcta o cambia tu selección."
    )
    st.stop()

# --- EXTRACCIÓN DE VEHÍCULOS SEGÚN EL TIPO ---
plantilla_key = uploaded_file.name if uploaded_file else (plantilla_detectada or "none")
df_key = f"{plantilla_key}_{tipo_bitacora}"

if st.session_state.get("df_key") != df_key:
    st.session_state.df_key = df_key
    if tipo_bitacora == "PEMEX":
        st.session_state.df_vehiculos = extraer_vehiculos_pemex(wb_temp)
    else:
        info_tpl = extraer_info_bitacora(wb_temp)
        default_placas = [info_tpl["placa"]] if info_tpl["placa"] in PLACAS_ACTIVAS else []
        st.session_state.df_vehiculos = build_df_bitacora(default_placas)

# --- SELECTOR DE VEHÍCULOS ---
st.subheader("2. Selección de Vehículos")
if tipo_bitacora == "PEMEX":
    placas_disponibles = sorted(st.session_state.df_vehiculos["placa"].unique().tolist())
    default_sel = [p for p in placas_disponibles if p in PLACAS_ACTIVAS]
else:
    placas_disponibles = sorted(PLACAS_ACTIVAS)
    info_tpl = extraer_info_bitacora(wb_temp)
    default_sel = [info_tpl["placa"]] if info_tpl["placa"] in PLACAS_ACTIVAS else []

placas_sel = st.multiselect(
    "🚗 Vehículos a incluir (deja vacío = todos los activos del catálogo):",
    options=placas_disponibles,
    default=default_sel,
    help="Para bitácora interna se generará una hoja por vehículo seleccionado."
)

if tipo_bitacora == "BITACORA":
    st.session_state.df_vehiculos = build_df_bitacora(placas_sel)

if not placas_sel and tipo_bitacora == "BITACORA":
    st.warning("⚠️ Selecciona al menos un vehículo para generar la bitácora interna.")
    st.stop()

# --- REPARTO AUTOMÁTICO ---
st.subheader("3. Cuotas Asignadas y Parámetros")
with st.container(border=True):
    st.markdown("#### 🎯 Reparto Automático del Total a Distribuir")
    col_tot1, col_tot2, col_tot3, col_tot4 = st.columns([2, 1.5, 1.5, 1.5])
    bolsa_litros = col_tot1.number_input(
        "Total de Litros a Repartir:",
        min_value=0.0, value=1256.0, step=50.0, format="%.2f"
    )
    tope_cam = col_tot2.number_input(
        "Tope Máx Camioneta (Mes):",
        min_value=50.0, value=260.0, step=20.0, format="%.2f"
    )
    tope_auto = col_tot3.number_input(
        "Tope Máx Auto/Jetta (Mes):",
        min_value=50.0, value=200.0, step=20.0, format="%.2f"
    )
    col_tot4.write("")
    col_tot4.write("")
    if col_tot4.button("⚡ Distribuir", use_container_width=True):
        if tipo_bitacora == "BITACORA":
            activos = st.session_state.df_vehiculos["placa"].isin(placas_sel)
            st.session_state.df_vehiculos["activo"] = activos
        st.session_state.df_vehiculos = repartir_bolsa_global(
            st.session_state.df_vehiculos,
            bolsa_litros,
            tope_mensual_camioneta=tope_cam,
            tope_mensual_auto=tope_auto
        )
        st.rerun()

st.caption("También puedes ajustar manualmente los litros en la tabla de abajo:")

df_edit = st.data_editor(
    st.session_state.df_vehiculos,
    column_config={
        "placa": st.column_config.TextColumn("Placa", disabled=True),
        "tipo": st.column_config.TextColumn("Marca y Tipo", disabled=True),
        "total_litros": st.column_config.NumberColumn(
            "Litros Totales (Mes)",
            help="Escribe los litros asignados.",
            format="%.2f L", min_value=0.0, step=10.0
        ),
        "max_litros_carga": st.column_config.NumberColumn("Tope Máx (L)", format="%.2f L", disabled=True),
        "activo": st.column_config.CheckboxColumn("¿Generar?", default=True),
        "combustible": st.column_config.SelectboxColumn("Combustible", options=["MAGNA", "PREMIUM", "DIESEL"]),
        "hoja": st.column_config.TextColumn("Hoja Excel", disabled=True),
        "anio": st.column_config.NumberColumn("Año", disabled=True),
    },
    use_container_width=True, hide_index=True, key="editor_principal"
)
st.session_state.df_vehiculos = df_edit

c1, c2 = st.columns(2)
c1.metric("Vehículos Activos", int(df_edit["activo"].sum()))
c2.metric("Total Litros a Repartir", f"{df_edit[df_edit['activo']]['total_litros'].sum():,.2f} L")

# --- VISTA PREVIA ---
st.markdown("---")
st.subheader("4. Vista Previa")
preview = []
for _, r in df_edit.iterrows():
    if not r.get("activo") or r["total_litros"] <= 0:
        continue
    cargas = balancear_litros(r["total_litros"], r["max_litros_carga"])
    fechas_asignadas = asignar_fechas_alternadas(fechas_disponibles, len(cargas))
    desglose_str = " | ".join([
        f"{f.strftime('%d/%b')} ({NOMBRES_DIAS[f.weekday()][:3]}): {c:.2f}L"
        for f, c in zip(fechas_asignadas, cargas)
    ])
    preview.append({
        "Placa": r["placa"], "Tipo": r["tipo"],
        "Cargas": len(cargas), "Total L": f"{sum(cargas):.2f}",
        "Fechas y Litros Asignados": desglose_str,
    })
if preview:
    st.dataframe(pd.DataFrame(preview), use_container_width=True, hide_index=True)
else:
    st.info("Escribe el total de litros arriba y presiona 'Distribuir', o edita la tabla.")

# --- GENERACIÓN ---
st.markdown("---")
st.subheader("5. Descargar Formatos")
if st.button("🚀 Generar Libro Excel"):
    if wb_temp is None:
        st.error("Sube una plantilla primero."); st.stop()

    wb = (openpyxl.load_workbook(io.BytesIO(uploaded_file.getvalue()))
          if uploaded_file else openpyxl.load_workbook(plantilla_detectada))
    generados = 0

    for _, row in df_edit.iterrows():
        if not row.get("activo") or row["total_litros"] <= 0:
            continue
        cargas = balancear_litros(row["total_litros"], row["max_litros_carga"])
        fechas_asignadas = asignar_fechas_alternadas(fechas_disponibles, len(cargas))

        if tipo_bitacora == "PEMEX":
            ws = wb[row["hoja"]]
            if escribir_pemex(ws, row.to_dict(), fechas_asignadas, cargas):
                generados += 1
        else:
            if escribir_bitacora_interna(
                wb, row.to_dict(), fechas_asignadas, cargas,
                fecha_entrega_txt, destino_txt, responsable_txt,
                km_inicial, rendimiento
            ):
                generados += 1

    if generados > 0:
        buffer = io.BytesIO(); wb.save(buffer); buffer.seek(0)
        nombre = "BITACORAS_PEMEX.xlsx" if tipo_bitacora == "PEMEX" else "BITACORAS_INTERNA.xlsx"
        st.success(f"✅ {generados} hoja(s) generadas.")
        st.download_button(
            "📥 Descargar Excel", data=buffer, file_name=nombre,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    else:
        st.warning("No hay vehículos seleccionados o no pusiste litros totales.")
