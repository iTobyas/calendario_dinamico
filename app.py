import streamlit as st
import json
import os
import io
import calendar
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side

# Configuración de la página
st.set_page_config(
    page_title="Calendario 2027",
    page_icon="📅",
    layout="wide"
)

# CSS personalizado (Naranja + letra de tareas más grande + columna de semana)
st.markdown("""
<style>
    .dia-card {
        background-color: #1e2129;
        border: 1px solid #313644;
        border-radius: 8px;
        padding: 9px;
        min-height: 105px;
        margin-bottom: 4px;
        font-size: 0.95rem;
        line-height: 1.4;
        word-wrap: break-word;
        overflow-wrap: break-word;
        white-space: normal;
    }
    .dia-card-activo {
        background-color: #2d2219;
        border: 2px solid #ff7f11;
    }
    .dia-num {
        font-weight: bold;
        font-size: 1.05rem;
        margin-bottom: 5px;
        color: #ffffff;
    }
    .tarea-item {
        color: #eef1f6;
        margin-bottom: 4px;
        border-bottom: 1px solid #2b303c;
        padding-bottom: 3px;
        font-size: 0.92rem;
    }
    .tarea-hecha {
        color: #7d8597;
        text-decoration: line-through;
    }
    .badge-vac {
        display: inline-block;
        font-size: 0.78rem;
        font-weight: bold;
        padding: 2px 6px;
        border-radius: 4px;
        margin-bottom: 4px;
        margin-right: 3px;
        color: #111;
    }
    .vac-fabrizzio {
        background-color: #ffb703;
    }
    .vac-antonio {
        background-color: #38bdf8;
    }
    .sem-badge {
        background-color: #16181f;
        border: 1px solid #313644;
        border-radius: 8px;
        padding: 8px 4px;
        min-height: 105px;
        display: flex;
        align-items: center;
        justify-content: center;
        text-align: center;
        font-weight: bold;
        font-size: 0.85rem;
        color: #ff9f45;
    }
    /* Botón primario en color naranja */
    button[kind="primary"] {
        background-color: #ff7f11 !important;
        border-color: #ff7f11 !important;
        color: #ffffff !important;
    }
    button[kind="primary"]:hover {
        background-color: #e66e00 !important;
        border-color: #e66e00 !important;
    }
</style>
""", unsafe_allow_html=True)

# Rutas de archivos
DATA_DIR = os.path.join(os.path.dirname(__file__), 'data')
JSON_FILE = os.path.join(DATA_DIR, 'tareas_2027.json')

if not os.path.exists(DATA_DIR):
    os.makedirs(DATA_DIR)

def guardar_datos(datos):
    with open(JSON_FILE, 'w', encoding='utf-8') as f:
        json.dump(datos, f, ensure_ascii=False, indent=4)

def cargar_datos():
    base = {
        "tareas": {},
        "vacaciones": {
            "Fabrizzio": {"dias_previos": 0.0, "semanas": []},
            "Antonio": {"dias_previos": 0.0, "semanas": []}
        }
    }
    if os.path.exists(JSON_FILE):
        try:
            with open(JSON_FILE, 'r', encoding='utf-8') as f:
                contenido = json.load(f)
                if "tareas" not in contenido and "vacaciones" not in contenido:
                    base["tareas"] = contenido
                    return base
                if "tareas" not in contenido:
                    contenido["tareas"] = {}
                if "vacaciones" not in contenido:
                    contenido["vacaciones"] = base["vacaciones"]
                for p in ["Fabrizzio", "Antonio"]:
                    if p not in contenido["vacaciones"]:
                        contenido["vacaciones"][p] = {"dias_previos": 0.0, "semanas": []}
                    if "saldo_extra" in contenido["vacaciones"][p]:
                        contenido["vacaciones"][p]["dias_previos"] = max(
                            0.0, float(contenido["vacaciones"][p].pop("saldo_extra"))
                        )
                    contenido["vacaciones"][p].setdefault("dias_previos", 0.0)
                    contenido["vacaciones"][p].setdefault("semanas", [])
                return contenido
        except Exception:
            pass
    return base

def calcular_dias_vacaciones(persona, mes_num, info_vac):
    """Calcula: (meses transcurridos * 2.5) + dias_previos - suma_dias_reales_usados"""
    acumulado_meses = mes_num * 2.5
    previos = max(0.0, float(info_vac[persona].get("dias_previos", 0.0)))
    usados = 0
    for sem in info_vac[persona].get("semanas", []):
        f_ini = date.fromisoformat(sem["inicio"])
        f_fin = date.fromisoformat(sem["fin"])
        usados += (f_fin - f_ini).days + 1
    disponibles = acumulado_meses + previos - usados
    return disponibles, acumulado_meses, previos, usados

def obtener_vacaciones_dia(fecha_str, info_vac):
    personas = []
    for persona in ["Fabrizzio", "Antonio"]:
        for semana in info_vac.get(persona, {}).get("semanas", []):
            if semana["inicio"] <= fecha_str <= semana["fin"]:
                personas.append(persona)
                break
    return personas

def numero_semana_2027(mes_num, dia_en_semana):
    """Cuenta correlativamente desde la Semana 1 (primera semana de enero 2027) hasta fin de año."""
    f = date(2027, mes_num, dia_en_semana)
    lunes_inicio_2027 = date(2026, 12, 28)
    return ((f - lunes_inicio_2027).days // 7) + 1

def generar_excel_mes(mes_num, mes_nombre, tareas_dict, info_vac):
    wb = Workbook()
    ws = wb.active
    ws.title = f"{mes_nombre} 2027"

    ws.merge_cells("A1:H1")
    titulo = ws["A1"]
    titulo.value = f"CALENDARIO {mes_nombre.upper()} 2027"
    titulo.font = Font(size=16, bold=True, color="FFFFFF")
    titulo.fill = PatternFill(start_color="FF7F11", end_color="FF7F11", fill_type="solid")
    titulo.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    dias_header = ["Semana", "Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
    borde = Border(
        left=Side(style="thin", color="888888"),
        right=Side(style="thin", color="888888"),
        top=Side(style="thin", color="888888"),
        bottom=Side(style="thin", color="888888")
    )

    for col_idx, d_nom in enumerate(dias_header, start=1):
        celda = ws.cell(row=2, column=col_idx, value=d_nom)
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = PatternFill(start_color="313644", end_color="313644", fill_type="solid")
        celda.alignment = Alignment(horizontal="center", vertical="center")
        celda.border = borde
        ws.column_dimensions[celda.column_letter].width = 12 if col_idx == 1 else 23
    ws.row_dimensions[2].height = 22

    semanas = calendar.monthcalendar(2027, mes_num)
    fila_actual = 3

    for semana in semanas:
        max_lineas = 4
        primer_dia_valido = next(d for d in semana if d != 0)
        num_sem = numero_semana_2027(mes_num, primer_dia_valido)

        c_sem = ws.cell(row=fila_actual, column=1, value=f"Semana {num_sem}")
        c_sem.font = Font(bold=True, size=10, color="FF7F11")
        c_sem.fill = PatternFill(start_color="F5F5F5", end_color="F5F5F5", fill_type="solid")
        c_sem.alignment = Alignment(horizontal="center", vertical="center")
        c_sem.border = borde

        for col_idx, dia in enumerate(semana, start=2):
            celda = ws.cell(row=fila_actual, column=col_idx)
            celda.border = borde
            celda.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

            if dia == 0:
                celda.value = ""
                celda.fill = PatternFill(start_color="F0F0F0", end_color="F0F0F0", fill_type="solid")
            else:
                fecha_str = f"2027-{mes_num:02d}-{dia:02d}"
                lineas = [str(dia)]

                vacs = obtener_vacaciones_dia(fecha_str, info_vac)
                for p in vacs:
                    lineas.append(f"[VAC: {p}]")

                for t in tareas_dict.get(fecha_str, []):
                    estado = "✓ " if t.get("hecho") else "• "
                    lineas.append(f"{estado}{t['texto']}")

                celda.value = "\n".join(lineas)
                celda.font = Font(size=10)
                if vacs:
                    celda.fill = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")

                if len(lineas) > max_lineas:
                    max_lineas = len(lineas)

        ws.row_dimensions[fila_actual].height = max(75, max_lineas * 16)
        fila_actual += 1

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()

# Cargar estado
datos = cargar_datos()
tareas_dict = datos["tareas"]
vac_dict = datos["vacaciones"]

if "dia_seleccionado" not in st.session_state:
    st.session_state.dia_seleccionado = "2027-01-01"

MESES = [
    "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
    "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"
]
DIAS_SEMANA = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"]
ICONOS_PRIO = {"Alta": "🔴", "Media": "🟡", "Baja": "🟢"}

st.title("📅 Calendario 2027")

# --- BARRA LATERAL ---
with st.sidebar:
    st.header("Navegación")
    mes_nombre = st.selectbox("Selecciona el mes", MESES, index=0)
    mes_num = MESES.index(mes_nombre) + 1

    st.divider()
    st.subheader("Resumen del mes")
    prefijo_mes = f"2027-{mes_num:02d}"
    total_mes = 0
    completadas_mes = 0
    for fecha_k, lista_t in tareas_dict.items():
        if fecha_k.startswith(prefijo_mes):
            total_mes += len(lista_t)
            completadas_mes += sum(1 for t in lista_t if t.get("hecho"))
    st.metric("Tareas del mes", f"{completadas_mes} / {total_mes}")

    excel_bytes = generar_excel_mes(mes_num, mes_nombre, tareas_dict, vac_dict)
    st.download_button(
        label="📥 Exportar Excel para imprimir",
        data=excel_bytes,
        file_name=f"Calendario_{mes_nombre}_2027.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

    st.divider()
    st.subheader("🏖️ Vacaciones (+2.5 días/mes)")

    for persona in ["Fabrizzio", "Antonio"]:
        disp, acum, previos, usados = calcular_dias_vacaciones(persona, mes_num, vac_dict)
        st.markdown(f"**{persona}**")
        st.metric(
            label=f"2027: {acum:.1f} + Previos: {previos:.1f} | Usados: {usados} d",
            value=f"{max(0.0, disp):.1f} días disp."
        )
        if disp < 0:
            st.warning(f"Tienes {abs(disp):.1f} días de exceso registrados. Elimina un rango o suma días previos.")

        with st.expander(f"Días previos / Ver rangos de {persona}"):
            nuevo_previo = st.number_input(
                "Días previos",
                min_value=0.0,
                value=float(vac_dict[persona].get("dias_previos", 0.0)),
                step=0.5,
                key=f"prev_{persona}"
            )
            if nuevo_previo != float(vac_dict[persona].get("dias_previos", 0.0)):
                vac_dict[persona]["dias_previos"] = nuevo_previo
                guardar_datos(datos)
                st.rerun()

            semanas_p = vac_dict[persona].get("semanas", [])
            if not semanas_p:
                st.caption("Sin rangos asignados.")
            else:
                for idx_s, sem in enumerate(semanas_p):
                    d_ini = date.fromisoformat(sem["inicio"])
                    d_fin = date.fromisoformat(sem["fin"])
                    n_dias = (d_fin - d_ini).days + 1
                    c1, c2 = st.columns([0.75, 0.25])
                    c1.caption(f"{sem['inicio']} al {sem['fin']} ({n_dias}d)")
                    if c2.button("🗑️", key=f"delvac_{persona}_{idx_s}"):
                        vac_dict[persona]["semanas"].pop(idx_s)
                        guardar_datos(datos)
                        st.rerun()

# --- LAYOUT PRINCIPAL ---
col_cal, col_panel = st.columns([2.8, 1])

with col_cal:
    st.subheader(f"{mes_nombre} 2027")

    cols_header = st.columns([0.75, 1, 1, 1, 1, 1, 1, 1])
    cols_header[0].markdown(
        "<div style='text-align:center; font-weight:bold; padding-bottom:6px; color:#ff9f45;'>Sem</div>",
        unsafe_allow_html=True
    )
    for i, d_nombre in enumerate(DIAS_SEMANA, start=1):
        cols_header[i].markdown(
            f"<div style='text-align:center; font-weight:bold; padding-bottom:6px;'>{d_nombre}</div>",
            unsafe_allow_html=True
        )

    semanas = calendar.monthcalendar(2027, mes_num)

    for semana in semanas:
        cols_dias = st.columns([0.75, 1, 1, 1, 1, 1, 1, 1])

        primer_dia_valido = next(d for d in semana if d != 0)
        num_sem = numero_semana_2027(mes_num, primer_dia_valido)
        cols_dias[0].markdown(
            f"<div class='sem-badge'>Semana<br>{num_sem}</div>",
            unsafe_allow_html=True
        )

        for i, dia in enumerate(semana, start=1):
            if dia == 0:
                cols_dias[i].write("")
            else:
                fecha_str = f"2027-{mes_num:02d}-{dia:02d}"
                tareas_dia = tareas_dict.get(fecha_str, [])
                es_activo = (st.session_state.dia_seleccionado == fecha_str)
                clase_activa = "dia-card-activo" if es_activo else ""

                vacs_dia = obtener_vacaciones_dia(fecha_str, vac_dict)
                badges_html = "".join(
                    f"<span class='badge-vac {'vac-fabrizzio' if p == 'Fabrizzio' else 'vac-antonio'}'>🏖️ {p}</span>"
                    for p in vacs_dia
                )

                items_html = "".join(
                    f"<div class='{'tarea-item tarea-hecha' if t.get('hecho') else 'tarea-item'}'>• {t['texto'].replace('<', '&lt;').replace('>', '&gt;')}</div>"
                    for t in tareas_dia
                )

                tarjeta_html = (
                    f"<div class='dia-card {clase_activa}'>"
                    f"<div class='dia-num'>{dia}</div>"
                    f"{badges_html}"
                    f"{items_html}"
                    f"</div>"
                )

                with cols_dias[i]:
                    st.markdown(tarjeta_html, unsafe_allow_html=True)
                    tipo_btn = "primary" if es_activo else "secondary"
                    if st.button("Seleccionar", key=f"btn_{fecha_str}", use_container_width=True, type=tipo_btn):
                        st.session_state.dia_seleccionado = fecha_str
                        st.rerun()

with col_panel:
    fecha_sel = st.session_state.dia_seleccionado
    f_obj = date.fromisoformat(fecha_sel)
    nombre_dia_sel = DIAS_SEMANA[f_obj.weekday()]

    st.subheader(f"📝 {nombre_dia_sel} {f_obj.day} de {MESES[f_obj.month - 1]}")

    # Asignar rango de fechas de vacaciones con validación estricta
    with st.expander("🏖️ Asignar vacaciones (rango de fechas)", expanded=False):
        c_ini, c_fin = st.columns(2)
        f_ini_vac = c_ini.date_input(
            "Fecha inicio",
            value=f_obj,
            min_value=date(2027, 1, 1),
            max_value=date(2027, 12, 31),
            key=f"vac_ini_{fecha_sel}"
        )
        f_fin_default = min(f_obj + timedelta(days=6), date(2027, 12, 31))
        f_fin_vac = c_fin.date_input(
            "Fecha fin",
            value=f_fin_default,
            min_value=date(2027, 1, 1),
            max_value=date(2027, 12, 31),
            key=f"vac_fin_{fecha_sel}"
        )

        if f_fin_vac < f_ini_vac:
            st.error("La fecha de fin no puede ser anterior a la fecha de inicio.")
        else:
            dias_solicitados = (f_fin_vac - f_ini_vac).days + 1
            st.caption(f"Duración seleccionada: **{dias_solicitados} día(s)**")

            for persona in ["Fabrizzio", "Antonio"]:
                disp, _, _, _ = calcular_dias_vacaciones(persona, mes_num, vac_dict)
                alcanza = (disp >= dias_solicitados)

                if alcanza:
                    if st.button(
                        f"Asignar a {persona} (quedaría con {disp - dias_solicitados:.1f} d)",
                        key=f"addvac_{persona}",
                        use_container_width=True
                    ):
                        vac_dict[persona]["semanas"].append({
                            "inicio": f_ini_vac.isoformat(),
                            "fin": f_fin_vac.isoformat()
                        })
                        guardar_datos(datos)
                        st.rerun()
                else:
                    st.button(
                        f"{persona}: saldo insuficiente ({max(0.0, disp):.1f} / {dias_solicitados} d)",
                        key=f"lockvac_{persona}",
                        disabled=True,
                        use_container_width=True
                    )

    # Formulario para agregar tarea
    with st.form("form_nueva_tarea", clear_on_submit=True):
        texto_tarea = st.text_input("Nueva tarea", placeholder="Escribe una tarea...")
        prioridad = st.selectbox("Prioridad", ["Alta", "Media", "Baja"], index=1)
        repetir = st.checkbox(f"Repetir todos los {nombre_dia_sel} de 2027")
        btn_agregar = st.form_submit_button("➕ Agregar", use_container_width=True)

        if btn_agregar and texto_tarea.strip():
            nueva = {
                "texto": texto_tarea.strip(),
                "prioridad": prioridad,
                "hecho": False
            }

            if repetir:
                actual = f_obj
                fin_2027 = date(2027, 12, 31)
                while actual <= fin_2027:
                    f_str = actual.isoformat()
                    if f_str not in tareas_dict:
                        tareas_dict[f_str] = []
                    tareas_dict[f_str].append(dict(nueva))
                    actual += timedelta(days=7)
            else:
                if fecha_sel not in tareas_dict:
                    tareas_dict[fecha_sel] = []
                tareas_dict[fecha_sel].append(nueva)

            guardar_datos(datos)
            st.rerun()

    st.divider()

    # Lista de tareas del día seleccionado
    tareas_actuales = tareas_dict.get(fecha_sel, [])

    if not tareas_actuales:
        st.info("No hay tareas para este día.")
    else:
        for idx, t in enumerate(tareas_actuales):
            c_check, c_txt, c_del = st.columns([0.15, 0.7, 0.15])

            with c_check:
                hecho_nuevo = st.checkbox(
                    "hecho",
                    value=t.get("hecho", False),
                    key=f"chk_{fecha_sel}_{idx}",
                    label_visibility="collapsed"
                )
                if hecho_nuevo != t.get("hecho", False):
                    tareas_dict[fecha_sel][idx]["hecho"] = hecho_nuevo
                    guardar_datos(datos)
                    st.rerun()

            with c_txt:
                prio_ico = ICONOS_PRIO.get(t.get("prioridad", "Media"), "⚪")
                if t.get("hecho"):
                    st.markdown(f"~~{prio_ico} {t['texto']}~~")
                else:
                    st.markdown(f"{prio_ico} {t['texto']}")

            with c_del:
                if st.button("🗑️", key=f"del_{fecha_sel}_{idx}"):
                    tareas_dict[fecha_sel].pop(idx)
                    if not tareas_dict[fecha_sel]:
                        del tareas_dict[fecha_sel]
                    guardar_datos(datos)
                    st.rerun()