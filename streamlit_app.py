import streamlit as st
import os
import shutil
import time
import traceback
import json
import pandas as pd
import zipfile
from io import BytesIO
import gc
from scraper import WLHopperBot, BureauVeritasBot, lanzar_navegador_compartido
from playwright.sync_api import sync_playwright
from utils import extraer_internos, extraer_texto_de_archivo, calcular_vencimiento_semestral, asegurar_carpeta
import streamlit.components.v1 as components
import pytesseract
from PIL import Image, ImageEnhance
import re
import importlib
import utils
importlib.reload(utils)
from utils import extraer_internos, extraer_texto_de_archivo, calcular_vencimiento_semestral, asegurar_carpeta

from supabase import create_client, Client
from cryptography.fernet import Fernet
from datetime import datetime, timedelta

from sharepoint_config import STORAGE_STATE_PATH
from security_guard import HopperSecurityGuard, KillSwitchException
from auth_manager import SharePointAuthManager
from sharepoint_scraper import SharePointHopperBot
from lenor_scraper import LenorBot
from pdf_utils import extraer_datos_titulo_o_cedula, extraer_marca_modelo_de_certificado, extraer_serie_de_certificado
from sullapps_ui import inject_custom_css, sullapps_spinner, celebrate_success, verify_sullapps_sso, render_sullapps_portal_notice
try:
    from admin_view import render_kill_switch_banner, render_user_management
except ImportError:
    try:
        from admin_view import render_kill_switch_banner
    except ImportError:
        def render_kill_switch_banner(*args, **kwargs): return False
    render_user_management = None

# --- SISTEMA DE CONTROL DE ACCESO Y PERFILES (RBAC) ---
try:
    from user_profiles import (
        obtener_perfil,
        tiene_permiso_documentacion_completa,
        tiene_permiso_dashboard,
        cargar_perfiles
    )
except ImportError:
    def obtener_perfil(usuario):
        user_norm = (usuario or "").strip().lower()
        if user_norm in ["fcendra", "admin"] or user_norm.startswith("fcendra"):
            return {"rol": "admin", "permiso_documentacion_completa": True, "permiso_dashboard": True, "permiso_gestion_credenciales": True}
        if user_norm in ["ingnqn", "ingresosnqn"]:
            return {"rol": "ingresos", "permiso_documentacion_completa": True, "permiso_dashboard": False, "permiso_gestion_credenciales": False}
        return {"rol": "invitado", "permiso_documentacion_completa": False, "permiso_dashboard": False, "permiso_gestion_credenciales": False}
    def tiene_permiso_documentacion_completa(usuario):
        return obtener_perfil(usuario).get("permiso_documentacion_completa", False)
    def tiene_permiso_dashboard(usuario):
        return obtener_perfil(usuario).get("permiso_dashboard", False)
    def cargar_perfiles(supabase_client=None):
        pass

# --- CONFIGURACIÓN BÚNKER DE SEGURIDAD Y BD ---
try:
    SUPABASE_URL = st.secrets["SUPABASE_URL"]
    SUPABASE_KEY = st.secrets["SUPABASE_KEY"]
    supabase: Client = create_client(SUPABASE_URL, SUPABASE_KEY)
    
    FERNET_KEY = st.secrets["FERNET_KEY"].encode()
    cipher_suite = Fernet(FERNET_KEY)
except Exception as e:
    st.error(f"Error cargando secrets: {e}")
    supabase = None
    cipher_suite = None

security_guard = HopperSecurityGuard(supabase, cipher_suite)
auth_manager = SharePointAuthManager(security_guard, cipher_suite, supabase)
cargar_perfiles(supabase)

def encriptar(texto):
    if not texto or not cipher_suite: return ""
    return cipher_suite.encrypt(texto.encode()).decode()

def desencriptar(texto_cifrado):
    if not texto_cifrado or not cipher_suite: return ""
    try:
        return cipher_suite.decrypt(texto_cifrado.encode()).decode()
    except:
        return ""

def get_location_info(ip):
    if not ip or ip == "Desconocido": return "Desconocido"
    try:
        ip = ip.split(",")[0].strip()
        import requests
        r = requests.get(f"http://ip-api.com/json/{ip}", timeout=2)
        if r.status_code == 200:
            data = r.json()
            if data.get("status") == "success":
                return f"{data.get('city', '')}, {data.get('regionName', '')}, {data.get('countryCode', '')}".strip(", ")
    except:
        pass
    return "Desconocido"

def registrar_metrica(interno, fuente, exito=True):
    if not supabase: return
    try:
        # Intenta obtener IP (En Streamlit Cloud suele venir en los headers)
        try:
            from streamlit.web.server.websocket_headers import _get_websocket_headers
            headers = _get_websocket_headers()
            ip = headers.get("X-Forwarded-For", "Desconocido") if headers else "Desconocido"
        except:
            ip = "Desconocido"
            
        ubicacion = get_location_info(ip)
        
        minutos = 1
        data = {
            "usuario": st.session_state.get("logged_user", "desconocido"),
            "equipo": interno,
            "fuente": fuente,
            "fecha": datetime.now().isoformat(),
            "minutos_ahorrados": minutos,
            "exito": exito,
            "ip": f"{ip} ({ubicacion})"
        }
        supabase.table("metricas").insert(data).execute()
    except Exception as e:
        print(f"Error registrando métrica: {e}")


# --- AUDITORÍA Y LOGS TÉCNICOS (SOLO ADMIN) ---
LOGS_DIR_LOCAL = "logs_hopper"

def es_admin_avanzado(usuario: str) -> bool:
    u = (usuario or "").strip().lower()
    if u in ["fcendra", "admin"] or u.startswith("fcendra"):
        return True
    try:
        return (obtener_perfil(usuario).get("rol") or "").upper() == "ADMIN"
    except Exception:
        return False

def guardar_log_auditoria(usuario: str, internos: list, parametros: dict, resumen_equipos: list, debug_lines: list, hubo_error: bool = False) -> None:
    """Persiste el log técnico completo en Supabase (si existe la tabla hopper_logs) y en disco local."""
    ahora = datetime.now()
    ts_iso = ahora.isoformat()
    ts_file = ahora.strftime("%Y%m%d_%H%M%S")
    contenido_txt = "\n".join(debug_lines)
    internos_str = ", ".join(internos) if internos else "-"
    estado_corrida = "ERROR" if hubo_error else "OK"

    # 1. Respaldo local en disco (últimas 50 corridas)
    try:
        asegurar_carpeta(LOGS_DIR_LOCAL)
        user_safe = re.sub(r"[^a-zA-Z0-9_-]", "_", (usuario or "anon"))
        fname = os.path.join(LOGS_DIR_LOCAL, f"log_{ts_file}_{user_safe}.json")
        payload_local = {
            "fecha": ts_iso,
            "usuario": usuario or "desconocido",
            "estado": estado_corrida,
            "total_equipos": len(internos),
            "internos": internos_str,
            "parametros": parametros,
            "resumen": resumen_equipos,
            "log_completo": contenido_txt,
        }
        with open(fname, "w", encoding="utf-8") as f_log:
            json.dump(payload_local, f_log, ensure_ascii=False, indent=2)
        # Rotación: conservar los 50 más recientes
        existentes = sorted(
            [os.path.join(LOGS_DIR_LOCAL, f) for f in os.listdir(LOGS_DIR_LOCAL) if f.endswith(".json")],
            reverse=True,
        )
        for viejo in existentes[50:]:
            try:
                os.remove(viejo)
            except Exception:
                pass
    except Exception as e_loc:
        print(f"Error guardando log local: {e_loc}")

    # 2. Persistencia central en Supabase (tabla hopper_logs)
    if supabase:
        try:
            supabase.table("hopper_logs").insert({
                "fecha": ts_iso,
                "usuario": usuario or "desconocido",
                "estado": estado_corrida,
                "total_equipos": len(internos),
                "internos": internos_str[:2000],
                "parametros": json.dumps(parametros, ensure_ascii=False),
                "log_completo": contenido_txt[:100000],
            }).execute()
        except Exception as e_sb:
            print(f"Aviso Supabase hopper_logs (opcional): {e_sb}")

def cargar_logs_auditoria(limite: int = 50) -> tuple[list, str]:
    """Lee el historial de logs técnicos desde Supabase (preferido) o disco local."""
    if supabase:
        try:
            resp = supabase.table("hopper_logs").select("*").order("fecha", desc=True).limit(limite).execute()
            if resp.data is not None:
                return resp.data, "supabase"
        except Exception:
            pass
    # Fallback a disco local
    registros = []
    if os.path.exists(LOGS_DIR_LOCAL):
        archivos = sorted(
            [os.path.join(LOGS_DIR_LOCAL, f) for f in os.listdir(LOGS_DIR_LOCAL) if f.endswith(".json")],
            reverse=True,
        )[:limite]
        for path in archivos:
            try:
                with open(path, "r", encoding="utf-8") as f_in:
                    registros.append(json.load(f_in))
            except Exception:
                pass
    return registros, "local"


# --- CONFIGURACIÓN ---
_WLH3_ICON_PATH = "img/sullapps_logo_mini.png" if os.path.exists("img/sullapps_logo_mini.png") else "img/favicon.png"
st.set_page_config(page_title="WL Hopper 3.0 - Sullair Argentina", page_icon=_WLH3_ICON_PATH, layout="wide")
inject_custom_css()

# --- ESTILOS CSS ---
    
VERDE_SULLAIR = "#006837"
st.markdown(f"""
    <style>
    /* Base de la terminal */
    .terminal-box {{
        background-color: #1A1E24; color: #E5E7EB; font-family: 'JetBrains Mono', 'Consolas', monospace;
        font-size: 13px; padding: 16px; border-radius: 10px; 
        overflow-y: auto; border: 1px solid #2D333B;
        box-shadow: inset 0 2px 8px rgba(0,0,0,0.35);
    }}
    
    /* Layout exclusivo para Desktop (pantallas anchas) */
    @media (min-width: 768px) {{
        .terminal-box {{
            position: absolute; top: 0; bottom: 0; left: 0; right: 0; width: 100%; height: 100%; min-height: 535px;
        }}
        [data-testid="stHorizontalBlock"] {{
            align-items: stretch;
        }}
        [data-testid="stColumn"] {{
            position: relative;
        }}
    }}
    
    /* Layout para Móviles */
    @media (max-width: 767px) {{
        .terminal-box {{
            height: 400px;
            margin-top: 10px;
        }}
    }}
    
    /* Estilo para que el botón deshabilitado no flote */
    .stDownloadButton button {{
        margin-bottom: 0px !important;
        height: 45px !important;
    }}
    
    div.stButton > button:first-child {{ background-color: {VERDE_SULLAIR} !important; color: white !important; font-weight: bold; }}
    .log-entry {{ margin-bottom: 5px; border-bottom: 1px solid #333; padding-bottom: 2px; }}
    .logo-container {{ display: flex; justify-content: center; align-items: center; flex-direction: column; margin-bottom: 10px; }}
    
    @keyframes ellipsis {{
      0% {{ content: ""; }}
      25% {{ content: "."; }}
      50% {{ content: ".."; }}
      75% {{ content: "..."; }}
      100% {{ content: ""; }}
    }}
    .loading-dots::after {{
      content: "";
      animation: ellipsis 1.5s infinite;
    }}
    
    @keyframes blink {{
        0% {{ opacity: 1; }}
        50% {{ opacity: 0; }}
        100% {{ opacity: 1; }}
    }}
    .blink-cursor {{
        animation: blink 1s step-end infinite;
    }}
    </style>
    """, unsafe_allow_html=True)

# --- FUNCIÓN DE LOGIN (Control de Acceso + SSO SullApps) ---
def _cargar_credenciales_hopper3(usuario_app: str):
    if not supabase:
        return
    try:
        res = supabase.table("credenciales_sitios").select("*").eq("usuario_app", usuario_app).execute()
        wl_creds = {}
        bv_creds = {}
        sp_creds = {}
        lenor_creds = {}
        if res.data:
            for cred in res.data:
                s_name = cred.get("sitio", "")
                u_dec = desencriptar(cred.get("user_enc", ""))
                p_dec = desencriptar(cred.get("pass_enc", ""))
                
                if u_dec:
                    if s_name == "WL" or s_name.startswith("WL_"):
                        wl_creds[u_dec] = p_dec
                    elif s_name.startswith("BV_"):
                        bv_creds[u_dec] = p_dec
                    elif (s_name == "SHAREPOINT" or s_name.startswith("SP_")) and s_name not in ["SP_KILL_SWITCH", "SP_STORAGE_STATE"]:
                        sp_creds[u_dec] = p_dec
                    elif s_name == "LENOR" or s_name.startswith("LENOR_"):
                        lenor_creds[u_dec] = p_dec
        
        st.session_state["wl_creds_dict"] = wl_creds
        st.session_state["bv_creds_dict"] = bv_creds
        st.session_state["sp_creds_dict"] = sp_creds
        st.session_state["lenor_creds_dict"] = lenor_creds
        
        if wl_creds:
            first_wl = list(wl_creds.keys())[0]
            st.session_state["wl_user"] = first_wl
            st.session_state["wl_pw"] = wl_creds[first_wl]
        else:
            st.session_state["wl_user"], st.session_state["wl_pw"] = "", ""
            
        if bv_creds:
            first_bv = list(bv_creds.keys())[0]
            st.session_state["bv_user"] = first_bv
            st.session_state["bv_pw"] = bv_creds[first_bv]
        else:
            st.session_state["bv_user"], st.session_state["bv_pw"] = "", ""

        if not sp_creds:
            try:
                res_sp_corp = supabase.table("credenciales_sitios").select("*").in_("usuario_app", ["fcendra", "system_auth"]).execute()
                if res_sp_corp.data:
                    for cred in res_sp_corp.data:
                        s_name = cred.get("sitio", "")
                        if (s_name == "SHAREPOINT" or s_name.startswith("SP_")) and s_name not in ["SP_KILL_SWITCH", "SP_STORAGE_STATE"]:
                            u_dec = desencriptar(cred.get("user_enc", ""))
                            p_dec = desencriptar(cred.get("pass_enc", ""))
                            if u_dec:
                                sp_creds[u_dec] = p_dec
            except Exception as e_sp:
                print(f"Error fetching corporate SP creds: {e_sp}")

        if sp_creds:
            first_sp = list(sp_creds.keys())[0]
            st.session_state["sp_user"] = first_sp
            st.session_state["sp_pw"] = sp_creds[first_sp]
        elif os.path.exists(STORAGE_STATE_PATH):
            st.session_state["sp_user"] = "Sesión Corporativa Persistente"
            st.session_state["sp_pw"] = "********"
        else:
            st.session_state["sp_user"], st.session_state["sp_pw"] = "", ""

        if lenor_creds:
            first_lenor = list(lenor_creds.keys())[0]
            st.session_state["lenor_user"] = first_lenor
            st.session_state["lenor_pw"] = lenor_creds[first_lenor]
        else:
            st.session_state["lenor_user"] = "ingresosnqn@sullair.com.ar"
            st.session_state["lenor_pw"] = "Sullair2025"
    except Exception as e:
        print(f"Error fetching credentials: {e}")

def check_password():
    """Devuelve True si el usuario ingresó autenticado vía SSO SullApps."""
    if st.session_state.get("password_correct") is True and st.session_state.get("logged_user"):
        return True

    sso_identity = verify_sullapps_sso()
    if sso_identity:
        st.session_state["password_correct"] = True
        st.session_state["logged_user"] = sso_identity["username"]
        _cargar_credenciales_hopper3(sso_identity["username"])
        return True

    c_l1, c_l2, c_l3 = st.columns([1.2, 1, 1.2])
    with c_l2:
        try:
            st.image("img/WL Hopper Logo - nspc.png", use_container_width=True)
        except Exception:
            st.markdown("<h2 style='text-align: center;'>🚀 WL Hopper 3.0</h2>", unsafe_allow_html=True)

        render_sullapps_portal_notice(app_slug="wl-hopper-3")

    return False

# --- FLUJO PRINCIPAL ---
if check_password():

    # Detección de móvil
    components.html("""
        <script>
        const isMobile = window.innerWidth < 768;
        window.parent.postMessage({type: 'streamlit:setComponentValue', value: isMobile}, '*');
        </script>
    """, height=0)

    # --- ADMIN DASHBOARD, GESTIÓN DE USUARIOS Y LOGS TÉCNICOS (SIDEBAR) ---
    if es_admin_avanzado(st.session_state.get("logged_user", "")):
        with st.sidebar:
            st.markdown("### ⚙️ Panel de Admin")
            if st.button("👥 Gestión de Usuarios", use_container_width=True):
                st.session_state.show_user_editor = True
                st.session_state.show_dashboard = False
                st.session_state.show_audit_logs = False
                st.rerun()
            if supabase and st.button("📊 Abrir Dashboard", use_container_width=True):
                st.session_state.show_dashboard = True
                st.session_state.show_user_editor = False
                st.session_state.show_audit_logs = False
                st.rerun()
            if st.button("🧾 Historial de Logs", use_container_width=True):
                st.session_state.show_audit_logs = True
                st.session_state.show_dashboard = False
                st.session_state.show_user_editor = False
                st.rerun()

    # Vista: Historial de Logs Técnicos (Solo Admin)
    if st.session_state.get("show_audit_logs", False) and es_admin_avanzado(st.session_state.get("logged_user", "")):
        st.title("🧾 Historial de Logs Técnicos — WL Hopper")
        if st.button("⬅️ Volver a la App", type="primary"):
            st.session_state.show_audit_logs = False
            st.rerun()

        registros_logs, origen_logs = cargar_logs_auditoria(limite=60)
        if origen_logs == "supabase":
            st.caption("🗄️ Fuente: Supabase (`hopper_logs`) — historial persistente en la nube.")
        else:
            st.caption("💾 Fuente: almacenamiento local de esta instancia (`logs_hopper/`). Para persistencia permanente en la nube, creá la tabla `hopper_logs` en Supabase.")

        if not registros_logs:
            st.info("Todavía no hay corridas registradas en el historial de logs.")
        else:
            fcol1, fcol2 = st.columns(2)
            filtro_usr = fcol1.text_input("Filtrar por usuario", placeholder="ej: fcendra, ingresosnqn...")
            filtro_int = fcol2.text_input("Filtrar por interno", placeholder="ej: E040204, 3866...")

            filtrados = []
            for reg in registros_logs:
                u_val = str(reg.get("usuario", "")).lower()
                i_val = str(reg.get("internos", "")).lower()
                if filtro_usr and filtro_usr.strip().lower() not in u_val:
                    continue
                if filtro_int and filtro_int.strip().lower() not in i_val:
                    continue
                filtrados.append(reg)

            st.caption(f"Mostrando {len(filtrados)} de {len(registros_logs)} corridas.")
            for idx_l, reg in enumerate(filtrados):
                fecha_fmt = str(reg.get("fecha", ""))[:19].replace("T", " ")
                usr_lbl = reg.get("usuario", "desconocido")
                est_lbl = reg.get("estado", "OK")
                tot_lbl = reg.get("total_equipos", 0)
                ints_prev = str(reg.get("internos", "-"))
                if len(ints_prev) > 65:
                    ints_prev = ints_prev[:62] + "..."
                icono_est = "❌" if est_lbl == "ERROR" else "✅"
                with st.expander(f"{icono_est} [{fecha_fmt}] {usr_lbl} — {tot_lbl} eq. ({ints_prev})", expanded=(idx_l == 0)):
                    log_txt = reg.get("log_completo", "")
                    st.code(log_txt or "(Sin contenido)", language="text")
                    safe_ts = re.sub(r"[^0-9]", "", fecha_fmt) or str(idx_l)
                    st.download_button(
                        "📥 Descargar Log (.txt)",
                        data=log_txt.encode("utf-8"),
                        file_name=f"wlhopper_log_{safe_ts}_{usr_lbl}.txt",
                        mime="text/plain",
                        key=f"dl_audit_log_{idx_l}_{safe_ts}",
                    )
        st.stop()

    # Vista: Editor de Usuarios y Permisos (Solo Admin)
    if st.session_state.get("show_user_editor", False):
        if render_user_management:
            render_user_management(supabase)
        else:
            st.error("⚠️ El módulo de Gestión de Usuarios requiere actualizar `admin_view.py` y `user_profiles.py` en GitHub.")
            if st.button("⬅️ Volver a la App"):
                st.session_state.show_user_editor = False
                st.rerun()
        st.stop()

    if st.session_state.get("show_dashboard", False):
        st.title("📊 Dashboard de Métricas - WL Hopper")
        if st.button("⬅️ Volver a la App", type="primary"):
            st.session_state.show_dashboard = False
            st.rerun()
            
        try:
            res_met = supabase.table("metricas").select("*").execute()
            if not res_met.data:
                st.info("No hay métricas registradas aún.")
            else:
                import pandas as pd
                df = pd.DataFrame(res_met.data)
                df['fecha'] = pd.to_datetime(df['fecha'])
                
                # --- FILTRO TEMPORAL DINÁMICO ---
                st.markdown("### Filtro Temporal")
                # Por defecto muestra los últimos 30 días o desde el primer registro disponible
                min_date = df['fecha'].min().date()
                max_date = df['fecha'].max().date()
                default_start = max(min_date, max_date - timedelta(days=30))
                rango = st.date_input("Seleccionar rango de fechas", value=(default_start, max_date), min_value=min_date, max_value=max_date)
                
                if isinstance(rango, tuple) and len(rango) == 2:
                    start_date, end_date = rango
                    df = df[(df['fecha'].dt.date >= start_date) & (df['fecha'].dt.date <= end_date)]
                
                # KPIs
                total_items = len(df)
                total_minutos = df['minutos_ahorrados'].sum() if 'minutos_ahorrados' in df.columns else 0
                horas_ahorradas = total_minutos / 60
                
                exitosos = df['exito'].sum() if 'exito' in df.columns else total_items
                tasa_exito = (exitosos / total_items * 100) if total_items > 0 else 0
                
                c1, c2, c3 = st.columns(3)
                c1.metric("🤖 Total Ejecuciones", total_items)
                c2.metric("⏳ Tiempo Ahorrado", f"{horas_ahorradas:.1f} hs")
                c3.metric("✅ Tasa de Efectividad", f"{tasa_exito:.1f}%")
                
                st.divider()
                
                c_graf1, c_graf2 = st.columns(2)
                with c_graf1:
                    st.markdown("##### 👥 Uso por Usuario")
                    uso_usuario = df['usuario'].value_counts()
                    st.bar_chart(uso_usuario)
                    
                with c_graf2:
                    st.markdown("##### 📈 Actividad en el Tiempo")
                    # Agrupar por fecha
                    df['dia'] = df['fecha'].dt.date
                    actividad_diaria = df['dia'].value_counts().sort_index()
                    st.line_chart(actividad_diaria)
                    
                st.markdown("##### 📝 Registros Detallados")
                # Ocultar algunas columnas internas o mostrarlas mejor formateadas
                st.dataframe(df.drop(columns=['dia']).sort_values(by='fecha', ascending=False), use_container_width=True)
                
                # Exportar Excel
                import io
                excel_buffer = io.BytesIO()
                df.drop(columns=['dia']).to_excel(excel_buffer, index=False)
                st.download_button("📥 Descargar Reporte Completo (Excel)", data=excel_buffer.getvalue(), file_name="Reporte_Metricas.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        except Exception as e:
            st.error(f"Error cargando el Dashboard: {e}")
            
        st.stop()

    @st.dialog("Acerca de WL Hopper")
    def mostrar_about():
        c1, c2 = st.columns([1, 2])
        with c1:
            try:
                st.image("img/robot_diapos.png")
            except:
                st.write("🤖")
        with c2:
            st.markdown("""
            **WL Hopper** es una app diseñada para optimizar la descarga de certificados e informes desde **Worklift**, **Bureau Veritas**, **Lenor** y **SharePoint**.
            
            Inspirada en una tarea repetitiva que no quería seguirlo siendo, esta herramienta usa bots de navegación para estructurar la información y descargar PDFs en segundo plano.
            """)
        
        st.info("🚀 **Misión:** Automatizar y acelerar la descarga de certificados, informes técnicos y documentación oficial de maquinaria.")
        st.divider()
        st.caption("Desarrollado por Fede García Cendra - 2026")

    @st.dialog("🔐 Gestión de Credenciales de Sitios", width="large")
    def gestionar_credenciales_dialog():
        st.markdown("##### Configuración Segura de Acceso a Sitios")
        st.caption("Las credenciales se almacenan cifradas en la base de datos y solo se usan en tiempo de ejecución de los scrapers.")
        
        tab_wl, tab_bv, tab_lenor, tab_sp = st.tabs(["🏗️ Worklift", "🛡️ Bureau Veritas", "⚙️ Lenor", "📁 SharePoint (M365)"])
        
        wl_creds_dict = st.session_state.get("wl_creds_dict", {})
        bv_creds_dict = st.session_state.get("bv_creds_dict", {})
        lenor_creds_dict = st.session_state.get("lenor_creds_dict", {})
        sp_creds_dict = st.session_state.get("sp_creds_dict", {})
        
        # --- TAB 1: WORKLIFT ---
        with tab_wl:
            wl_opciones = list(wl_creds_dict.keys())
            wl_opts_all = wl_opciones + ["➕ Nueva Credencial..."] if wl_opciones else ["➕ Nueva Credencial..."]
            wl_activo = st.session_state.get("wl_user", "")
            wl_idx = wl_opts_all.index(wl_activo) if wl_activo in wl_opts_all else 0
            sel_wl = st.selectbox("Perfil WL", wl_opts_all, index=wl_idx, key="dialog_sel_wl")
            is_new_wl = (sel_wl == "➕ Nueva Credencial...")
            if not is_new_wl and sel_wl == wl_activo:
                st.caption("✅ **Credencial activa actualmente para las búsquedas en Worklift.**")
            wl_u = st.text_input("Usuario WL", value="" if is_new_wl else sel_wl, key=f"dialog_wl_u_{sel_wl}", disabled=not is_new_wl)
            wl_p = st.text_input("Contraseña WL", value="" if is_new_wl else wl_creds_dict.get(sel_wl, ""), type="password", key=f"dialog_wl_p_{sel_wl}")
            if not is_new_wl:
                c_wl_use, c_wl_save = st.columns(2)
                if c_wl_use.button("✅ Usar esta credencial", key="dialog_use_wl", use_container_width=True, type="primary"):
                    st.session_state["wl_user"] = sel_wl
                    st.session_state["wl_pw"] = wl_creds_dict.get(sel_wl, wl_p)
                    st.session_state["_pending_sb_wl"] = sel_wl
                    st.success(f"Credencial activa cambiada a {sel_wl}.")
                    st.rerun()
                btn_save_wl = c_wl_save.button("💾 Guardar cambios", key="dialog_btn_wl", use_container_width=True)
            else:
                btn_save_wl = st.button("💾 Guardar y Activar Credencial WL", key="dialog_btn_wl", use_container_width=True, type="primary")

            if btn_save_wl:
                wl_u_clean = (wl_u or "").strip()
                wl_p_clean = (wl_p or "").strip()
                if not wl_u_clean or not wl_p_clean:
                    st.error("Debes ingresar un usuario y contraseña.")
                elif supabase:
                    try:
                        sitio_val = f"WL_{st.session_state.get('logged_user', '')}_{wl_u_clean}"
                        res_wl = supabase.table("credenciales_sitios").select("id").eq("sitio", sitio_val).execute()
                        if res_wl.data:
                            supabase.table("credenciales_sitios").update({"user_enc": encriptar(wl_u_clean), "pass_enc": encriptar(wl_p_clean)}).eq("sitio", sitio_val).execute()
                        else:
                            supabase.table("credenciales_sitios").insert({"usuario_app": st.session_state.get('logged_user', ''), "sitio": sitio_val, "user_enc": encriptar(wl_u_clean), "pass_enc": encriptar(wl_p_clean)}).execute()
                        wl_creds_dict[wl_u_clean] = wl_p_clean
                        st.session_state["wl_creds_dict"] = wl_creds_dict
                        st.session_state["wl_user"] = wl_u_clean
                        st.session_state["wl_pw"] = wl_p_clean
                        st.session_state["_pending_sb_wl"] = wl_u_clean
                        st.success(f"Credencial de Worklift ({wl_u_clean}) guardada y activada.")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error: {e}")

        # --- TAB 2: BUREAU VERITAS ---
        with tab_bv:
            bv_opciones = list(bv_creds_dict.keys())
            bv_opts_all = bv_opciones + ["➕ Nueva Credencial..."] if bv_opciones else ["➕ Nueva Credencial..."]
            bv_activo = st.session_state.get("bv_user", "")
            bv_idx = bv_opts_all.index(bv_activo) if bv_activo in bv_opts_all else 0
            sel_bv = st.selectbox("Perfil BV", bv_opts_all, index=bv_idx, key="dialog_sel_bv")
            is_new_bv = (sel_bv == "➕ Nueva Credencial...")
            if not is_new_bv and sel_bv == bv_activo:
                st.caption("✅ **Credencial activa actualmente para Bureau Veritas.**")
            bv_u = st.text_input("Usuario BV", value="" if is_new_bv else sel_bv, key=f"dialog_bv_u_{sel_bv}", disabled=not is_new_bv)
            bv_p = st.text_input("Contraseña BV", value="" if is_new_bv else bv_creds_dict.get(sel_bv, ""), type="password", key=f"dialog_bv_p_{sel_bv}")
            if not is_new_bv:
                c_bv_use, c_bv_save = st.columns(2)
                if c_bv_use.button("✅ Usar esta credencial", key="dialog_use_bv", use_container_width=True, type="primary"):
                    st.session_state["bv_user"] = sel_bv
                    st.session_state["bv_pw"] = bv_creds_dict.get(sel_bv, bv_p)
                    st.session_state["_pending_sb_bv"] = sel_bv
                    st.success(f"Credencial activa de BV cambiada a {sel_bv}.")
                    st.rerun()
                btn_save_bv = c_bv_save.button("💾 Guardar cambios", key="dialog_btn_bv", use_container_width=True)
            else:
                btn_save_bv = st.button("💾 Guardar y Activar Credencial BV", key="dialog_btn_bv", use_container_width=True, type="primary")

            if btn_save_bv:
                bv_u_clean = (bv_u or "").strip()
                bv_p_clean = (bv_p or "").strip()
                if not bv_u_clean or not bv_p_clean:
                    st.error("Debes ingresar un usuario y contraseña.")
                elif supabase:
                    try:
                        sitio_val = f"BV_{st.session_state.get('logged_user', '')}_{bv_u_clean}"
                        res_bv = supabase.table("credenciales_sitios").select("id").eq("sitio", sitio_val).execute()
                        if res_bv.data:
                            supabase.table("credenciales_sitios").update({"user_enc": encriptar(bv_u_clean), "pass_enc": encriptar(bv_p_clean)}).eq("sitio", sitio_val).execute()
                        else:
                            supabase.table("credenciales_sitios").insert({"usuario_app": st.session_state.get('logged_user', ''), "sitio": sitio_val, "user_enc": encriptar(bv_u_clean), "pass_enc": encriptar(bv_p_clean)}).execute()
                        bv_creds_dict[bv_u_clean] = bv_p_clean
                        st.session_state["bv_creds_dict"] = bv_creds_dict
                        st.session_state["bv_user"] = bv_u_clean
                        st.session_state["bv_pw"] = bv_p_clean
                        st.session_state["_pending_sb_bv"] = bv_u_clean
                        st.success(f"Credencial de Bureau Veritas ({bv_u_clean}) guardada y activada.")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error: {e}")

        # --- TAB 3: LENOR ---
        with tab_lenor:
            lenor_opciones = list(lenor_creds_dict.keys())
            lenor_opts_all = lenor_opciones + ["➕ Nueva Credencial..."] if lenor_opciones else ["➕ Nueva Credencial..."]
            lenor_activo = st.session_state.get("lenor_user", "")
            lenor_idx = lenor_opts_all.index(lenor_activo) if lenor_activo in lenor_opts_all else 0
            sel_lenor = st.selectbox("Perfil Lenor", lenor_opts_all, index=lenor_idx, key="dialog_sel_lenor")
            is_new_lenor = (sel_lenor == "➕ Nueva Credencial...")
            def_lenor_u = st.session_state.get("lenor_user", "ingresosnqn@sullair.com.ar")
            def_lenor_p = st.session_state.get("lenor_pw", "Sullair2025")
            lenor_u = st.text_input("Usuario / Correo Lenor", value=def_lenor_u if is_new_lenor else sel_lenor, key=f"dialog_lenor_u_{sel_lenor}")
            lenor_p = st.text_input("Contraseña Lenor", value=def_lenor_p if is_new_lenor else lenor_creds_dict.get(sel_lenor, ""), type="password", key=f"dialog_lenor_p_{sel_lenor}")
            if not is_new_lenor:
                c_ln_use, c_ln_save = st.columns(2)
                if c_ln_use.button("✅ Usar esta credencial", key="dialog_use_lenor", use_container_width=True, type="primary"):
                    st.session_state["lenor_user"] = sel_lenor
                    st.session_state["lenor_pw"] = lenor_creds_dict.get(sel_lenor, lenor_p)
                    st.success(f"Credencial activa de Lenor cambiada a {sel_lenor}.")
                    st.rerun()
                btn_save_lenor = c_ln_save.button("💾 Guardar cambios", key="dialog_btn_lenor", use_container_width=True)
            else:
                btn_save_lenor = st.button("💾 Guardar y Activar Credencial Lenor", key="dialog_btn_lenor", use_container_width=True, type="primary")

            if btn_save_lenor:
                lenor_u_clean = (lenor_u or "").strip()
                lenor_p_clean = (lenor_p or "").strip()
                if not lenor_u_clean or not lenor_p_clean:
                    st.error("Debes ingresar un usuario y contraseña.")
                elif supabase:
                    try:
                        sitio_val = f"LENOR_{st.session_state.get('logged_user', '')}_{lenor_u_clean}"
                        res_lenor = supabase.table("credenciales_sitios").select("id").eq("sitio", sitio_val).execute()
                        if res_lenor.data:
                            supabase.table("credenciales_sitios").update({"user_enc": encriptar(lenor_u_clean), "pass_enc": encriptar(lenor_p_clean)}).eq("sitio", sitio_val).execute()
                        else:
                            supabase.table("credenciales_sitios").insert({"usuario_app": st.session_state.get('logged_user', ''), "sitio": sitio_val, "user_enc": encriptar(lenor_u_clean), "pass_enc": encriptar(lenor_p_clean)}).execute()
                        lenor_creds_dict[lenor_u_clean] = lenor_p_clean
                        st.session_state["lenor_creds_dict"] = lenor_creds_dict
                        st.session_state["lenor_user"] = lenor_u_clean
                        st.session_state["lenor_pw"] = lenor_p_clean
                        st.success("Credencial de Lenor guardada y activada.")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error: {e}")

        # --- TAB 4: SHAREPOINT (M365) ---
        with tab_sp:
            st.info("🔐 **Sesión Corporativa Central:** SharePoint utiliza la autenticación persistente compartida para todo el equipo. No es obligatorio configurar una cuenta individual.")
            sp_opciones = list(sp_creds_dict.keys())
            sp_opts_all = sp_opciones + ["➕ Nueva Credencial..."] if sp_opciones else ["➕ Nueva Credencial..."]
            sp_activo = st.session_state.get("sp_user", "")
            sp_idx = sp_opts_all.index(sp_activo) if sp_activo in sp_opts_all else 0
            sel_sp = st.selectbox("Perfil SharePoint", sp_opts_all, index=sp_idx, key="dialog_sel_sp")
            is_new_sp = (sel_sp == "➕ Nueva Credencial...")
            sp_u = st.text_input("Correo M365", value="" if is_new_sp else sel_sp, key=f"dialog_sp_u_{sel_sp}", disabled=not is_new_sp)
            sp_p = st.text_input("Contraseña M365", value="" if is_new_sp else sp_creds_dict.get(sel_sp, ""), type="password", key=f"dialog_sp_p_{sel_sp}")
            if not is_new_sp:
                c_sp_use, c_sp_save = st.columns(2)
                if c_sp_use.button("✅ Usar esta credencial", key="dialog_use_sp", use_container_width=True, type="primary"):
                    st.session_state["sp_user"] = sel_sp
                    st.session_state["sp_pw"] = sp_creds_dict.get(sel_sp, sp_p)
                    st.success(f"Credencial activa de SharePoint cambiada a {sel_sp}.")
                    st.rerun()
                btn_save_sp = c_sp_save.button("💾 Guardar cambios", key="dialog_btn_sp", use_container_width=True)
            else:
                btn_save_sp = st.button("💾 Guardar Credencial SharePoint", key="dialog_btn_sp", use_container_width=True, type="primary")

            if btn_save_sp:
                sp_u_clean = (sp_u or "").strip()
                sp_p_clean = (sp_p or "").strip()
                if not sp_u_clean or not sp_p_clean:
                    st.error("Debes ingresar tu correo y contraseña corporativa.")
                elif supabase:
                    try:
                        sitio_val = f"SP_{st.session_state.get('logged_user', '')}_{sp_u_clean}"
                        res_sp = supabase.table("credenciales_sitios").select("id").eq("sitio", sitio_val).execute()
                        if res_sp.data:
                            supabase.table("credenciales_sitios").update({"user_enc": encriptar(sp_u_clean), "pass_enc": encriptar(sp_p_clean)}).eq("sitio", sitio_val).execute()
                        else:
                            supabase.table("credenciales_sitios").insert({"usuario_app": st.session_state.get('logged_user', ''), "sitio": sitio_val, "user_enc": encriptar(sp_u_clean), "pass_enc": encriptar(sp_p_clean)}).execute()
                        sp_creds_dict[sp_u_clean] = sp_p_clean
                        st.session_state["sp_creds_dict"] = sp_creds_dict
                        st.session_state["sp_user"] = sp_u_clean
                        st.session_state["sp_pw"] = sp_p_clean
                        st.success("Credencial de SharePoint guardada y activada.")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error: {e}")

    # --- BARRA LATERAL (SIDEBAR) ---
    with st.sidebar:
        st.markdown("### 👤 Perfil de Usuario")
        usuario_actual = st.session_state.get("logged_user", "")
        perfil_actual = obtener_perfil(usuario_actual)
        st.markdown(f"**Usuario:** `{usuario_actual}`")
        st.markdown(f"**Nombre:** {perfil_actual.get('nombre', 'Operador')}")
        rol_badge = "🛡️ ADMIN" if perfil_actual.get("rol") == "ADMIN" else ("📋 INGRESOS" if perfil_actual.get("rol") == "INGRESOS" else "👤 ESTÁNDAR")
        st.markdown(f"**Rol:** {rol_badge}")
        
        st.markdown("---")
        st.markdown("### 🔑 Conexiones de Sitios")
        wl_creds_sb = st.session_state.get("wl_creds_dict", {})
        bv_creds_sb = st.session_state.get("bv_creds_dict", {})
        is_exec_sb = st.session_state.get("ejecutando", False)

        # Selector rápido en Sidebar si hay múltiples credenciales de Worklift
        if len(wl_creds_sb) > 1:
            wl_keys_sb = list(wl_creds_sb.keys())
            if st.session_state.get("_pending_sb_wl") in wl_keys_sb:
                st.session_state["sb_sel_wl"] = st.session_state.pop("_pending_sb_wl")
            wl_act_sb = st.session_state.get("wl_user", wl_keys_sb[0])
            wl_idx_sb = wl_keys_sb.index(wl_act_sb) if wl_act_sb in wl_keys_sb else 0
            wl_elegido = st.selectbox("🟢 Worklift activo", wl_keys_sb, index=wl_idx_sb, key="sb_sel_wl", disabled=is_exec_sb)
            if not is_exec_sb and wl_elegido in wl_creds_sb:
                st.session_state["wl_user"] = wl_elegido
                st.session_state["wl_pw"] = wl_creds_sb[wl_elegido]
        else:
            wl_u = st.session_state.get("wl_user", "")
            st.caption(f"{'🟢' if wl_u else '⚪'} Worklift: `{wl_u or 'No configurado'}`")

        # Selector rápido en Sidebar si hay múltiples credenciales de Bureau Veritas
        if len(bv_creds_sb) > 1:
            bv_keys_sb = list(bv_creds_sb.keys())
            if st.session_state.get("_pending_sb_bv") in bv_keys_sb:
                st.session_state["sb_sel_bv"] = st.session_state.pop("_pending_sb_bv")
            bv_act_sb = st.session_state.get("bv_user", bv_keys_sb[0])
            bv_idx_sb = bv_keys_sb.index(bv_act_sb) if bv_act_sb in bv_keys_sb else 0
            bv_elegido = st.selectbox("🟢 Bureau Veritas activo", bv_keys_sb, index=bv_idx_sb, key="sb_sel_bv", disabled=is_exec_sb)
            if not is_exec_sb and bv_elegido in bv_creds_sb:
                st.session_state["bv_user"] = bv_elegido
                st.session_state["bv_pw"] = bv_creds_sb[bv_elegido]
        else:
            bv_u = st.session_state.get("bv_user", "")
            st.caption(f"{'🟢' if bv_u else '⚪'} Bureau Veritas: `{bv_u or 'No configurado'}`")

        lenor_u = st.session_state.get("lenor_user", "")
        sp_u = st.session_state.get("sp_user", "")
        st.caption(f"{'🟢' if lenor_u else '⚪'} Lenor: `{lenor_u or 'ingresosnqn@sullair.com.ar'}`")
        st.caption(f"{'🟢' if sp_u or os.path.exists(STORAGE_STATE_PATH) else '⚪'} SharePoint: `{sp_u or ('Sesión Corporativa Persistente' if os.path.exists(STORAGE_STATE_PATH) else 'No configurado')}`")
        
        if st.button("🔐 Configurar Credenciales", use_container_width=True, disabled=st.session_state.get("ejecutando", False)):
            gestionar_credenciales_dialog()
            
        st.markdown("---")
        st.markdown("### 🛠️ Opciones")
        st.button("Cerrar Sesión", on_click=lambda: st.session_state.clear(), use_container_width=True)
        if st.button("Acerca del Proyecto", use_container_width=True):
            mostrar_about()
    
    if "log_history" not in st.session_state: st.session_state.log_history = []
    if "debug_log" not in st.session_state: st.session_state.debug_log = []
    if "proceso_completo" not in st.session_state: st.session_state.proceso_completo = False
    if "html_excel" not in st.session_state: st.session_state.html_excel = ""
    if "df_excel" not in st.session_state: st.session_state.df_excel = None
    if "hay_archivos" not in st.session_state: st.session_state.hay_archivos = False
    if "res_lista" not in st.session_state: st.session_state.res_lista = []
    if "texto_area" not in st.session_state: st.session_state.texto_area = ""
    if "ultimo_archivo_procesado" not in st.session_state: st.session_state.ultimo_archivo_procesado = None
    if "ejecutando" not in st.session_state: st.session_state.ejecutando = False
    is_exec = st.session_state.ejecutando

    # --- BANNER DE ALERTA CRÍTICA KILL SWITCH SHAREPOINT ---
    render_kill_switch_banner(security_guard, st.session_state.get("logged_user", ""))
    
    st.markdown('<div class="logo-container">', unsafe_allow_html=True)
    c_l1, c_l2, c_l3 = st.columns([1.4, 1.2, 1.4])
    with c_l2:
        try:
            _wlh3_logo = "img/sullapps_logo_full.png" if os.path.exists("img/sullapps_logo_full.png") else "img/WL Hopper Logo - nspc.png"
            st.image(_wlh3_logo, use_container_width=True)
        except Exception:
            pass
    st.markdown("<p style='text-align: center; color: #4B5563; font-size: 0.92rem; font-weight: 600; margin-top:-6px; margin-bottom: 18px;'>Automatización de Descarga de Certificados y Legajos</p>", unsafe_allow_html=True)
    st.markdown('</div>', unsafe_allow_html=True)
    
    col_left, col_right = st.columns([1, 1.2], gap="large")
    
    with col_left:
        with st.container(border=True):
            c1, c2 = st.columns(2)
            bajar_cert = c1.checkbox("Descargar Certificados", value=True, disabled=is_exec)
            bajar_inf = c2.checkbox("Descargar Informes", value=False, disabled=is_exec)
            buscar_lenor = True  # Lenor se consulta automáticamente al igual que Worklift y Bureau Veritas
            
            # Control de Acceso por Perfil: Descarga de Documentación Completa
            usuario_logeado = st.session_state.get("logged_user", "")
            if tiene_permiso_documentacion_completa(usuario_logeado):
                buscar_sp = st.checkbox("Descargar Documentación Completa (Título, Cédula, Seguros)", value=True, disabled=is_exec, help="Accede a BACK OFFICE Sullair Arg para compilar título, cédula, seguros y actas provisorias.")
            else:
                buscar_sp = False
                st.caption("🔒 *Descarga de Título, Cédula y Seguros reservada para área de Ingresos y Administradores.*")
                
            es_semestral = st.checkbox("Vencimiento Semestral (180 días)", help="Calcula una alerta extra a los 6 meses.", disabled=is_exec)
            modo_pruebas = False
            if tiene_permiso_dashboard(usuario_logeado):
                modo_pruebas = st.checkbox("🧪 Modo Pruebas (No inyecta métricas)", value=True, disabled=is_exec)
                
        with st.expander("⚙️ Configuración de Salida", expanded=not is_exec):
            nombre_excel = st.text_input("Nombre del Excel", value="Reporte_Hopper", disabled=is_exec)
            nombre_zip = st.text_input("Nombre del Archivo ZIP", value="Certificados", disabled=is_exec)
            prefijo_cert = "" # Forzamos vacío para no pisar el nombre original de los PDFs
    
        st.markdown("##### Listado de Internos")
        archivo_subido = st.file_uploader("Subí tu Excel, TXT, CSV, PDF o Foto", type=['txt', 'csv', 'xlsx', 'png', 'jpg', 'jpeg', 'pdf'], help="También podés arrastrar el archivo.", disabled=is_exec)
        
        # --- LÓGICA DE COMPONENTE PORTAPAPELES (LIBRERÍA EXTERNA) ---
        if not is_exec:
            try:
                from streamlit_paste_button import paste_image_button
                paste_result = paste_image_button(
                    label="📋 Pegar Imagen del Portapapeles",
                    background_color="#008657",
                    hover_background_color="#006644",
                    key=f"paste_btn_{st.session_state.get('paste_key', 0)}"
                )
                if paste_result and paste_result.image_data is not None:
                    if not archivo_subido:
                        import io
                        buf = io.BytesIO()
                        paste_result.image_data.save(buf, format="PNG")
                        buf.seek(0)
                        buf.name = "pasted_image.png"
                        buf.type = "image/png"
                        buf.size = len(buf.getvalue())
                        archivo_subido = buf
                        st.success("✅ Imagen pegada cargada correctamente.")
            except ImportError:
                pass

        if archivo_subido and archivo_subido.name.lower().endswith(('.png', '.jpg', '.jpeg', '.pdf')):
            st.info("⚠️ **Función Experimental:** La extracción de texto desde imagen (OCR) puede requerir revisión manual.")
            
        # LÓGICA DE EXTRACCIÓN AUTOMÁTICA
        if archivo_subido is not None:
            archivo_id = archivo_subido.name + str(archivo_subido.size)
            if st.session_state.ultimo_archivo_procesado != archivo_id:
                with sullapps_spinner("scraping"):
                    texto_extraido = ""
                    if archivo_subido.name.lower().endswith(('.png', '.jpg', '.jpeg')):
                        try:
                            # Cargar internos viejos para guiado de corrección
                            base_viejos = set()
                            ruta_viejos = "internos_viejos.txt"
                            if os.path.exists(ruta_viejos):
                                try:
                                    with open(ruta_viejos, "r", encoding="utf-8") as f:
                                        base_viejos = {line.strip().upper() for line in f if line.strip()}
                                except Exception as e:
                                    print(f"Error al leer internos_viejos.txt: {e}")

                            image = Image.open(archivo_subido).convert('L')
                            w, h = image.size
                            image = image.resize((w*2, h*2), Image.Resampling.LANCZOS)
                            enhancer = ImageEnhance.Contrast(image)
                            image = enhancer.enhance(2.0)
                            
                            texto_imagen = pytesseract.image_to_string(image, config='--psm 11')
                            palabras = texto_imagen.upper().split()
                            texto_corregido = []
                            for p in palabras:
                                for char in ['£', '€', 'È', 'É']: p = p.replace(char, 'E')
                                p = re.sub(r'[^A-Z0-9]', '', p)
                                if not p: continue
                                
                                # Si empieza con 3 y parece un interno nuevo, corregir a E
                                if p.startswith('3') and len(p) == 7:
                                    p = 'E' + p[1:]
                                # Si empieza con 4, ^, o @ y parece interno nuevo, corregir a A
                                elif p.startswith('3') and p[1:] in base_viejos:
                                    pass
                                elif p[0] in ['4', '^', '@'] and len(p) == 7:
                                    p = 'A' + p[1:]
                                    
                                if p.startswith('E') or p.startswith('A'):
                                    p_resto = p[1:].replace('O', '0').replace('I', '1').replace('L', '1').replace('S', '5').replace('Z', '2').replace('G', '6')
                                    texto_corregido.append(p[0] + p_resto)
                                else:
                                    # Para internos viejos:
                                    # Intentamos corrección puramente numérica
                                    p_corr_num = p.replace('O', '0').replace('I', '1').replace('L', '1').replace('S', '5').replace('Z', '2').replace('G', '6')
                                    if p_corr_num in base_viejos:
                                        texto_corregido.append(p_corr_num)
                                    # Si tiene letra final (B, C, D)
                                    elif len(p) > 1 and p[-1] in ['B', 'C', 'D']:
                                        p_cuerpo = p[:-1].replace('O', '0').replace('I', '1').replace('L', '1').replace('S', '5').replace('Z', '2').replace('G', '6')
                                        p_corr_letra = p_cuerpo + p[-1]
                                        if p_corr_letra in base_viejos:
                                            texto_corregido.append(p_corr_letra)
                                        else:
                                            texto_corregido.append(p_corr_num)
                                    else:
                                        texto_corregido.append(p_corr_num)
                                        
                            texto_extraido = " ".join(texto_corregido)
                        except Exception as e:
                            st.error(f"Error OCR: {e}")
                    else:
                        texto_extraido = extraer_texto_de_archivo(archivo_subido)
                    
                    lista_nuevos = extraer_internos(texto_extraido)
                    if lista_nuevos:
                        nuevo_texto = " ".join(lista_nuevos)
                        if st.session_state.texto_area:
                            st.session_state.texto_area += " " + nuevo_texto
                        else:
                            st.session_state.texto_area = nuevo_texto
                        st.success(f"✅ Se agregaron {len(lista_nuevos)} internos extraídos del archivo.")
                    else:
                        st.warning("No se detectaron internos válidos en el archivo.")
                
                st.session_state.ultimo_archivo_procesado = archivo_id
                st.rerun()
            
        texto_internos = st.text_area("Revisá o pegá los internos acá:", height=115, placeholder="E040230, 3797...", key="texto_area", disabled=is_exec)
        btn_run = st.button("🚀 COMENZAR PROCESO", use_container_width=True, disabled=is_exec)
        btn_stop = False
        if is_exec:
            btn_stop = st.button("🛑 INTERRUMPIR PROCESO", type="secondary", use_container_width=True, key="btn_stop_proceso")
            if btn_stop:
                st.session_state.ejecutando = False
                st.session_state.log_history.append("🛑 Proceso interrumpido manualmente por el usuario.")
                st.rerun()

    
    with col_right:
        terminal_placeholder = st.empty()
        def render_terminal():
            html = f'<div class="terminal-box">'
            html += f'<div style="font-family: \'JetBrains Mono\', \'Consolas\', monospace; font-weight: bold; font-size: 0.9rem; color: #10B981; margin-bottom: 10px; border-bottom: 1px dashed #374151; padding-bottom: 6px;">&gt;<span class="blink-cursor">_</span> REGISTRO DE ACTIVIDAD</div>'
            for entry in st.session_state.log_history:
                # Colores basados en íconos
                color = "#E5E7EB"
                if "✅" in entry or "VIGENTE" in entry: color = "#50fa7b"
                elif "❌" in entry or "ERROR" in entry or "VENCIDO" in entry: color = "#ff5555"
                elif "⚠️" in entry or "⏳" in entry or "PRÓXIMO" in entry: color = "#f1fa8c"
                elif "🤖" in entry: color = "#8be9fd"
                html += f'<div class="log-entry" style="color: {color};">{entry}</div>'
            html += '</div>'
            terminal_placeholder.markdown(html, unsafe_allow_html=True)
        render_terminal()
    
    if btn_run:
        wl_usr = st.session_state.get("wl_user", "")
        wl_pass = st.session_state.get("wl_pw", "")
        bv_usr = st.session_state.get("bv_user", "")
        bv_pw = st.session_state.get("bv_pw", "")
        
        tiene_servicio = bool((wl_usr and wl_pass) or (bv_usr and bv_pw) or buscar_lenor or buscar_sp)
        if not tiene_servicio:
            st.error("Debes tener configurada al menos una credencial (Worklift o Bureau Veritas) o activar la búsqueda en Lenor / SharePoint.")
        else:
            # Almacenamos parámetros y disparamos ejecución diferida
            st.session_state.bajar_cert_val = bajar_cert
            st.session_state.bajar_inf_val = bajar_inf
            st.session_state.buscar_lenor_val = buscar_lenor
            st.session_state.buscar_sp_val = buscar_sp
            st.session_state.es_semestral_val = es_semestral
            st.session_state.modo_pruebas_val = modo_pruebas
            st.session_state.nombre_excel_val = nombre_excel
            st.session_state.nombre_zip_val = nombre_zip
            st.session_state.texto_internos_val = texto_internos
            st.session_state.ejecutando = True
            st.rerun()

    # --- FLUJO DE EJECUCIÓN DIFERIDO (BLOQUEO DE CONTROLES) ---
    if st.session_state.ejecutando:
        # Cargar parámetros almacenados
        bajar_cert = st.session_state.get("bajar_cert_val", True)
        bajar_inf = st.session_state.get("bajar_inf_val", False)
        buscar_lenor = st.session_state.get("buscar_lenor_val", True)
        buscar_sp = st.session_state.get("buscar_sp_val", False)
        es_semestral = st.session_state.get("es_semestral_val", False)
        modo_pruebas = st.session_state.get("modo_pruebas_val", False)
        nombre_excel = st.session_state.get("nombre_excel_val", "Reporte_Hopper")
        nombre_zip = st.session_state.get("nombre_zip_val", "Certificados")
        texto_internos = st.session_state.get("texto_internos_val", "")
        prefijo_cert = "" # Forzamos vacío para no pisar el nombre original de los PDFs
        
        wl_usr = st.session_state.get("wl_user", "")
        wl_pass = st.session_state.get("wl_pw", "")
        bv_usr = st.session_state.get("bv_user", "")
        bv_pw = st.session_state.get("bv_pw", "")
        lenor_usr = st.session_state.get("lenor_user", "ingresosnqn@sullair.com.ar")
        lenor_pw = st.session_state.get("lenor_pw", "Sullair2025")
        
        try:
            ruta_temp = "descargas_temp"
            if os.path.exists(ruta_temp): shutil.rmtree(ruta_temp)
            asegurar_carpeta(ruta_temp)
    
            st.session_state.proceso_completo = False
            
            # Formato de log inicial (limpio para usuarios) + log técnico completo (solo admin)
            si_no = lambda b: "Sí" if b else "No"
            st.session_state.log_history = [
                "--- PARÁMETROS ---",
                f"Descargar certificados: {si_no(bajar_cert)}",
                f"Descargar informes de inspección: {si_no(bajar_inf)}",
                "Proveedores de certificación: Worklift + Bureau Veritas + Lenor (automático)",
                f"Documentación completa (SharePoint): {si_no(buscar_sp)}",
                f"Modo vencimiento semestral: {si_no(es_semestral)}",
                "------------------",
            ]
            debug_log = []
            def log_dbg(msg: str):
                ts = datetime.now().strftime("%H:%M:%S")
                debug_log.append(f"[{ts}] {msg}")

            parametros_corrida = {
                "bajar_cert": bajar_cert,
                "bajar_inf": bajar_inf,
                "buscar_lenor": buscar_lenor,
                "buscar_sp": buscar_sp,
                "es_semestral": es_semestral,
                "modo_pruebas": modo_pruebas,
            }
            log_dbg(f"=== INICIO CORRIDA WL HOPPER | usuario={st.session_state.get('logged_user', 'desconocido')} ===")
            log_dbg(f"Parámetros: {json.dumps(parametros_corrida, ensure_ascii=False)}")
            log_guardado = False
            res_lista = []
            render_terminal()
            
            # --- AUTO SCROLL A LA TERMINAL ---
            st.components.v1.html("""<script>window.parent.document.querySelector('.terminal-box').scrollIntoView({behavior: 'smooth'});</script>""", height=0)
            
            # Solo se extrae del cuadro de texto final (ya combinado)
            lista = extraer_internos(texto_internos)
            log_dbg(f"Internos detectados ({len(lista)}): {', '.join(lista) if lista else 'ninguno'}")
            
            if not lista:
                st.session_state.log_history.append("❌ No se encontraron internos para procesar en el cuadro de texto.")
                render_terminal()
                st.session_state.debug_log = debug_log
                guardar_log_auditoria(st.session_state.get("logged_user", "desconocido"), lista, parametros_corrida, [], debug_log, hubo_error=False)
                log_guardado = True
            else:
                with sullapps_spinner("scraping"):
                    pass
                # --- LANZAMIENTO DEL MOTOR CHROMIUM COMPARTIDO ---
                pw_shared = None
                browser_shared = None
                try:
                    pw_shared = sync_playwright().start()
                    browser_shared = lanzar_navegador_compartido(pw_shared, headless=True)
                    log_dbg("Motor Chromium compartido iniciado correctamente.")
                except Exception as e_pw:
                    st.session_state.log_history.append(f"❌ Error lanzando motor Chromium: {e_pw}")
                    log_dbg(f"ERROR lanzando Chromium: {e_pw}")
                    render_terminal()

                def conectar_con_reintentos(nombre_srv: str, crear_fn, iniciar_fn, max_intentos: int = 3, pausa_seg: float = 2.0):
                    """Intenta conectar con un servidor hasta max_intentos veces informando intento X/3."""
                    st.session_state.log_history.append(f"⏳ Conectando con {nombre_srv} (intento 1/{max_intentos})...")
                    render_terminal()
                    ultimo_err = ""
                    for intento in range(1, max_intentos + 1):
                        if intento > 1:
                            st.session_state.log_history[-1] = f"⏳ Reintentando conexión con {nombre_srv} (intento {intento}/{max_intentos})..."
                            render_terminal()
                        log_dbg(f"[{nombre_srv}] Intento de conexión {intento}/{max_intentos}...")
                        inst = None
                        ok_srv = False
                        try:
                            inst = crear_fn()
                            ok_srv, err_srv = iniciar_fn(inst)
                            if ok_srv:
                                st.session_state.log_history[-1] = f"🔐 Conexión exitosa con {nombre_srv}."
                                log_dbg(f"[{nombre_srv}] Conexión exitosa en intento {intento}/{max_intentos}: {err_srv}")
                                render_terminal()
                                return inst, True, ""
                            ultimo_err = str(err_srv or "Error desconocido")
                            log_dbg(f"[{nombre_srv}] Falló intento {intento}/{max_intentos}: {ultimo_err}")
                        except Exception as e_srv:
                            ultimo_err = str(e_srv)
                            log_dbg(f"[{nombre_srv}] Excepción en intento {intento}/{max_intentos}: {ultimo_err}")
                        finally:
                            if inst is not None and not ok_srv:
                                try:
                                    inst.cerrar()
                                except Exception:
                                    pass
                        if intento < max_intentos:
                            st.session_state.log_history[-1] = f"⚠️ {nombre_srv} no respondió (intento {intento}/{max_intentos}). Reintentando..."
                            render_terminal()
                            time.sleep(pausa_seg)
                    st.session_state.log_history[-1] = f"⚠️ {nombre_srv} no disponible tras {max_intentos} intentos: {ultimo_err}"
                    log_dbg(f"[{nombre_srv}] Agotados los {max_intentos} intentos. Último error: {ultimo_err}")
                    render_terminal()
                    return None, False, ultimo_err

                # --- 1. CONEXIÓN A WORKLIFT (HASTA 3 INTENTOS) ---
                bot = None
                exito_wl_login = False
                error_wl = ""
                if wl_usr and wl_pass and browser_shared:
                    log_dbg(f"[Worklift] Credencial seleccionada: '{wl_usr}'")
                    bot, exito_wl_login, error_wl = conectar_con_reintentos(
                        "Worklift",
                        lambda: WLHopperBot(headless=True),
                        lambda b: b.iniciar(wl_usr, wl_pass, pw_instance=pw_shared, browser_instance=browser_shared),
                    )
                else:
                    log_dbg("[Worklift] Omitido (sin credenciales configuradas).")

                # --- 2. CONEXIÓN A BUREAU VERITAS (HASTA 3 INTENTOS) ---
                bv_bot = None
                exito_bv_login = False
                error_bv_login = ""
                if bv_usr and bv_pw and browser_shared:
                    bv_bot, exito_bv_login, error_bv_login = conectar_con_reintentos(
                        "Bureau Veritas",
                        lambda: BureauVeritasBot(headless=True),
                        lambda b: b.iniciar(bv_usr, bv_pw, pw_instance=pw_shared, browser_instance=browser_shared),
                    )
                else:
                    log_dbg("[Bureau Veritas] Omitido (sin credenciales configuradas).")

                # --- 3. CONEXIÓN A LENOR (HASTA 3 INTENTOS) ---
                lenor_bot = None
                exito_lenor_login = False
                error_lenor_login = ""
                if buscar_lenor and browser_shared:
                    lenor_bot, exito_lenor_login, error_lenor_login = conectar_con_reintentos(
                        "Lenor",
                        lambda: LenorBot(headless=True),
                        lambda b: b.iniciar(usuario=lenor_usr, clave=lenor_pw, pw_instance=pw_shared, browser_instance=browser_shared),
                    )
                else:
                    log_dbg("[Lenor] Omitido por parámetros.")

                # --- 4. CONEXIÓN A SHAREPOINT (HASTA 3 INTENTOS) ---
                sp_bot = None
                if (buscar_sp or (buscar_lenor and exito_lenor_login)) and browser_shared:
                    is_locked, motivo_bloqueo = security_guard.is_locked()
                    if is_locked:
                        st.session_state.log_history.append(f"⛔ SharePoint bloqueado por seguridad: {motivo_bloqueo}")
                        log_dbg(f"[SharePoint] Bloqueado por Kill Switch: {motivo_bloqueo}")
                        render_terminal()
                    else:
                        sp_bot, exito_sp, error_sp = conectar_con_reintentos(
                            "SharePoint",
                            lambda: SharePointHopperBot(security_guard=security_guard, auth_manager=auth_manager, headless=True),
                            lambda b: b.iniciar(app_user=st.session_state.get('logged_user', 'fcendra'), pw_instance=pw_shared, browser_instance=browser_shared),
                        )

                # --- 5. VALIDACIÓN DE SERVICIOS DISPONIBLES ---
                proveedores_fallidos = []
                if not exito_wl_login:
                    motivo_wl = "error de acceso/credenciales" if (wl_usr and wl_pass) else "sin credenciales configuradas"
                    proveedores_fallidos.append(f"Worklift ({motivo_wl})")
                if not exito_bv_login:
                    motivo_bv = "error de acceso/credenciales" if (bv_usr and bv_pw) else "sin credenciales configuradas"
                    proveedores_fallidos.append(f"Bureau Veritas ({motivo_bv})")
                if not exito_lenor_login:
                    proveedores_fallidos.append("Lenor (error de acceso)")
                if buscar_sp and not sp_bot:
                    proveedores_fallidos.append("SharePoint (no disponible)")
                aviso_proveedores = (
                    f"⚠️ No se consultó: {', '.join(proveedores_fallidos)}. Verificar manualmente."
                    if proveedores_fallidos else ""
                )

                if not exito_wl_login and not exito_bv_login and not exito_lenor_login and not sp_bot:
                    st.session_state.log_history.append("❌ ERROR: Ninguno de los servicios (Worklift, Bureau Veritas, Lenor, SharePoint) está disponible.")
                    log_dbg("ERROR CRÍTICO: Ningún servicio disponible.")
                    render_terminal()
                    st.error("No se pudo iniciar sesión en ningún sistema. Verificá las credenciales o el estado de los sitios.")
                    st.session_state.debug_log = debug_log
                    guardar_log_auditoria(st.session_state.get("logged_user", "desconocido"), lista, parametros_corrida, [], debug_log, hubo_error=True)
                    log_guardado = True
                else:
                    res_lista = []
                    def get_dt(d_str):
                        if not d_str or d_str == "-": return datetime.min
                        try: return datetime.strptime(d_str, "%d/%m/%Y")
                        except: return datetime.min

                    for int_id in lista:
                        st.session_state.log_history.append(f"<br>--- Procesando {int_id} ---")
                        log_dbg(f"---------- PROCESANDO INTERNO: {int_id} ----------")
                        render_terminal()
                        archivos_sp_equipo = set()

                        if exito_wl_login and bot:
                            with sullapps_spinner("scraping"):
                                res = bot.procesar_interno(int_id, ruta_temp, bajar_cert, bajar_inf, es_semestral=es_semestral, prefijo_cert=prefijo_cert)
                            res['id'] = int_id
                            res['proveedor'] = "Worklift" if res.get('status') not in ["No se pudo encontrar", "Error"] else "-"
                            res['marca'] = ""
                            res['modelo'] = ""
                            log_dbg(f"[Worklift] status={res.get('status')} | insp={res.get('insp')} | venc={res.get('venc_real', res.get('venc'))} | files={[os.path.basename(p) for p in res.get('archivos_descargados', [])]}")
                            for wl_step in res.get("log", []):
                                log_dbg(f"  [WL] {wl_step}")

                            # Extraer marca y modelo del certificado de Worklift si se descargó
                            for f_path in res.get("archivos_descargados", []):
                                if "Certificado" in f_path:
                                    d_mm = extraer_marca_modelo_de_certificado(f_path)
                                    if d_mm.get("marca"): res["marca"] = d_mm["marca"]
                                    if d_mm.get("modelo"): res["modelo"] = d_mm["modelo"]
                        else:
                            res = {
                                "id": int_id,
                                "status": "No consultado (WL no disp.)" if error_wl else "No consultado",
                                "insp": "-",
                                "venc": "-",
                                "venc_real": "-",
                                "cert": "NO",
                                "inf": "NO",
                                "obs_final": f"Worklift no disponible: {error_wl}" if error_wl else "Worklift no configurado",
                                "accion_final": "-",
                                "color": "ROJO",
                                "proveedor": "-",
                                "marca": "",
                                "modelo": "",
                                "archivos_descargados": [],
                                "log": []
                            }
                            log_dbg(f"[Worklift] Omitido para {int_id}: {res['obs_final']}")
                        
                        # --- AUDITORÍA: BUREAU VERITAS ---
                        if bv_bot and exito_bv_login:
                            with sullapps_spinner("scraping"):
                                bv_res = bv_bot.procesar_interno(int_id, ruta_temp, bajar_cert=bajar_cert, bajar_inf=bajar_inf, prefijo_cert=prefijo_cert)
                            log_dbg(f"[Bureau Veritas] status={bv_res.get('status')} | insp={bv_res.get('insp')} | venc={bv_res.get('venc')} | files={[os.path.basename(p) for p in bv_res.get('archivos_descargados', [])]}")
                            for bv_step in bv_res.get("log", []):
                                log_dbg(f"  [BV] {bv_step}")
                            
                            if bv_res.get('descargado') or bv_res.get('status') == 'VIGENTE (BV)' or bv_res.get('status') == 'Encontrado en BV':
                                if not exito_wl_login or res.get('status') in ["No se pudo encontrar", "Error", "No consultado (WL no disp.)", "No consultado"]:
                                    res['proveedor'] = "Bureau Veritas"
                                    res['status'] = bv_res.get('status', 'Encontrado en BV')
                                    res['insp'] = bv_res.get('insp', '-')
                                    res['venc'] = bv_res.get('venc', '-')
                                    res['venc_real'] = bv_res.get('venc', '-')
                                    res['cert'] = bv_res.get('cert', 'NO')
                                    res['inf'] = bv_res.get('informe', 'NO')
                                    res['obs_final'] = bv_res.get('observaciones', '-')
                                    res['accion_final'] = "-"
                                    res['color'] = "VERDE" if bv_res.get('descargado') else "AMARILLO"
                                    res['log'] = []
                                    if "archivos_descargados" not in res: res["archivos_descargados"] = []
                                    res["archivos_descargados"].extend(bv_res.get("archivos_descargados", []))
                                    for f_path in bv_res.get("archivos_descargados", []):
                                        if "Certificado" in f_path:
                                            d_mm = extraer_marca_modelo_de_certificado(f_path)
                                            if d_mm.get("marca"): res["marca"] = d_mm["marca"]
                                            if d_mm.get("modelo"): res["modelo"] = d_mm["modelo"]
                                    log_dbg(f"[Decisión BV vs WL] Gana Bureau Veritas (sin registro válido en WL).")
                                else:
                                    wl_v_dt = get_dt(res.get('venc_real') if 'venc_real' in res else res.get('venc'))
                                    bv_v_dt = get_dt(bv_res.get('venc'))
                                    wl_i_dt = get_dt(res.get('insp'))
                                    bv_i_dt = get_dt(bv_res.get('insp'))
                                    
                                    hoy = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
                                    bv_tiene_cert_vigente = (bv_v_dt >= hoy)
                                    wl_tiene_cert_vigente = (wl_v_dt >= hoy)
                                    
                                    gana_bv_cert = False
                                    gana_bv_inf = False
                                    
                                    if bv_tiene_cert_vigente and (bv_v_dt > wl_v_dt):
                                        gana_bv_cert = True
                                    elif not wl_tiene_cert_vigente and (bv_v_dt > wl_v_dt):
                                        gana_bv_cert = True
                                        
                                    if gana_bv_cert:
                                        gana_bv_inf = True
                                    elif bv_i_dt > wl_i_dt:
                                        gana_bv_inf = True
                                            
                                    if gana_bv_cert or gana_bv_inf:
                                        log_dbg(f"[Decisión BV vs WL] Gana BV (cert={gana_bv_cert}, inf={gana_bv_inf}) | BV venc={bv_res.get('venc')} vs WL venc={res.get('venc_real', res.get('venc'))}")
                                        res['proveedor'] = "Bureau Veritas"
                                        res['cert'] = bv_res.get('cert', 'NO') if gana_bv_cert else res.get('cert', 'NO')
                                        res['inf'] = bv_res.get('informe', 'NO') if gana_bv_inf else res.get('inf', 'NO')
                                        
                                        if gana_bv_inf:
                                            res['insp'] = bv_res.get('insp', res.get('insp'))
                                            
                                        res['venc_real'] = bv_res.get('venc') if gana_bv_cert else res.get('venc_real', res.get('venc'))
                                        
                                        if es_semestral:
                                            i_dt = get_dt(res['insp'])
                                            if i_dt != datetime.min:
                                                res['venc'] = (i_dt + timedelta(days=180)).strftime("%d/%m/%Y")
                                            else:
                                                res['venc'] = "-"
                                        else:
                                            if gana_bv_cert:
                                                res['venc'] = bv_res.get('venc', res.get('venc'))
                                        
                                        # Recalcular días restantes para status
                                        dias_restantes = (get_dt(res['venc']) - hoy).days if res['venc'] != "-" else -1
                                        if dias_restantes > 30:
                                            res['status'] = "VIGENTE"
                                            res['color'] = "VERDE"
                                            res['obs_final'] = f"{dias_restantes} días de vigencia."
                                            res['accion_final'] = "-"
                                        elif 0 <= dias_restantes <= 30:
                                            res['status'] = "PRÓXIMO A VENCER"
                                            res['color'] = "AMARILLO"
                                            res['obs_final'] = f"{dias_restantes} días de vigencia."
                                            res['accion_final'] = "Coordinar recertificación"
                                        else:
                                            res['status'] = "VENCIDO"
                                            res['color'] = "ROJO"
                                            if es_semestral:
                                                res['obs_final'] = f"Último certificado vencido en {res['venc']}." if res['venc'] != "-" else "Último certificado vencido."
                                            else:
                                                res['obs_final'] = "Último certificado vencido."
                                            obs_bv = bv_res.get('observaciones', '')
                                            if obs_bv and gana_bv_inf: res['obs_final'] += f"\nObservaciones BV: {obs_bv}"
                                            res['accion_final'] = "Coordinar recertificación urgente"

                                        if gana_bv_cert or gana_bv_inf:
                                            res['log'] = []
                                        # Extraer marca y modelo del certificado BV
                                        for f_path in bv_res.get("archivos_descargados", []):
                                            if "Certificado" in f_path:
                                                d_mm = extraer_marca_modelo_de_certificado(f_path)
                                                if d_mm.get("marca"): res["marca"] = d_mm["marca"]
                                                if d_mm.get("modelo"): res["modelo"] = d_mm["modelo"]
                                            
                                        # Eliminar archivos perdedores de WL y reconstruir lista sin huérfanos
                                        archivos_conservados = []
                                        for f_path in res.get("archivos_descargados", []):
                                            es_wl_cert = "Certificado" in f_path
                                            es_wl_inf = "Informe" in f_path
                                            if (es_wl_cert and gana_bv_cert) or (es_wl_inf and gana_bv_inf):
                                                if os.path.exists(f_path):
                                                    try:
                                                        os.remove(f_path)
                                                        log_dbg(f"  [Limpieza] Eliminado archivo perdedor WL: {os.path.basename(f_path)}")
                                                    except Exception:
                                                        pass
                                            else:
                                                archivos_conservados.append(f_path)
                                                    
                                        # Eliminar archivos perdedores de BV y agregar los ganadores a res["archivos_descargados"]
                                        for f_path in bv_res.get("archivos_descargados", []):
                                            es_bv_cert = "Certificado" in f_path
                                            es_bv_inf = "Informe" in f_path
                                            if (es_bv_cert and not gana_bv_cert) or (es_bv_inf and not gana_bv_inf):
                                                if os.path.exists(f_path):
                                                    try:
                                                        os.remove(f_path)
                                                        log_dbg(f"  [Limpieza] Eliminado archivo perdedor BV: {os.path.basename(f_path)}")
                                                    except Exception:
                                                        pass
                                            else:
                                                if f_path not in archivos_conservados:
                                                    archivos_conservados.append(f_path)
                                        res["archivos_descargados"] = archivos_conservados
                                    else:
                                        # Ganó WL. Borramos los que bajó BV
                                        log_dbg(f"[Decisión BV vs WL] Gana Worklift. Eliminando archivos de BV.")
                                        for f_path in bv_res.get("archivos_descargados", []):
                                            if os.path.exists(f_path):
                                                try:
                                                    os.remove(f_path)
                                                    log_dbg(f"  [Limpieza] Eliminado archivo perdedor BV: {os.path.basename(f_path)}")
                                                except Exception:
                                                    pass

                        # --- BÚSQUEDA EN SHAREPOINT (TÍTULO, CÉDULA, CHASIS, MOTOR, SEGUROS) ---
                        chasis_equipo = ""
                        motor_equipo = ""
                        sp_res = {}
                        if sp_bot:
                            with sullapps_spinner("scraping"):
                                sp_res = sp_bot.procesar_interno(int_id, ruta_temp)
                            log_dbg(f"[SharePoint] chasis='{sp_res.get('chasis', '')}' | motor='{sp_res.get('motor', '')}' | files={[os.path.basename(p) for p in sp_res.get('archivos_descargados', [])]}")
                            for sp_step in sp_res.get("log", []):
                                log_dbg(f"  [SP] {sp_step}")
                                
                            chasis_equipo = sp_res.get("chasis", "")
                            motor_equipo = sp_res.get("motor", "")
                            if sp_res.get("marca") and not res.get("marca"):
                                res["marca"] = sp_res["marca"]
                            if sp_res.get("modelo") and not res.get("modelo"):
                                res["modelo"] = sp_res["modelo"]

                            if buscar_sp:
                                if "archivos_descargados" not in res:
                                    res["archivos_descargados"] = []
                                for f_sp in sp_res.get("archivos_descargados", []):
                                    archivos_sp_equipo.add(os.path.abspath(f_sp))
                                    if f_sp not in res["archivos_descargados"]:
                                        res["archivos_descargados"].append(f_sp)
                            else:
                                for f_sp in sp_res.get("archivos_descargados", []):
                                    if os.path.exists(f_sp):
                                        try: os.remove(f_sp)
                                        except: pass

                        # Si el título no aportó chasis/serie, intentar extraerlo del certificado ya descargado de WL o BV
                        if not chasis_equipo:
                            for f_path in res.get("archivos_descargados", []):
                                if "Certificado" in f_path and os.path.exists(f_path):
                                    s_extraida = extraer_serie_de_certificado(f_path)
                                    if s_extraida:
                                        chasis_equipo = s_extraida
                                        log_dbg(f"  [Serie] Número de serie extraído de certificado previo: '{chasis_equipo}'")
                                        break

                        # --- AUDITORÍA: LENOR GROUP (ID EQUIPO + FALLBACK SERIE/MOTOR, SIN FUGA DE ESTADO) ---
                        lenor_res = {}
                        if lenor_bot and exito_lenor_login and buscar_lenor:
                            with sullapps_spinner("scraping"):
                                lenor_res = lenor_bot.buscar_equipo(
                                    interno=int_id,
                                    chasis_o_serie=chasis_equipo,
                                    motor=motor_equipo,
                                    ruta_base=ruta_temp,
                                    bajar_cert=bajar_cert,
                                    bajar_inf=bajar_inf,
                                    prefijo_cert=prefijo_cert
                                )
                            log_dbg(f"[Lenor] status={lenor_res.get('status')} | insp={lenor_res.get('insp')} | venc={lenor_res.get('venc')} | files={[os.path.basename(p) for p in lenor_res.get('archivos_descargados', [])]}")
                            for lenor_step in lenor_res.get("log", []):
                                log_dbg(f"  [Lenor] {lenor_step}")

                            if lenor_res.get("marca") and not res.get("marca"):
                                res["marca"] = lenor_res["marca"]
                            if lenor_res.get("modelo") and not res.get("modelo"):
                                res["modelo"] = lenor_res["modelo"]

                            if lenor_res.get("descargado") or "LENOR" in lenor_res.get("status", "") or lenor_res.get("status") == "Encontrado en Lenor":
                                lenor_v_dt = get_dt(lenor_res.get("venc"))
                                actual_v_dt = get_dt(res.get("venc_real") if "venc_real" in res else res.get("venc"))
                                lenor_i_dt = get_dt(lenor_res.get("insp"))
                                actual_i_dt = get_dt(res.get("insp"))

                                hoy = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
                                gana_lenor_cert = (lenor_v_dt > actual_v_dt)
                                gana_lenor_inf = (lenor_i_dt > actual_i_dt)
                                if gana_lenor_cert:
                                    gana_lenor_inf = True

                                if gana_lenor_cert or gana_lenor_inf:
                                    log_dbg(f"[Decisión Lenor vs Actual] Gana Lenor (cert={gana_lenor_cert}, inf={gana_lenor_inf}) | Lenor venc={lenor_res.get('venc')} vs Actual venc={res.get('venc_real', res.get('venc'))}")
                                    res["proveedor"] = "Lenor"
                                    res["cert"] = lenor_res.get("cert", "NO") if gana_lenor_cert else res.get("cert", "NO")
                                    res["inf"] = lenor_res.get("informe", "NO") if gana_lenor_inf else res.get("inf", "NO")
                                    if gana_lenor_inf:
                                        res["insp"] = lenor_res.get("insp", res.get("insp"))
                                    res["venc_real"] = lenor_res.get("venc") if gana_lenor_cert else res.get("venc_real", res.get("venc"))

                                    if es_semestral:
                                        i_dt = get_dt(res["insp"])
                                        if i_dt != datetime.min:
                                            res["venc"] = (i_dt + timedelta(days=180)).strftime("%d/%m/%Y")
                                        else:
                                            res["venc"] = "-"
                                    else:
                                        if gana_lenor_cert:
                                            res["venc"] = lenor_res.get("venc", res.get("venc"))

                                    dias_restantes = (get_dt(res['venc']) - hoy).days if res['venc'] != "-" else -1
                                    if dias_restantes > 30:
                                        res['status'] = "VIGENTE"
                                        res['color'] = "VERDE"
                                        res['obs_final'] = f"{dias_restantes} días de vigencia."
                                        res['accion_final'] = "-"
                                    elif 0 <= dias_restantes <= 30:
                                        res['status'] = "PRÓXIMO A VENCER"
                                        res['color'] = "AMARILLO"
                                        res['obs_final'] = f"{dias_restantes} días de vigencia."
                                        res['accion_final'] = "Coordinar recertificación"
                                    else:
                                        res['status'] = "VENCIDO"
                                        res['color'] = "ROJO"
                                        if es_semestral:
                                            res['obs_final'] = f"Último certificado vencido en {res['venc']}." if res['venc'] != "-" else "Último certificado vencido."
                                        else:
                                            res['obs_final'] = "Último certificado vencido."
                                        res['accion_final'] = "Coordinar recertificación urgente"

                                    if lenor_res.get("marca"): res["marca"] = lenor_res["marca"]
                                    if lenor_res.get("modelo"): res["modelo"] = lenor_res["modelo"]
                                    res["log"] = []

                                    # Eliminar archivos perdedores de Worklift o BV (lista + barrido de seguridad en disco)
                                    lenor_abs = {os.path.abspath(p) for p in lenor_res.get("archivos_descargados", [])}
                                    archivos_restantes = []
                                    for f_path in res.get("archivos_descargados", []):
                                        f_abs = os.path.abspath(f_path)
                                        es_cert_prev = "Certificado" in os.path.basename(f_path)
                                        es_inf_prev = "Informe" in os.path.basename(f_path)
                                        if f_abs not in archivos_sp_equipo and f_abs not in lenor_abs and ((es_cert_prev and gana_lenor_cert) or (es_inf_prev and gana_lenor_inf)):
                                            if os.path.exists(f_path):
                                                try:
                                                    os.remove(f_path)
                                                    log_dbg(f"  [Limpieza] Eliminado archivo perdedor previo: {os.path.basename(f_path)}")
                                                except Exception:
                                                    pass
                                        else:
                                            archivos_restantes.append(f_path)

                                    # Barrido de seguridad en ruta_temp para este interno (evita cualquier certificado duplicado)
                                    int_token = re.sub(r"[^A-Z0-9]", "", str(int_id).upper())
                                    if os.path.exists(ruta_temp):
                                        for fname in os.listdir(ruta_temp):
                                            fpath_disk = os.path.abspath(os.path.join(ruta_temp, fname))
                                            if fpath_disk in archivos_sp_equipo or fpath_disk in lenor_abs:
                                                continue
                                            fname_norm = re.sub(r"[^A-Z0-9]", "", fname.upper())
                                            es_de_este_interno = fname_norm.startswith(int_token) or f"_{int_token}_" in f"_{fname.upper()}_"
                                            if not es_de_este_interno:
                                                continue
                                            es_cert_d = "Certificado" in fname
                                            es_inf_d = "Informe" in fname
                                            if (es_cert_d and gana_lenor_cert) or (es_inf_d and gana_lenor_inf):
                                                try:
                                                    os.remove(fpath_disk)
                                                    log_dbg(f"  [Limpieza Seguridad] Eliminado certificado/informe duplicado en disco: {fname}")
                                                except Exception:
                                                    pass

                                    for f_ln in lenor_res.get("archivos_descargados", []):
                                        if f_ln not in archivos_restantes:
                                            archivos_restantes.append(f_ln)
                                    res["archivos_descargados"] = archivos_restantes
                                else:
                                    # Ganó WL o BV, descartar PDFs de Lenor
                                    log_dbg(f"[Decisión Lenor vs Actual] Gana {res.get('proveedor', 'previo')}. Eliminando archivos de Lenor.")
                                    for f_path in lenor_res.get("archivos_descargados", []):
                                        if os.path.exists(f_path):
                                            try:
                                                os.remove(f_path)
                                                log_dbg(f"  [Limpieza] Eliminado archivo perdedor Lenor: {os.path.basename(f_path)}")
                                            except Exception:
                                                pass
                                
                        # --- SEMÁFORO FINAL UNIFICADO (DESPUÉS DE VERIFICAR TODOS LOS PROVEEDORES) ---
                        v_dt_final = get_dt(res.get('venc'))
                        hoy_final = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
                        if v_dt_final != datetime.min and res.get('proveedor') in ["Bureau Veritas", "Lenor"]:
                            dias_f = (v_dt_final - hoy_final).days
                            if dias_f > 30:
                                res['status'] = "VIGENTE"
                                res['color'] = "VERDE"
                                res['obs_final'] = f"{dias_f} días de vigencia."
                                res['accion_final'] = "-"
                            elif 0 <= dias_f <= 30:
                                res['status'] = "PRÓXIMO A VENCER"
                                res['color'] = "AMARILLO"
                                res['obs_final'] = f"{dias_f} días de vigencia."
                                res['accion_final'] = "Coordinar recertificación"
                            else:
                                res['status'] = "VENCIDO"
                                res['color'] = "ROJO"
                                res['obs_final'] = f"Último certificado vencido en {res['venc']}."
                                res['accion_final'] = "Coordinar recertificación urgente"

                        # --- IMPRESIÓN DEL LOG LIMPIO PARA EL USUARIO ---
                        if aviso_proveedores:
                            obs_actual = str(res.get('obs_final') or '').strip()
                            if aviso_proveedores not in obs_actual:
                                res['obs_final'] = f"{obs_actual} | {aviso_proveedores}" if obs_actual and obs_actual != "-" else aviso_proveedores

                        if buscar_sp and sp_bot:
                            n_sp_files = len(sp_res.get("archivos_descargados", []))
                            if n_sp_files > 0:
                                st.session_state.log_history.append(f"Documentación SharePoint: {n_sp_files} archivo(s) vinculados")
                            else:
                                st.session_state.log_history.append("Documentación SharePoint: sin archivos adicionales")

                        prov_mostrar = res.get('proveedor') or "-"
                        if res.get('status') in ["No se pudo encontrar", "No consultado", "No consultado (WL no disp.)"]:
                            prov_mostrar = "-"
                        st.session_state.log_history.append(f"Proveedor: {prov_mostrar}")
                        if res.get("marca") or res.get("modelo"):
                            st.session_state.log_history.append(f"Equipo: {res.get('marca', '-')} {res.get('modelo', '-')}".strip())

                        archivos_existentes_eq = [os.path.basename(p) for p in res.get("archivos_descargados", []) if os.path.exists(p)]
                        inf_realmente_descargado = bool(bajar_inf and any("INFORME" in fn.upper() or "_TRF" in fn.upper() or "TRF." in fn.upper() for fn in archivos_existentes_eq))
                        cert_realmente_descargado = bool(bajar_cert and any("CERTIFICADO" in fn.upper() or "_CERT" in fn.upper() or "CR." in fn.upper() for fn in archivos_existentes_eq))
                        res['inf'] = "SI" if inf_realmente_descargado else "NO"
                        res['cert'] = "SI" if cert_realmente_descargado else "NO"

                        desc_inf = " (descargado)" if inf_realmente_descargado else ""
                        st.session_state.log_history.append(f"Última Inspección: {res.get('insp')}{desc_inf}")

                        desc_cert = " (descargado)" if cert_realmente_descargado else ""
                        status_tag = f" ({res.get('status', 'VIGENTE')})"
                        st.session_state.log_history.append(f"Último Certificado: {res.get('venc_real', res.get('venc'))}{desc_cert}{status_tag}")

                        # Cálculo de vigencia
                        v_dt = get_dt(res.get('venc'))
                        hoy = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
                        if v_dt != datetime.min:
                            dias = (v_dt - hoy).days
                            if dias >= 0:
                                dias_str = f"{dias} días de vigencia"
                            else:
                                dias_str = f"vencido hace {-dias} días"
                        else:
                            dias_str = "sin registro"
                        st.session_state.log_history.append(f"Días de vigencia: {dias_str}")

                        accion_val = res.get('accion_final')
                        if accion_val and str(accion_val).strip() not in ["-", "None", "null"]:
                            st.session_state.log_history.append(f"Comentarios: {accion_val}")
                        if aviso_proveedores:
                            st.session_state.log_history.append(aviso_proveedores)
                            
                        # Conservar únicamente advertencias OCR del ganador (nunca sugerencias obsoletas de proveedores perdedores)
                        for log_line in res.get('log', []):
                            if any(log_line.strip().startswith(x) for x in ["⚠️", "🤖"]):
                                st.session_state.log_history.append(f"  {log_line.strip()}")

                        log_dbg(f"[RESUMEN {int_id}] proveedor={prov_mostrar} | status={res.get('status')} | insp={res.get('insp')} | venc={res.get('venc')} | files_finales={[os.path.basename(p) for p in res.get('archivos_descargados', []) if os.path.exists(p)]}")
                        res_lista.append(res)
                        
                        # Inyección de métricas (si no es prueba y no falló por completo)
                        if not modo_pruebas and res.get('status') != "No se pudo encontrar":
                            fue_exito = ("VERDE" in res.get('color', '') or "Descargado" in res.get('cert', ''))
                            registrar_metrica(int_id, "Archivo/Texto", exito=fue_exito)
                            
                        render_terminal()
                        gc.collect()
        
                    if bot:
                        bot.cerrar()
                    if bv_bot:
                        bv_bot.cerrar()
                    if lenor_bot:
                        lenor_bot.cerrar()
                    if sp_bot:
                        sp_bot.cerrar()
                    if 'browser_shared' in locals() and browser_shared:
                        try: browser_shared.close()
                        except Exception: pass
                    if 'pw_shared' in locals() and pw_shared:
                        try: pw_shared.stop()
                        except Exception: pass
                    gc.collect()
                    st.session_state.log_history.append("🔓 Sesiones cerradas correctamente.")
                    st.session_state.log_history.append("🏁 PROCESO FINALIZADO.")
                    st.session_state.res_lista = res_lista
                    st.session_state.proceso_completo = True
                    st.session_state.hay_archivos = len(os.listdir(ruta_temp)) > 0 if os.path.exists(ruta_temp) else False
                    st.session_state.paste_key = st.session_state.get('paste_key', 0) + 1 # Resetear portapapeles
        
                    # Generación de HTML
                    html = f"""<style>table {{ border-collapse: collapse; }} td {{ white-space: nowrap; text-align: center; vertical-align: middle; mso-number-format: "\\@"; padding: 5px 15px; }} th {{ white-space: nowrap; text-align: center; vertical-align: middle; padding: 10px 20px; }}</style>
                    <table id="hopperTable" width="100%" border="1" style="font-family: Calibri;">"""
                    if es_semestral:
                        html += '<tr style="background-color: #008657; color: white; font-weight: bold;"><th>INTERNO</th><th>MARCA</th><th>MODELO</th><th>PROVEEDOR</th><th>ESTADO</th><th>ÚLTIMA INSPECCIÓN</th><th>VENCIMIENTO SEMESTRAL</th><th>VENCIMIENTO REAL</th><th>OBSERVACIONES</th><th>ACCIONES</th></tr>'
                    else:
                        html += '<tr style="background-color: #008657; color: white; font-weight: bold;"><th>INTERNO</th><th>MARCA</th><th>MODELO</th><th>PROVEEDOR</th><th>ESTADO</th><th>ÚLTIMA INSPECCIÓN</th><th>VENCIMIENTO<br>ÚLTIMO CERTIFICADO</th><th>OBSERVACIONES</th><th>ACCIONES</th></tr>'
 
                    excel_data = []
                    for r in res_lista:
                        bg, tx, st_text = "#FFFFFF", "#000000", r['status'].upper()
                        color_code = r.get('color', '').upper()
                        if color_code == "VERDE": bg, tx = "#C6EFCE", "#006100"
                        elif color_code == "AMARILLO": bg, tx = "#FFEB9C", "#9C5700"
                        elif color_code == "ROJO": bg, tx = "#FFC7CE", "#9C0006"
                        else:
                            if "VERDE" in st_text or "VIGENTE" in st_text or "APROBADO" in st_text: bg, tx = "#C6EFCE", "#006100"
                            elif "AMARILLO" in st_text or "PRÓXIMO" in st_text or "GESTIÓN" in st_text or "REINSPECCIONAR" in st_text: bg, tx = "#FFEB9C", "#9C5700"
                            elif "ROJO" in st_text or "VENCIDO" in st_text or "RECHAZADO" in st_text: bg, tx = "#FFC7CE", "#9C0006"
                        
                        m_marca = r.get("marca") or "-"
                        m_modelo = r.get("modelo") or "-"

                        html += f'<tr><td>{r["id"]}</td><td>{m_marca}</td><td>{m_modelo}</td><td>{r.get("proveedor", "-")}</td><td style="background-color: {bg}; color: {tx}; font-weight: bold;">{st_text}</td>'
                        if es_semestral:
                            html += f'<td>{r.get("insp", "N/A")}</td><td>{r.get("venc", "N/A")}</td><td>{r.get("venc_real", "N/A")}</td>'
                        else:
                            html += f'<td>{r.get("insp", "N/A")}</td><td>{r.get("venc", "N/A")}</td>'
                        html += f'<td style="text-align: left; max-width: 250px; white-space: normal;">{r.get("obs_final", "-")}</td>'
                        html += f'<td style="text-align: left; white-space: normal; padding-right: 30px;">{r.get("accion_final", "-")}</td></tr>'
                        
                        if es_semestral:
                            row_dict = {
                                "INTERNO": r["id"],
                                "MARCA": m_marca,
                                "MODELO": m_modelo,
                                "PROVEEDOR": r.get("proveedor", "-"), 
                                "ESTADO": st_text, 
                                "ÚLTIMA INSPECCIÓN": r["insp"], 
                                "VENCIMIENTO SEMESTRAL": r["venc"],
                                "VENCIMIENTO REAL": r.get("venc_real", "-"),
                                "OBSERVACIONES": r.get("obs_final", "-"),
                                "ACCIONES": r.get("accion_final", "-")
                            }
                        else:
                            row_dict = {
                                "INTERNO": r["id"],
                                "MARCA": m_marca,
                                "MODELO": m_modelo,
                                "PROVEEDOR": r.get("proveedor", "-"), 
                                "ESTADO": st_text, 
                                "ÚLTIMA INSPECCIÓN": r["insp"], 
                                "VENCIMIENTO ÚLTIMO CERTIFICADO": r["venc"],
                                "OBSERVACIONES": r.get("obs_final", "-"),
                                "ACCIONES": r.get("accion_final", "-")
                            }
                        excel_data.append(row_dict)
                        
                    html += "</table>"
                    st.session_state.html_excel = html.replace("\n", "")
                    st.session_state.df_excel = pd.DataFrame(excel_data)
                    log_dbg(f"=== FIN CORRIDA OK | equipos={len(res_lista)} | archivos_en_zip={len(os.listdir(ruta_temp)) if os.path.exists(ruta_temp) else 0} ===")
                    st.session_state.debug_log = debug_log
                    if not log_guardado:
                        resumen_compacto = [
                            {"id": r.get("id"), "proveedor": r.get("proveedor"), "status": r.get("status"), "venc": r.get("venc")}
                            for r in res_lista
                        ]
                        guardar_log_auditoria(st.session_state.get("logged_user", "desconocido"), lista, parametros_corrida, resumen_compacto, debug_log, hubo_error=False)
                        log_guardado = True
                    st.rerun()
        except Exception as ex:
            st.session_state.log_history.append(f"❌ ERROR INESPERADO: {ex}")
            if 'debug_log' in locals():
                debug_log.append(f"[{datetime.now().strftime('%H:%M:%S')}] ERROR INESPERADO: {ex}\n{traceback.format_exc()}")
                st.session_state.debug_log = debug_log
                if not locals().get("log_guardado", False):
                    guardar_log_auditoria(
                        st.session_state.get("logged_user", "desconocido"),
                        locals().get("lista", []),
                        locals().get("parametros_corrida", {}),
                        [],
                        debug_log,
                        hubo_error=True,
                    )
            render_terminal()
        finally:
            try:
                if 'bot' in locals() and bot: bot.cerrar()
            except Exception: pass
            try:
                if 'bv_bot' in locals() and bv_bot: bv_bot.cerrar()
            except Exception: pass
            try:
                if 'sp_bot' in locals() and sp_bot: sp_bot.cerrar()
            except Exception: pass
            try:
                if 'lenor_bot' in locals() and lenor_bot: lenor_bot.cerrar()
            except Exception: pass
            try:
                if 'browser_shared' in locals() and browser_shared: browser_shared.close()
            except Exception: pass
            try:
                if 'pw_shared' in locals() and pw_shared: pw_shared.stop()
            except Exception: pass
            gc.collect()
            st.session_state.ejecutando = False
            st.rerun()
                
    st.divider()

    # Vista previa editable del Excel + resumen, checklist y vista previa de archivos
    df_para_excel = st.session_state.df_excel
    selected_zip_files = None
    if st.session_state.proceso_completo and st.session_state.df_excel is not None:
        from preview_panel import render_preview_and_selection_panel
        df_para_excel, selected_zip_files = render_preview_and_selection_panel(
            st.session_state.df_excel,
            temp_dir="descargas_temp"
        )
        st.divider()

    # Preparar el archivo Excel
    excel_buffer = BytesIO()
    if st.session_state.proceso_completo and df_para_excel is not None and not df_para_excel.empty:
        with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
            df_para_excel.to_excel(writer, index=False, sheet_name='Reporte')
            
            # Formato Condicional y Ancho de Columnas
            worksheet = writer.sheets['Reporte']
            from openpyxl.styles import PatternFill, Font, Alignment
            
            # Ajustar ancho de columnas y alinear
            col_letras = [col[0].column_letter for col in worksheet.columns]
            headers_list = [cell.value for cell in worksheet[1]]
            
            for column_cells in worksheet.columns:
                col_letra = column_cells[0].column_letter
                header_val = column_cells[0].value
                
                # Calcular longitud para auto-fit básico
                length = max(len(str(cell.value)) if cell.value else 0 for cell in column_cells)
                ancho_final = min(length + 2, 50)
                
                if header_val == "ESTADO":
                    ancho_final = max(ancho_final, 22) # Más ancho
                elif header_val == "MARCA":
                    ancho_final = max(ancho_final, 16)
                elif header_val == "MODELO":
                    ancho_final = max(ancho_final, 18)
                elif header_val == "OBSERVACIONES":
                    ancho_final = 22
                elif header_val == "ACCIONES":
                    ancho_final = 28
                
                worksheet.column_dimensions[col_letra].width = ancho_final
                
                # Aplicar centrado y wrap a todas las celdas
                for cell in column_cells:
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                
            # Colores
            green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
            green_font = Font(color="006100", bold=True)
            yellow_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
            yellow_font = Font(color="9C5700", bold=True)
            red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
            red_font = Font(color="9C0006", bold=True)
            
            header_fill = PatternFill(start_color="008657", end_color="008657", fill_type="solid")
            header_font = Font(color="FFFFFF", bold=True)
            
            if es_semestral:
                worksheet.insert_rows(1)
                worksheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(worksheet[2]))
                title_cell = worksheet.cell(row=1, column=1)
                title_cell.value = "⚠️ REPORTE DE VENCIMIENTOS SEMESTRALES (180 DÍAS)"
                title_cell.font = Font(bold=True, size=14, color="FFFFFF")
                title_cell.fill = header_fill
                title_cell.alignment = Alignment(horizontal="center", vertical="center")
                header_row = 2
                worksheet.row_dimensions[1].height = 25
            else:
                header_row = 1
            
            for cell in worksheet[header_row]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            
            headers = [cell.value for cell in worksheet[header_row]]
            estado_idx = headers.index("ESTADO") + 1 if "ESTADO" in headers else -1
                
            for row in range(header_row + 1, worksheet.max_row + 1):
                res_idx = row - (header_row + 1)
                color_code = ""
                if res_idx >= 0 and res_idx < len(st.session_state.res_lista):
                    color_code = st.session_state.res_lista[res_idx].get('color', '').upper()
                    
                for idx in [estado_idx]:
                    if idx != -1:
                        cell = worksheet.cell(row=row, column=idx)
                        if cell.value:
                            val = str(cell.value).upper()
                            
                            # Si estamos en la columna de estado principal, usamos el color explícito si existe
                            if idx == estado_idx and color_code:
                                if color_code == "VERDE":
                                    cell.fill = green_fill
                                    cell.font = green_font
                                elif color_code == "AMARILLO":
                                    cell.fill = yellow_fill
                                    cell.font = yellow_font
                                elif color_code == "ROJO":
                                    cell.fill = red_fill
                                    cell.font = red_font
                            else:
                                # Fallback o para la columna de estado semestral
                                if "VERDE" in val or "VIGENTE" in val or "APROBADO" in val:
                                    cell.fill = green_fill
                                    cell.font = green_font
                                elif "AMARILLO" in val or "PRÓXIMO" in val or "GESTIÓN" in val or "REINSPECCIONAR" in val:
                                    cell.fill = yellow_fill
                                    cell.font = yellow_font
                                elif "ROJO" in val or "VENCIDO" in val or "RECHAZADO" in val or "ERROR" in val:
                                    cell.fill = red_fill
                                    cell.font = red_font


    excel_data = excel_buffer.getvalue()

    dcol1, dcol2, dcol3 = st.columns(3)
    
    with dcol1:
        if st.session_state.proceso_completo:
            components.html(f"""
                <div id="desktopBtnContainer" style="display: none; margin:0; padding:0; height: 45px; align-items: center;">
                    <button id="cBtn" style="width: 100%; height: 45px; background-color: {VERDE_SULLAIR}; color: white; border: none; border-radius: 4px; font-weight: bold; cursor: pointer; font-family: sans-serif; box-sizing: border-box;">
                        📋 Copiar Tabla Excel
                    </button>
                    <textarea id="hiddenTable" style="position:fixed; top:-1000px; opacity:0;">{st.session_state.html_excel}</textarea>
                </div>
                
                <script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
                <div id="mobileBtnContainer" style="display: none; margin:0; padding:0; height: 45px; align-items: center;">
                    <button id="shareBtn" style="width: 100%; height: 45px; background-color: #25D366; color: white; border: none; border-radius: 4px; font-weight: bold; cursor: pointer; font-family: sans-serif; box-sizing: border-box;">
                        📱 Compartir Tabla como Imagen
                    </button>
                    <div id="captureArea" style="position: absolute; left: -9999px; background: white; padding: 10px;">
                        {st.session_state.html_excel}
                    </div>
                </div>

                <script>
                // Detección de dispositivo
                const isMobile = /Android|webOS|iPhone|iPad|iPod|BlackBerry|IEMobile|Opera Mini/i.test(navigator.userAgent);
                if (isMobile) {{
                    document.getElementById('mobileBtnContainer').style.display = 'flex';
                }} else {{
                    document.getElementById('desktopBtnContainer').style.display = 'flex';
                }}

                // Lógica de copiar (Desktop)
                document.getElementById('cBtn').onclick = function() {{
                    const btn = this;
                    const html = document.getElementById('hiddenTable').value;
                    const blob = new Blob([html], {{ type: 'text/html' }});
                    const data = [new ClipboardItem({{ 'text/html': blob }})];
                    navigator.clipboard.write(data).then(() => {{
                        btn.innerHTML = "✅ ¡COPIADO! (pegar con ctrl+v en Excel)";
                        btn.style.backgroundColor = "#28a745";
                        setTimeout(() => {{ btn.innerHTML = "📋 Copiar Tabla Excel"; btn.style.backgroundColor = "{VERDE_SULLAIR}"; }}, 2000);
                    }});
                }};

                // Lógica de compartir imagen (Móvil)
                document.getElementById('shareBtn').onclick = function() {{
                    const btn = this;
                    const originalText = btn.innerHTML;
                    btn.innerHTML = "⏳ Generando...";
                    
                    html2canvas(document.getElementById('captureArea')).then(canvas => {{
                        canvas.toBlob(blob => {{
                            const file = new File([blob], "reporte.png", {{ type: "image/png" }});
                            if (navigator.canShare && navigator.canShare({{ files: [file] }})) {{
                                navigator.share({{
                                    files: [file],
                                    title: 'Reporte WL Hopper',
                                    text: 'Reporte de Certificados'
                                }}).then(() => {{
                                    btn.innerHTML = "✅ Compartido";
                                    setTimeout(() => btn.innerHTML = originalText, 2000);
                                }}).catch(err => {{
                                    btn.innerHTML = "❌ Error al compartir";
                                    setTimeout(() => btn.innerHTML = originalText, 2000);
                                }});
                            }} else {{
                                const url = URL.createObjectURL(blob);
                                const a = document.createElement('a');
                                a.href = url;
                                a.download = "reporte.png";
                                a.click();
                                URL.revokeObjectURL(url);
                                btn.innerHTML = "✅ Descargado";
                                setTimeout(() => btn.innerHTML = originalText, 2000);
                            }}
                        }});
                    }});
                }};
                </script>
            """, height=45) 
        else:
            st.button("📋 Copiar Tabla / Imagen", disabled=True, use_container_width=True)
            
    with dcol2:
        if st.session_state.proceso_completo:
            safe_name = nombre_excel.strip() if nombre_excel.strip() else "Reporte_WLHopper"
            if not safe_name.endswith(".xlsx"): safe_name += ".xlsx"
            st.download_button("📊 Descargar Excel", data=excel_data, file_name=safe_name, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
        else:
            st.button("📊 Descargar Excel", disabled=True, use_container_width=True)
    
    with dcol3:
        z_buf = BytesIO()
        zip_tiene_archivos = False
        if st.session_state.proceso_completo and st.session_state.hay_archivos:
            with zipfile.ZipFile(z_buf, "a", zipfile.ZIP_DEFLATED, False) as zf:
                if selected_zip_files is not None:
                    for fp in selected_zip_files:
                        if os.path.isfile(fp):
                            zf.write(fp, os.path.basename(fp))
                            zip_tiene_archivos = True
                else:
                    for r, d, files in os.walk("descargas_temp"):
                        for f in files:
                            zf.write(os.path.join(r, f), f)
                            zip_tiene_archivos = True
        
        safe_zip = nombre_zip.strip() if nombre_zip.strip() else "certificados"
        if safe_zip.endswith(".xlsx"): safe_zip = safe_zip[:-5]
        if not safe_zip.endswith(".zip"): safe_zip += ".zip"
        
        zip_label = f"📂 Descargar ZIP ({len(selected_zip_files)} arch.)" if selected_zip_files is not None else "📂 Descargar Archivo ZIP"
        st.download_button(
            zip_label, 
            data=z_buf.getvalue(), 
            file_name=safe_zip, 
            disabled=not (st.session_state.proceso_completo and zip_tiene_archivos), 
            use_container_width=True
        )
        
        # --- AUTO SCROLL A LOS BOTONES DE DESCARGA ---
        if st.session_state.proceso_completo:
            st.components.v1.html("""<script>
            setTimeout(() => {
                const buttons = window.parent.document.querySelectorAll('button[kind="primary"], button[kind="secondary"]');
                if (buttons.length > 0) {
                    buttons[buttons.length - 1].scrollIntoView({behavior: 'smooth'});
                }
            }, 500);
            </script>""", height=0)

    # El bloque de compartir como imagen se movió a dcol1 y se intercala por CSS.

    # --- LOG TÉCNICO COMPLETO DE LA ÚLTIMA CORRIDA (SOLO ADMIN) ---
    if es_admin_avanzado(st.session_state.get("logged_user", "")) and st.session_state.get("debug_log"):
        with st.expander("🛠️ Log Técnico Completo de la Última Corrida (Solo Admin)", expanded=False):
            dbg_txt = "\n".join(st.session_state.debug_log)
            st.code(dbg_txt, language="text")
            st.download_button(
                "📥 Descargar Log Técnico (.txt)",
                data=dbg_txt.encode("utf-8"),
                file_name=f"wlhopper_debug_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt",
                mime="text/plain",
                key="dl_last_debug_log",
            )

    st.divider()
    st.caption("© 2026 - Desarrollado por Fede García Cendra para Sullair Argentina S.A.")
    st.caption("Consultas a: fcendra@sullair.com.ar")
