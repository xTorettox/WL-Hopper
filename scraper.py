import os
import re
import requests
import logging
from playwright.sync_api import sync_playwright
from datetime import datetime, timedelta
from utils import analizar_fecha, calcular_vencimiento_semestral
from pdf_utils import analizar_informe_local

# --- PARÁMETROS DE AHORRO DE MEMORIA EXTREMO (STREAMLIT CLOUD 1GB RAM) ---
CHROMIUM_LOW_MEM_ARGS = [
    "--no-sandbox",
    "--disable-dev-shm-usage",
    "--disable-gpu",
    "--disable-extensions",
    "--disable-background-networking",
    "--disable-background-timer-throttling",
    "--disable-backgrounding-occluded-windows",
    "--disable-breakpad",
    "--disable-component-extensions-with-background-pages",
    "--disable-ipc-flooding-protection",
    "--disable-renderer-backgrounding",
    "--metrics-recording-only",
    "--mute-audio",
    "--no-first-run",
    "--no-default-browser-check",
    "--renderer-process-limit=2",
    "--js-flags=--max-old-space-size=128",  # Limita el heap de JS a 128MB
]

def lanzar_navegador_compartido(pw, headless=True):
    """
    Lanza una única instancia global de Chromium optimizada para entornos
    con recursos limitados (Streamlit Cloud ~1GB RAM).
    """
    rutas_posibles = [
        "/usr/bin/chromium",
        "/usr/bin/chromium-browser",
        "/usr/lib/chromium/chromium",
        "/usr/bin/google-chrome"
    ]
    exec_path = None
    for r in rutas_posibles:
        if os.path.exists(r):
            exec_path = r
            break

    launch_kwargs = {
        "headless": headless,
        "args": CHROMIUM_LOW_MEM_ARGS
    }
    if exec_path:
        launch_kwargs["executable_path"] = exec_path

    return pw.chromium.launch(**launch_kwargs)

class WLHopperBot:
    BASE_URL = "https://certificados.clientes.worklift.com.ar"

    def __init__(self, headless=True):
        self.headless = headless
        self.pw = None
        self.browser = None
        self.context = None
        self.page = None
        self.cookies_dict = {}
        self.headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
        self.pw_started_here = False
        self.browser_started_here = False

    @staticmethod
    def _iso_a_dmy(fecha_str):
        """Convierte 'YYYY-MM-DD' (API v2) a 'DD/MM/YYYY'. Acepta también 'DD/MM/YYYY'."""
        if not fecha_str:
            return "-"
        s = str(fecha_str).strip()
        if not s or s == "-":
            return "-"
        for fmt in ("%Y-%m-%d", "%Y-%m-%dT%H:%M:%S", "%d/%m/%Y"):
            try:
                return datetime.strptime(s[:10] if len(s) >= 10 and "-" in s else s, fmt).strftime("%d/%m/%Y")
            except Exception:
                continue
        return s

    @staticmethod
    def _leer_alerta_cognito(page):
        """Extrae alertas o errores visibles en el formulario de AWS Cognito."""
        try:
            alertas = page.locator('.alert, [role="alert"], [class*="error" i], [id*="error" i]').all_inner_texts()
            limpias = [a.strip() for a in alertas if a and a.strip() and len(a.strip()) < 220]
            if limpias:
                return "; ".join(dict.fromkeys(limpias))
        except Exception:
            pass
        return ""

    def iniciar(self, usuario, clave, pw_instance=None, browser_instance=None):
        """
        Inicia sesión en el nuevo portal de Worklift (AWS Cognito 2 pasos + API REST v2).
        Al completar el login extrae las cookies de sesión y libera la pestaña/contexto de Chromium.
        """
        usuario = (usuario or "").strip()
        clave = (clave or "").strip()
        if not usuario or not clave:
            return False, "Usuario o contraseña de Worklift vacíos."

        self.pw_started_here = False
        if pw_instance:
            self.pw = pw_instance
        else:
            self.pw = sync_playwright().start()
            self.pw_started_here = True

        self.browser_started_here = False
        if browser_instance:
            self.browser = browser_instance
        else:
            try:
                self.browser = lanzar_navegador_compartido(self.pw, headless=self.headless)
                self.browser_started_here = True
            except Exception as e:
                msg = f"Error crítico al lanzar navegador: {e}"
                print(msg)
                return False, msg

        try:
            self.context = self.browser.new_context()
            self.page = self.context.new_page()

            # 1. Navegar al portal nuevo (redirige automáticamente a AWS Cognito OAuth2 PKCE)
            self.page.goto(f"{self.BASE_URL}/", wait_until="domcontentloaded", timeout=60000)

            # Esperar input de email/usuario o que ya esté autenticado en /inicio
            self.page.wait_for_selector(
                'input[name="username"], input[type="email"], input[name="q"]',
                timeout=30000,
            )

            # Si no estamos ya logueados, completar login Cognito (2 pasos o 1 paso)
            if self.page.locator('input[name="q"]').count() == 0:
                u_input = self.page.locator('input[name="username"]:visible, input[type="email"]:visible').first
                u_input.fill(usuario)

                # Si el campo password aún no está visible, avanzar Paso 1 ("Siguiente")
                if self.page.locator('input[type="password"]:visible').count() == 0:
                    self.page.locator('button[type="submit"]:visible, input[type="submit"]:visible').first.click()
                    # Esperar Paso 2 (password) o alerta de error en usuario
                    paso2_ok = False
                    for _ in range(20):
                        if self.page.locator('input[type="password"]:visible').count() > 0:
                            paso2_ok = True
                            break
                        alerta = self._leer_alerta_cognito(self.page)
                        if alerta and any(k in alerta.lower() for k in ["incorrect", "no existe", "inválid", "invalido", "error", "encontr"]):
                            return False, f"Credenciales rechazadas por Worklift: {alerta}"
                        self.page.wait_for_timeout(500)
                    if not paso2_ok:
                        alerta = self._leer_alerta_cognito(self.page)
                        return False, f"No apareció el campo de contraseña en Worklift. {alerta}".strip()

                # Paso 2: Contraseña y envío
                p_input = self.page.locator('input[type="password"]:visible').first
                p_input.fill(clave)
                self.page.locator('button[type="submit"]:visible, input[type="submit"]:visible').first.click()

                # Esperar redirección de vuelta a certificados.clientes.worklift.com.ar
                login_ok = False
                for _ in range(35):
                    self.page.wait_for_timeout(1000)
                    cur_url = self.page.url or ""
                    if cur_url.startswith(self.BASE_URL) and "/api/v2/clientes/ingreso" not in cur_url:
                        login_ok = True
                        break
                    if self.page.locator('input[name="q"]:visible').count() > 0:
                        login_ok = True
                        break
                    alerta = self._leer_alerta_cognito(self.page)
                    if alerta and any(k in alerta.lower() for k in ["incorrect", "inválid", "invalido", "no puede", "contraseña", "password", "denied", "intentos"]):
                        return False, f"Credenciales rechazadas por Worklift: {alerta}"

                if not login_ok:
                    alerta = self._leer_alerta_cognito(self.page)
                    if alerta:
                        return False, f"Error en login de Worklift: {alerta}"
                    return False, "Timeout esperando redirección tras el login en Worklift."

            try:
                self.page.wait_for_load_state("networkidle", timeout=15000)
            except Exception:
                pass

            # 2. Extraer cookies de sesión y validar contra /api/v2/clientes/sesion
            self.cookies_dict = {c["name"]: c["value"] for c in self.context.cookies()}
            r_ses = requests.get(
                f"{self.BASE_URL}/api/v2/clientes/sesion",
                cookies=self.cookies_dict,
                headers=self.headers,
                timeout=20,
            )
            if r_ses.status_code != 200:
                return False, f"Sesión de Worklift no válida tras login (HTTP {r_ses.status_code})."

            # 3. Liberar pestaña y contexto de Chromium (el resto corre 100% vía API REST v2)
            try:
                self.page.close()
                self.page = None
            except Exception:
                pass
            try:
                self.context.close()
                self.context = None
            except Exception:
                pass

            return True, ""

        except Exception as e:
            msg = f"Error en conexión con Worklift: {e}"
            print(msg)
            return False, msg

    def procesar_interno(self, interno, ruta_base, bajar_certificado, bajar_informe, es_semestral=False, prefijo_cert="Certificado"):
        try:
            interno_clean = str(interno).strip()
            interno_up = interno_clean.upper()

            # 1. Consulta directa a la API REST v2 de Worklift
            r_busq = requests.get(
                f"{self.BASE_URL}/api/v2/clientes/busqueda",
                params={"texto": interno_clean, "pagina": 1, "limite": 50},
                cookies=self.cookies_dict,
                headers=self.headers,
                timeout=25,
            )
            if r_busq.status_code == 401:
                return {
                    "status": "Error",
                    "insp": "-", "venc": "-", "venc_real": "-",
                    "cert": "NO", "inf": "NO",
                    "obs_final": "Sesión de Worklift expirada (401)",
                    "accion_final": "Reintentar proceso",
                    "color": "ROJO",
                    "log": ["❌ Sesión de Worklift expirada (HTTP 401)."],
                    "archivos_descargados": [],
                }
            r_busq.raise_for_status()
            data_busq = r_busq.json()
            inspecciones = data_busq.get("inspecciones", []) or []

            # Filtrado estricto por interno: primero coincidencia exacta, luego token delimitado
            candidatos_exactos = []
            candidatos_token = []
            patron_token = re.compile(rf"(?<![A-Z0-9]){re.escape(interno_up)}(?![A-Z0-9])")

            for item in inspecciones:
                row_int = str(item.get("interno") or "").strip().upper()
                if not row_int:
                    continue
                cand = {
                    "id_uuid": item.get("id", ""),
                    "id_inf": str(item.get("referencia_de_negocio") or ""),
                    "insp": self._iso_a_dmy(item.get("fecha")),
                    "venc": self._iso_a_dmy(item.get("proxima_fecha")),
                    "tiene_cert": bool(item.get("certificado_firmado")),
                    "tiene_inf": bool(item.get("informe_firmado")),
                    "resultado_tecnico": str(item.get("resultado_tecnico") or "").strip().lower(),
                    "serie": str(item.get("serie") or "").strip(),
                    "tipo": str(item.get("tipo_de_inspeccion") or "").strip(),
                }
                if row_int == interno_up:
                    candidatos_exactos.append(cand)
                elif patron_token.search(row_int):
                    candidatos_token.append(cand)

            candidatos = candidatos_exactos if candidatos_exactos else candidatos_token

            if not candidatos:
                return {
                    "status": "No se pudo encontrar",
                    "venc": "-", "venc_real": "-", "insp": "-", "cert": "NO", "inf": "NO",
                    "obs_final": "No se halló el interno en Worklift",
                    "accion_final": "-",
                    "color": "ROJO",
                    "det": "No se halló el interno en Worklift",
                    "log": ["❌ Interno no encontrado en Worklift."],
                    "archivos_descargados": [],
                }

            # Ordenamos: el más reciente primero, basándonos en la fecha de inspección
            def parse_date(d_str):
                try:
                    return datetime.strptime(d_str, "%d/%m/%Y")
                except Exception:
                    return datetime.min

            candidatos.sort(key=lambda x: parse_date(x["insp"]), reverse=True)
            fila_reciente = candidatos[0]

            # --- AUDITORÍA DE PDFS (DIRECTA POR METADATOS DE API v2) ---
            tiene_cert_reciente = fila_reciente["tiene_cert"]
            existe_inf = fila_reciente["tiene_inf"]

            mejor_cert = None
            if tiene_cert_reciente:
                mejor_cert = fila_reciente
            else:
                for cand in candidatos[1:]:
                    if cand["tiene_cert"]:
                        mejor_cert = cand
                        break

            vencimiento_real = mejor_cert["venc"] if mejor_cert else fila_reciente["venc"]
            estado_f, _, permitir_f = analizar_fecha(vencimiento_real)

            # Permitimos descarga solo si el más reciente es el que tiene el PDF vigente
            permitir_descarga_cert = permitir_f and (mejor_cert == fila_reciente)

            hubo_descarga_forzada = False
            descargo_cert, descargo_inf = False, False
            ruta_informe_descargado = None
            ruta_cert_descargado = None
            archivos_wl = []

            forzar_descarga_informe = existe_inf and not tiene_cert_reciente
            if forzar_descarga_informe:
                hubo_descarga_forzada = True

            prefijo = f"{prefijo_cert}_" if prefijo_cert else ""
            venc_file_str = vencimiento_real.replace("/", "-") if vencimiento_real != "-" else "SinFecha"

            # Descarga de Certificado (API v2)
            if tiene_cert_reciente and bajar_certificado and permitir_descarga_cert and fila_reciente["id_uuid"]:
                url_cert = f"{self.BASE_URL}/api/v2/clientes/inspecciones/{fila_reciente['id_uuid']}/certificado-firmado/enlace"
                r_c = requests.get(url_cert, cookies=self.cookies_dict, headers=self.headers, timeout=30, allow_redirects=True)
                if r_c.status_code == 200 and r_c.content:
                    nombre = f"{prefijo}{interno_clean}_Certificado_Vence_{venc_file_str}.pdf"
                    ruta_archivo = os.path.join(ruta_base, nombre)
                    with open(ruta_archivo, "wb") as f:
                        f.write(r_c.content)
                    archivos_wl.append(ruta_archivo)
                    descargo_cert = True
                    ruta_cert_descargado = ruta_archivo

            # Descarga de Informe (API v2)
            if existe_inf and (bajar_informe or forzar_descarga_informe) and fila_reciente["id_uuid"]:
                url_inf = f"{self.BASE_URL}/api/v2/clientes/inspecciones/{fila_reciente['id_uuid']}/informe-firmado/enlace"
                r_i = requests.get(url_inf, cookies=self.cookies_dict, headers=self.headers, timeout=30, allow_redirects=True)
                if r_i.status_code == 200 and r_i.content:
                    nombre = f"{prefijo}{interno_clean}_Informe_Vence_{venc_file_str}.pdf"
                    ruta_archivo = os.path.join(ruta_base, nombre)
                    with open(ruta_archivo, "wb") as f:
                        f.write(r_i.content)
                    archivos_wl.append(ruta_archivo)
                    descargo_inf = True
                    ruta_informe_descargado = ruta_archivo

            # --- ANÁLISIS DE RESULTADO (API NATIVA + FALLBACK OCR) ---
            estado_final = "DESCONOCIDO"
            fecha_insp_reciente = parse_date(fila_reciente["insp"])
            fecha_insp_cert = parse_date(mejor_cert["insp"]) if mejor_cert else datetime.min
            fecha_venc_cert = parse_date(mejor_cert["venc"]) if mejor_cert else datetime.min

            es_rechazado = False
            if fecha_insp_reciente > fecha_insp_cert and not tiene_cert_reciente:
                es_rechazado = True

            estado_ocr = None
            obs_ocr = ""
            if es_rechazado:
                res_tec = fila_reciente.get("resultado_tecnico", "")
                if res_tec == "cumple":
                    estado_ocr = "CUMPLE"
                elif res_tec == "no_cumple":
                    estado_ocr = "NO CUMPLE"
                elif ruta_informe_descargado:
                    estado_ocr, obs_ocr = analizar_informe_local(ruta_informe_descargado)

            # --- LÓGICA SEMESTRAL Y CORRECCIÓN DE FECHAS ---
            if es_rechazado and estado_ocr != "CUMPLE":
                fecha_venc_base = fecha_venc_cert
                venc_mostrar = mejor_cert["venc"] if mejor_cert else "-"
            else:
                fecha_venc_base = parse_date(fila_reciente["venc"])
                venc_mostrar = fila_reciente["venc"]

            venc_real = venc_mostrar

            if es_semestral:
                if not es_rechazado or (es_rechazado and estado_ocr == "CUMPLE"):
                    base_insp = fecha_insp_reciente
                else:
                    base_insp = fecha_insp_cert

                if base_insp != datetime.min:
                    fecha_venc_base = base_insp + timedelta(days=180)
                    venc_mostrar = fecha_venc_base.strftime("%d/%m/%Y")
                else:
                    fecha_venc_base = datetime.min
                    venc_mostrar = "-"

            if fecha_venc_base != datetime.min:
                dias_restantes = (fecha_venc_base - datetime.now()).days
                cert_vigente = dias_restantes >= 0
                txt_dias = f"{dias_restantes} días de vigencia" if cert_vigente else f"vencido en {venc_mostrar}"
            else:
                dias_restantes = -1
                cert_vigente = False
                txt_dias = "sin registro"

            if not es_rechazado:
                if dias_restantes > 30:
                    estado_final = "VIGENTE"
                    obs_final = f"{txt_dias}"
                    accion_final = "-"
                    color_final = "VERDE"
                elif 0 <= dias_restantes <= 30:
                    estado_final = "PRÓXIMO A VENCER"
                    obs_final = f"{txt_dias}"
                    accion_final = "Coordinar recertificación"
                    color_final = "AMARILLO"
                else:
                    estado_final = "VENCIDO"
                    obs_final = f"Último certificado vencido en {venc_mostrar}." if venc_mostrar != "-" else "Último certificado vencido."
                    accion_final = "Coordinar recertificación urgente"
                    color_final = "ROJO"
            else:
                if cert_vigente:
                    if estado_ocr == "CUMPLE":
                        estado_final = "EN GESTIÓN"
                        obs_final = f"{txt_dias}. Inspección superada."
                        accion_final = "Esperar carga nuevo certificado"
                        color_final = "VERDE"
                    elif estado_ocr == "NO CUMPLE":
                        estado_final = "REINSPECCIONAR"
                        obs_final = f"Último certificado: {txt_dias}. Interno NO superó la inspección."
                        accion_final = "Verificar informe, contactar a ST"
                        color_final = "AMARILLO"
                    else:
                        estado_final = "EN GESTIÓN"
                        obs_final = f"Último certificado: {txt_dias}. No se pudo leer el informe automáticamente."
                        accion_final = "Verificar informe para comprobar resultado"
                        color_final = "AMARILLO"
                else:
                    if estado_ocr == "CUMPLE":
                        estado_final = "VIGENTE"
                        obs_final = "Último certificado vencido. Inspección superada."
                        accion_final = "Esperar nuevo certificado/solicitar provisorio"
                        color_final = "VERDE"
                    elif estado_ocr == "NO CUMPLE":
                        estado_final = "VENCIDO"
                        obs_final = "Último certificado vencido. Interno NO superó la inspección."
                        accion_final = "Verificar informe, contactar a ST"
                        color_final = "ROJO"
                    else:
                        estado_final = "VENCIDO"
                        obs_final = "Último certificado vencido. No se pudo leer el informe automáticamente."
                        accion_final = "Verificar informe"
                        color_final = "ROJO"

            # --- CONSTRUCCIÓN DEL REGISTRO DE ACTIVIDAD (LOG) ---
            log_pasos = []
            log_pasos.append(f"✅ Interno encontrado en Worklift (Ref. {fila_reciente['id_inf'] or '-'})")
            log_pasos.append(f"📄 Último Informe de Inspección: {fila_reciente['insp']}")

            if tiene_cert_reciente:
                estado_cert_str = "Vigente (descargado)" if descargo_cert else "Vigente (no descargado)" if permitir_descarga_cert else "Vencido"
            else:
                estado_cert_str = "Vencido (anterior, no descargado)" if mejor_cert else "No hallado"

            if descargo_cert and not tiene_cert_reciente:
                estado_cert_str = "Vigente (anterior, descargado)"

            log_pasos.append(f"📜 Último Certificado: {estado_cert_str}")

            if fecha_venc_base != datetime.min:
                log_pasos.append(f"📅 Fecha vencimiento certificado: {venc_mostrar} ({txt_dias})")

            if hubo_descarga_forzada:
                log_pasos.append("⚠️ Certificado faltante o vencido. Se forzó la descarga del informe de inspección.")

            if es_rechazado:
                if estado_ocr == "NO CUMPLE":
                    log_pasos.append(f"🤖 Reporte: interno {interno_clean} NO PASÓ la inspección")
                elif estado_ocr == "CUMPLE":
                    log_pasos.append(f"🤖 Reporte: interno {interno_clean} PASÓ la inspección")
                elif ruta_informe_descargado:
                    log_pasos.append("🤖 Reporte: no se pudo leer el resultado del informe")

            if accion_final != "-":
                log_pasos.append(f"💡 Sugerencia: {accion_final}")

            return {
                "status": estado_final,
                "insp": fila_reciente["insp"],
                "venc": venc_mostrar,
                "venc_real": venc_real,
                "cert": "SI" if descargo_cert else "NO",
                "inf": "SI" if existe_inf else "NO",
                "obs_final": obs_final,
                "accion_final": accion_final,
                "color": color_final,
                "log": log_pasos,
                "archivos_descargados": archivos_wl,
            }

        except Exception as e:
            return {
                "status": "Error",
                "insp": "-", "venc": "-", "venc_real": "-",
                "cert": "NO", "inf": "NO",
                "obs_final": str(e)[:60],
                "accion_final": "-",
                "color": "ROJO",
                "log": [f"❌ Error Worklift: {str(e)[:80]}"],
                "archivos_descargados": [],
            }
        
    def cerrar(self):
        try:
            if self.page:
                self.page.close()
                self.page = None
        except Exception: pass
        try:
            if self.context:
                self.context.close()
                self.context = None
        except Exception: pass
        if getattr(self, "browser_started_here", False) and self.browser:
            try:
                self.browser.close()
                self.browser = None
            except Exception: pass
        if getattr(self, "pw_started_here", False) and self.pw:
            try:
                self.pw.stop()
                self.pw = None
            except Exception: pass

class BureauVeritasBot:
    def __init__(self, headless=True):
        self.headless = headless
        self.pw = None
        self.browser = None
        self.context = None
        self.page = None
        self.pw_started_here = False
        self.browser_started_here = False

    def iniciar(self, usuario, clave, pw_instance=None, browser_instance=None):
        try:
            self.pw_started_here = False
            if pw_instance:
                self.pw = pw_instance
            else:
                self.pw = sync_playwright().start()
                self.pw_started_here = True

            self.browser_started_here = False
            if browser_instance:
                self.browser = browser_instance
            else:
                self.browser = lanzar_navegador_compartido(self.pw, headless=self.headless)
                self.browser_started_here = True

            self.context = self.browser.new_context(
                accept_downloads=True,
                extra_http_headers={"Content-Disposition": "attachment"}
            )
            self.page = self.context.new_page()
            
            self.page.goto("https://iip.bureauveritas.com.ar/Login.aspx", wait_until="load", timeout=60000)
            self.page.fill('input[name="txtUsuario"]', usuario)
            self.page.fill('input[name="txtPassword"]', clave)
            self.page.click('input[name="btnAcceso"]')

            self.page.click('a.ctl00_menua_1[href="Busquedas.aspx"]')
            self.page.click('a#ctl00_ContentPlaceHolder1_lkBuscaEQ')
            return True, ""
        except Exception as e:
            print(f"Error BV Login: {e}")
            return False, str(e)

    def procesar_interno(self, interno, ruta_base, bajar_cert=True, bajar_inf=False, prefijo_cert=""):
        res = {"status": "No encontrado en BV", "cert": "NO", "descargado": False, "insp": "-", "venc": "-", "observaciones": "", "informe": "NO", "log": [], "archivos_descargados": []}
        log_pasos = []
        try:
            if not self.page or self.page.is_closed():
                log_pasos.append("⚠️ Página de BV no disponible.")
                res["log"] = log_pasos
                return res

            if "BuscaEQ.aspx" not in self.page.url:
                self.page.goto("https://iip.bureauveritas.com.ar/BuscaEQ.aspx", timeout=20000)

            log_pasos.append(f"🔍 Iniciando búsqueda del interno '{interno}' en Bureau Veritas...")
            self.page.check('input#ctl00_ContentPlaceHolder1_RBOpciones_1')
            self.page.fill('input#ctl00_ContentPlaceHolder1_txtNroBuscado', interno)
            self.page.click('input#ctl00_ContentPlaceHolder1_btnBusca')

            # Esperamos a que la tabla se dibuje si hay registros
            hay_tabla = False
            try:
                self.page.wait_for_selector('table#ctl00_ContentPlaceHolder1_gvInformes', timeout=4000)
                hay_tabla = True
            except Exception:
                pass
            
            if not hay_tabla:
                log_pasos.append(f"❌ No se hallaron registros en Bureau Veritas para el interno '{interno}'.")
                res["status"] = "No encontrado en BV"
                res["log"] = log_pasos
                return res

            # Recuperamos todas las filas
            rows = self.page.locator("table#ctl00_ContentPlaceHolder1_gvInformes tr")
            row_count = rows.count()
            
            # Filtramos únicamente las filas que contienen celdas de datos (td)
            candidatas = []
            for i in range(row_count):
                r = rows.nth(i)
                if r.locator("td").count() > 0:
                    candidatas.append(r)
                    
            log_pasos.append(f"📊 Se recuperaron {len(candidatas)} registros en la tabla para el interno '{interno}'.")
            
            # Listamos las filas en los logs para visibilidad completa del usuario
            for idx, r in enumerate(candidatas):
                celdas = r.locator("td")
                txt_suministro = celdas.nth(1).inner_text().strip() if celdas.count() > 1 else "-"
                txt_insp = celdas.nth(2).inner_text().strip() if celdas.count() > 2 else "-"
                txt_venc = celdas.nth(3).inner_text().strip() if celdas.count() > 3 else "-"
                log_pasos.append(f"   👉 Fila #{idx + 1}: Suministro='{txt_suministro}' | Inspección={txt_insp} | Vencimiento={txt_venc}")
            
            # Buscamos si alguna fila tiene el código de interno en su texto visible
            matching_candidatas = []
            for r in candidatas:
                text = r.inner_text().upper()
                if interno.upper() in text:
                    matching_candidatas.append(r)
                    
            fila = None
            if matching_candidatas:
                fila = matching_candidatas[-1]
                log_pasos.append(f"🎯 Fila coincidente encontrada para '{interno}' (seleccionando la más reciente).")
            elif candidatas:
                fila = candidatas[-1]
                log_pasos.append(f"⚠️ El código de interno '{interno}' no figura textualmente en las celdas.")
                log_pasos.append(f"👉 Aplicando fallback automático: Seleccionando la última fila del equipo buscado.")
                
            if fila:
                celdas = fila.locator("td")
                fecha_insp = celdas.nth(2).inner_text().strip() if celdas.count() > 3 else "-"
                fecha_venc = celdas.nth(3).inner_text().strip() if celdas.count() > 3 else "-"
                
                res["insp"] = fecha_insp
                res["venc"] = fecha_venc
                
                venc_format = fecha_venc.replace('/', '-') if fecha_venc != "-" else "SinFecha"
                prefijo = f"{prefijo_cert}_" if prefijo_cert else ""
                archivos_bv = []
                
                # --- PASO 1: DETALLE DEL INFORME (PRIMERO) ---
                boton_informe = fila.locator('input[id*="BtnInforme" i], input[name*="BtnInforme" i], input[type="submit"]') if fila else None
                if boton_informe and boton_informe.count() > 0:
                    res["informe"] = "SI"
                    log_pasos.append("📂 Accediendo a los detalles del informe...")
                    try:
                        boton_informe.first.click()
                        self.page.wait_for_selector('textarea#ctl00_ContentPlaceHolder1_txtConclusion', timeout=10000)
                        
                        obs_text = self.page.locator('textarea#ctl00_ContentPlaceHolder1_txtConclusion').input_value()
                        res["observaciones"] = obs_text.strip()
                        log_pasos.append(f"💬 Conclusión del informe en BV: '{res['observaciones']}'")
                        
                        if bajar_inf:
                            img_pdf = self.page.locator('input#ctl00_ContentPlaceHolder1_imgGeneraPDF')
                            if img_pdf.count() > 0:
                                log_pasos.append("📄 Iniciando descarga del archivo del informe PDF...")
                                try:
                                    with self.page.expect_download(timeout=15000) as download_info:
                                        img_pdf.click()
                                    
                                    download = download_info.value
                                    file_path_inf = os.path.join(ruta_base, f"{prefijo}{interno}_Informe_Vence_{venc_format}.pdf")
                                    download.save_as(file_path_inf)
                                    
                                    archivos_bv.append(file_path_inf)
                                    res["informe"] = "SI"
                                    log_pasos.append(f"💾 Informe PDF guardado en: {file_path_inf}")
                                except Exception as e_inf:
                                    log_pasos.append(f"❌ Error descargando PDF del informe: {e_inf}")
                            else:
                                log_pasos.append("⚠️ El botón de generación de PDF de informe no está presente.")
                    except Exception as e_detail:
                        log_pasos.append(f"❌ Error accediendo al detalle del informe: {e_detail}")
                        
                # --- PASO 2: DESCARGAR EL CERTIFICADO ---
                if bajar_cert:
                    # Volvemos a buscar el interno para recargar la grilla limpia y descargar el certificado
                    log_pasos.append("🔄 Volviendo a buscar el equipo para descargar el certificado...")
                    try:
                        self.page.goto("https://iip.bureauveritas.com.ar/BuscaEQ.aspx", timeout=20000)
                        self.page.check('input#ctl00_ContentPlaceHolder1_RBOpciones_1')
                        self.page.fill('input#ctl00_ContentPlaceHolder1_txtNroBuscado', interno)
                        self.page.click('input#ctl00_ContentPlaceHolder1_btnBusca')
                        self.page.wait_for_selector('table#ctl00_ContentPlaceHolder1_gvInformes', timeout=8000)
                        
                        # Re-localizar la fila
                        rows_rec = self.page.locator("table#ctl00_ContentPlaceHolder1_gvInformes tr")
                        candidatas_rec = []
                        for i in range(rows_rec.count()):
                            r_rec = rows_rec.nth(i)
                            if r_rec.locator("td").count() > 0:
                                candidatas_rec.append(r_rec)
                                
                        matching_candidatas_rec = []
                        for r_rec in candidatas_rec:
                            text_rec = r_rec.inner_text().upper()
                            if interno.upper() in text_rec:
                                matching_candidatas_rec.append(r_rec)
                                
                        fila_rec = None
                        if matching_candidatas_rec:
                            fila_rec = matching_candidatas_rec[-1]
                        elif candidatas_rec:
                            fila_rec = candidatas_rec[-1]
                            
                        if fila_rec:
                            boton_pdf = fila_rec.locator('input[id*="ImgbtnCertificado"]')
                            if boton_pdf.count() > 0:
                                log_pasos.append("📜 Botón de Certificado PDF disponible. Descargando...")
                                try:
                                    with self.page.expect_response(lambda r: "Prepara_PDF.aspx" in r.url, timeout=20000) as response_info:
                                        boton_pdf.click()
                                    
                                    response = response_info.value
                                    pdf_url = response.url
                                    
                                    cookies = {c['name']: c['value'] for c in self.context.cookies()}
                                    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
                                    
                                    r = requests.get(pdf_url, cookies=cookies, headers=headers, timeout=25)
                                    if r.status_code == 200:
                                        file_path = os.path.join(ruta_base, f"{prefijo}{interno}_Certificado_Vence_{venc_format}.pdf")
                                        with open(file_path, "wb") as f:
                                            f.write(r.content)
                                        
                                        archivos_bv.append(file_path)
                                        res["cert"] = "SI"
                                        res["descargado"] = True
                                        log_pasos.append(f"💾 Certificado PDF descargado con éxito y guardado en: {file_path}")
                                    else:
                                        log_pasos.append(f"❌ Error al descargar el PDF de red (HTTP {r.status_code})")
                                except Exception as e_pdf:
                                    log_pasos.append(f"❌ Error al capturar certificado PDF: {e_pdf}")
                            else:
                                log_pasos.append("⚠️ El certificado no está disponible para este equipo.")
                        else:
                            log_pasos.append("❌ No se pudo re-localizar la fila para descargar el certificado.")
                    except Exception as e_rec:
                        log_pasos.append(f"❌ Error al re-buscar para descargar certificado: {e_rec}")
                            
                res["status"] = "VIGENTE (BV)" if res["descargado"] else "Encontrado en BV"
            else:
                log_pasos.append("❌ No se encontraron registros de datos en la tabla de BV.")
        except Exception as e:
            log_pasos.append(f"❌ Error en búsqueda de BV: {e}")
        finally:
            try:
                # Volvemos a la sección de búsqueda limpia para el siguiente interno
                if self.page:
                    self.page.goto("https://iip.bureauveritas.com.ar/BuscaEQ.aspx", timeout=20000)
            except Exception:
                pass
            
        res["archivos_descargados"] = archivos_bv if 'archivos_bv' in locals() else []
        res["log"] = log_pasos
        return res

    def cerrar(self):
        try:
            if self.page:
                self.page.close()
                self.page = None
        except Exception: pass
        try:
            if self.context:
                self.context.close()
                self.context = None
        except Exception: pass
        if getattr(self, "browser_started_here", False) and self.browser:
            try:
                self.browser.close()
                self.browser = None
            except Exception: pass
        if getattr(self, "pw_started_here", False) and self.pw:
            try:
                self.pw.stop()
                self.pw = None
            except Exception: pass
