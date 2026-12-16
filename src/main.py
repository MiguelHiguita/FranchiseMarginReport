import os
import sys
from pathlib import Path
from urllib.parse import quote

# ---CONFIGURACIONES---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

sys.stdout.reconfigure(encoding = "utf-8")

OBTENER_FECHAS = True 
DESCARGA_INFORMES_POWERBI = True   
VALIDACION_MARGEN_FRANQUICIAS = True   
MARGEN_FRANQUICIAS_POR_TIENDA = True
FILTRAR_RANGOS_DE_DESCUENTOS = True
ENVIAR_CORREOS = True

# Rango en el que debe quedar el MARGEN FRANQUICIA de cada estrategia según su % de descuento, por prefijo del código de
# la estrategia (temp\PORCENTAJE DE ESTRATEGIAS.xlsb). "SIN %" es el mínimo para las estrategias cuyo texto no trae el
# símbolo %. Un descuento sin fila para la marca (o "NA" en el archivo) queda "NO CUMPLE CON LOS PARAMETROS", salvo en las
# marcas de MARCAS_POR_TRAMOS. En el archivo BrandG aparece como BGX; los códigos de sus estrategias empiezan por BG.
TABLA_RANGOS = {
            "FULL PRICE": {
                "BRA": (41.5, 42.5), "BRB": (41.5, 42.5), "BRC": (41.5, 42.5),
                "BRD": (41.5, 42.5), "BRE": (38.5, 39.5), "BRF": (33.0, 34.0), "BG": (40.0, 41.0),
            },
            "5": {
                "BRA": (39.5, 40.5), "BRB": (39.5, 40.5), "BRC": (40.0, 41.0),
                "BRD": (40.0, 41.0), "BRE": (38.5, 39.5), "BRF": (33.0, 34.0), "BG": (32.5, 33.5),
            },
            "10": {
                "BRA": (38.0, 39.0), "BRB": (38.0, 39.0), "BRC": (38.5, 39.5),
                "BRD": (38.5, 39.5), "BRE": (38.5, 39.5), "BRF": (33.0, 34.0), "BG": (32.5, 33.5),
            },
            "10 ADICIONAL": {
                "BRA": (38.0, 39.0), "BRB": (38.0, 39.0), "BRC": (38.5, 39.5),
                "BRD": (38.5, 39.5), "BRE": (38.5, 39.5), "BRF": (33.0, 34.0), "BG": (32.5, 33.5),
            },
            "15": {
                "BRA": (36.0, 37.0), "BRB": (36.0, 37.0), "BRC": (36.5, 37.5),
                "BRD": (36.5, 37.5), "BRE": (38.5, 39.5), "BRF": (33.0, 34.0), "BG": (32.5, 33.5),
            },
            "15 ADICIONAL": {
                "BRA": (36.0, 37.0), "BRB": (36.0, 37.0), "BRC": (36.5, 37.5),
                "BRD": (36.5, 37.5), "BRE": (38.5, 39.5), "BRF": (33.0, 34.0), "BG": (32.5, 33.5),
            },
            "20": {
                "BRA": (34.5, 35.5), "BRB": (34.5, 35.5), "BRC": (35.0, 36.0),
                "BRD": (35.0, 36.0), "BRE": (38.5, 39.5), "BRF": (33.0, 34.0), "BG": (32.5, 33.5),
            },
            "21": {
                "BRE": (36.0, 37.0),
            },
            "25": {
                "BRA": (31.5, 32.5), "BRB": (31.5, 32.5), "BRC": (32.0, 33.0),
                "BRD": (32.0, 33.0), "BRE": (36.0, 37.0), "BRF": (33.0, 34.0), "BG": (32.5, 33.5),
            },
            "30": {
                "BRA": (29.5, 30.5), "BRB": (29.5, 30.5), "BRC": (30.0, 31.0),
                "BRD": (30.0, 31.0), "BRE": (36.0, 37.0), "BRF": (33.0, 34.0), "BG": (32.5, 33.5),
            },
            "31": {
                "BRE": (33.5, 34.5),
            },
            "35": {
                "BRA": (28.0, 29.0), "BRB": (28.0, 29.0), "BRC": (28.5, 29.5),
                "BRD": (28.5, 29.5), "BRE": (33.5, 34.5), "BRF": (33.0, 34.0), "BG": (20.5, 21.5),
            },
            "39.9": {
                "BRE": (33.5, 34.5),
            },
            "40": {
                "BRA": (27.5, 28.5), "BRB": (27.5, 28.5), "BRC": (28.0, 29.0),
                "BRD": (28.0, 29.0), "BRE": (30.5, 31.5), "BRF": (33.0, 34.0), "BG": (20.5, 21.5),
            },
            "45": {
                "BRA": (27.5, 28.5), "BRB": (27.5, 28.5), "BRC": (28.0, 29.0),
                "BRD": (28.0, 29.0), "BRE": (30.5, 31.5), "BRF": (33.0, 34.0), "BG": (20.5, 21.5),
            },
            "50": {
                "BRA": (27.5, 28.5), "BRB": (27.5, 28.5), "BRC": (28.0, 29.0),
                "BRD": (28.0, 29.0), "BRE": (30.5, 31.5), "BRF": (33.0, 34.0), "BG": (20.5, 21.5),
            },
            "55": {
                "BRA": (27.5, 28.5), "BRB": (27.5, 28.5), "BRC": (28.0, 29.0),
                "BRD": (28.0, 29.0), "BRE": (30.5, 31.5), "BRF": (33.0, 34.0), "BG": (20.5, 21.5),
            },
            "60": {
                "BRA": (27.5, 28.5), "BRB": (27.5, 28.5), "BRC": (28.0, 29.0),
                "BRD": (28.0, 29.0), "BRE": (30.5, 31.5), "BRF": (33.0, 34.0), "BG": (20.5, 21.5),
            },
            "SIN %": {
                "BRA": 27.5, "BRB": 27.5, "BRC": 28.0,
                "BRD": 28.0, "BRE": 28.5, "BRF": 33.0, "BG": 20.5
            }
        }

# Marcas que se validan por tramos de descuento: si el % de la estrategia no tiene fila propia, se usa la fila de la tabla
# con el mayor % que no lo supere. BrandE: según los tramos de descuento de la tabla (cada tramo tiene su propio rango de margen).
MARCAS_POR_TRAMOS = {"BRE"}

# La fila FULL PRICE del informe de estrategias suma todas las marcas (no trae prefijo de marca): se valida con el rango
# de FULL PRICE de BRA, BRB, BRC y BRD.
RANGO_FULL_PRICE_SIN_MARCA = (41.5, 42.5)

# Identificación de la marca de una estrategia (ver marca_de_codigo):
# - Letras con las que empieza un código y que son de otra marca de NOMBRES_MARCAS (p. ej. "BE-4946" es de BrandE).
EQUIVALENCIAS_PREFIJOS = {"BE": "BRE"}
# - Si el código no empieza por ninguna marca (p. ej. "T-1867"), se usa el texto de la estrategia: las de BrandB
#   empiezan por "T-" o "TF-".
MARCA_POR_TEXTO_ESTRATEGIA = {"BRB": r"^\s*TF?\s*-"}

# ---CORREOS-----------------------------------------------------------------------------------------------------------------
# MODO_PRUEBA = True: todos los correos van a los destinatarios de prueba. False: van a los de producción.
MODO_PRUEBA = False

# Destinatarios de producción
CORREOS_BRAND_E_F_PRODUCCION = ["manager1@example.com", "analyst1@example.com", "analyst2@example.com", "controller1@example.com"]
CORREOS_POR_MARCAS_PRODUCCION = {
    "BRA":["brand-a-team@example.com", "analyst1@example.com", "controller1@example.com"],
    "BRB":["brand-b-team@example.com", "analyst1@example.com", "controller1@example.com"],
    "BRC":["brand-c-team@example.com", "analyst1@example.com", "controller1@example.com"],
    "BRD":["brand-d-team@example.com", "analyst1@example.com", "controller1@example.com"],
    "BRE":CORREOS_BRAND_E_F_PRODUCCION,
    "BRF":CORREOS_BRAND_E_F_PRODUCCION,
    "BG":["brand-g-team@example.com", "analyst1@example.com", "controller1@example.com"]
}

# Destinatarios de prueba
CORREOS_BRAND_E_F_PRUEBA = ["user@example.com"]
CORREOS_POR_MARCAS_PRUEBA = {
    "BRA":["user@example.com"],
    "BRB":["user@example.com"],
    "BRC":["user@example.com"],
    "BRD":["user@example.com"],
    "BRE":CORREOS_BRAND_E_F_PRUEBA,
    "BRF":CORREOS_BRAND_E_F_PRUEBA,
    "BG":["user@example.com"]
}

CORREOS_POR_MARCAS = CORREOS_POR_MARCAS_PRUEBA if MODO_PRUEBA else CORREOS_POR_MARCAS_PRODUCCION

NOMBRES_MARCAS = {
    "BRA":"BrandA",
    "BRB":"BrandB",
    "BRC":"BrandC",
    "BRD":"BrandD",
    "BRE":"BrandE",
    "BRF":"BrandF",
    "BG":"BrandG",
    "BRH": "BrandH",
    "BRHT": "BrandH"
}
# ---RUTAS-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

BASE_DIR = Path(__file__).resolve().parent.parent

SERVIDOR_POWERBI = os.environ.get("REPORT_SERVER_URL", "https://reports.example.com")
RUTA_INFORME_POWERBI = os.environ.get("REPORT_PATH", "/Power BI/Finance/FRANCHISE MARGIN DASHBOARD")

RUTA_INPUT = str(BASE_DIR / "input")
RUTA_OUTPUT = str(BASE_DIR / "output")
RUTA_ESTRATEGIAS_SIN_MARCA = RUTA_OUTPUT + r"\ESTRATEGIAS SIN MARCA IDENTIFICADA.xlsx"
LOGS_FOLDER_PATH = str(BASE_DIR / "logs")
RUTA_ESTRATEGIAS_COMERCIALES = str(BASE_DIR / "docs" / "ESTRATEGIAS COMERCIALES")
RUTA_RANGOS_DE_DESCUENTOS = str(BASE_DIR / "docs" / "RANGO DE DESCUENTOS")
RUTA_MARGEN_FRANQUICIAS_PB = f"{SERVIDOR_POWERBI}/reports/powerbi{quote(RUTA_INFORME_POWERBI)}"
RUTA_INFORME_MARGEN_FRANQUICIAS = RUTA_INPUT + r"\MARGEN FRANQUICIAS POR TIENDA.xlsx"
RUTA_INFORME_RESUMEN_ESTRATEGIAS_COMERCIALES = RUTA_INPUT + r"\RESUMEN ESTRATEGIAS COMERCIALES.xlsx"
RUTA_INFORME_VALORES_POR_RANGO_DE_DESCUENTOS = RUTA_INPUT + r"\INFORME VALORES POR RANGO DE DESCUENTOS.xlsx"
RUTA_INFORME_DESCUENTOS_MANUALES = RUTA_INPUT + r"\INFORME DESCUENTOS MANUALES.xlsx"
CARPETA_MARGEN_FRANQUICIAS_POR_TIENDA = str(BASE_DIR / "docs" / "MARGEN FRANQUICIAS POR TIENDA")
RUTA_PLANTILLAS_POWERBI = str(BASE_DIR / "src" / "exportaciones_powerbi.json")
# Archivo donde se guarda cada informe del tablero (claves de exportaciones_powerbi.json, en orden de descarga)
INFORMES_POWERBI = {
    "margen_franquicias": RUTA_INFORME_MARGEN_FRANQUICIAS,
    "resumen_estrategias": RUTA_INFORME_RESUMEN_ESTRATEGIAS_COMERCIALES,
    "valores_por_rango": RUTA_INFORME_VALORES_POR_RANGO_DE_DESCUENTOS,
    "descuentos_manuales": RUTA_INFORME_DESCUENTOS_MANUALES,
}
# Si el tablero no puede exportar un informe completo, se reintenta sin estas columnas (QueryName de la plantilla).
# DESCUENTOS MANUALES: la medida "% Descuento" falla con división por cero cuando una tienda tiene FACTURACIÓN SELL-OUT
# SIN IVA en 0, y el flujo solo usa TIENDA, UNIDADES y FACTURACIÓN SELL-OUT NETA de ese informe.
COLUMNAS_PRESCINDIBLES_POWERBI = {
    "descuentos_manuales": ["Medidas.% Descuento"],
}

# ---CLASES/FUNCIONES-----------------------------

def open_app(exe_path, subprocess_exe, window_title=None, maximize=True):
    import time, subprocess

    try:
        subprocess.Popen(exe_path)
        while not verify_process_running(subprocess_exe):
            print(f"Waiting for the App...")
            time.sleep(0.1)
        if maximize:
            get_window_by_title(window_title)
    except Exception as e:
        print(f"Error al abrir la aplicación: {e}")

def get_window_by_title(window_title, exact_match=False, print_available_windows=True):
    import win32gui, win32con

    found_windows = []
    total_windows = []
    def enum_windows(window, _):
        title = win32gui.GetWindowText(window)
        total_windows.append((window, title))
        if exact_match:
            if title == window_title:
                found_windows.append((window, title))
        else:
            if window_title.lower() in title.lower():
                found_windows.append((window, title))
    win32gui.EnumWindows(enum_windows, None)
    if found_windows:
        print("Found windows:")
        for window, title in found_windows:
            print(f"{title}")
        window_handler = found_windows[0][0]
        title_text = found_windows[0][1]
        win32gui.ShowWindow(window_handler, win32con.SW_RESTORE)
        win32gui.MoveWindow(window_handler, 0, 0, 500, 500, True)
        win32gui.ShowWindow(window_handler, win32con.SW_MAXIMIZE)
        return window_handler, title_text
    else:
        print(f"No window found with title: {window_title}")
        try:
            if print_available_windows:
                print(f"\nAvailable windows:")
                for _, title in total_windows:
                    print(f"- {title}")
            raise Exception
        except UnicodeEncodeError:
            print("Some window titles contain special characters")
        return None

def clean_folder(folder_path):
    import os

    os.makedirs(folder_path, exist_ok=True)
    files = [file for file in os.listdir(folder_path) if os.path.isfile(os.path.join(folder_path, file))]
    if files:
        print(f"Cleaning folder; {os.path.basename(folder_path)}...")
        for file in files:
            os.remove(rf"{folder_path}\{file}")
    else:
        print(f"Folder {os.path.basename(folder_path)} is already empty...")

def cerrar_instancias_excel():
    import psutil

    for proceso in psutil.process_iter(['name']):
        try:
            if proceso.info['name'] == 'EXCEL.EXE':
                proceso.kill()
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            pass

def verify_process_running(process_name):
    import psutil

    for process in psutil.process_iter(['name']):
        if process.info['name'] and process.info['name'].lower() == process_name.lower():
            return True
    return False

def send_mail(rutas_archivos, asunto, cuerpo, destinatarios):
    import win32com.client

    # generar ruta de archivo a enviar...
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)
        for ruta in rutas_archivos:
            mail.Attachments.Add(ruta)
        mail.Subject = asunto
        mail.HTMLBody = cuerpo
        correos_convertidos_str = "; ".join(destinatarios)
        mail.To = correos_convertidos_str
        mail.Send()
    except Exception as e:
        print(f"❌  {e}")

def kill_process(process):
    import psutil

    found = False
    for proc in psutil.process_iter(['pid', 'name', 'cmdline']):
        try:
            name = proc.info.get('name', '')
            cmdline = proc.info.get('cmdline', [])
            if process.lower() in name.lower() or (cmdline and any(process.lower() in arg.lower() for arg in cmdline)):
                print(f"Stopping process: {proc.info['name']} (PID: {proc.pid})")
                proc.terminate()
                try:
                    proc.wait(timeout=3)
                except psutil.TimeoutExpired:
                    proc.kill()
                found = True
        except (psutil.NoSuchProcess, psutil.AccessDenied, psutil.ZombieProcess):
            continue
    return found

def fecahas_margenes_franquicias():
    import tkinter as tk
    from tkinter import ttk
    from tkcalendar import DateEntry


    fechas = {}
    try:
        def confirmar():
            fechas["inicio"] = fecha_inicio.get_date().strftime("%d/%m/%Y")
            fechas["fin"] = fecha_fin.get_date().strftime("%d/%m/%Y")
            ventana.destroy()
            # print(f"Fecha Inicio: {fechas["inicio"]}\nFecha Fin: {fechas["fin"]}")

        ventana = tk.Tk()
        ventana.geometry("370x190")
        ventana.config(bg="#586AE8")
        tk.Wm.wm_title(ventana, "Margen Franquicias")
        titulo = tk.Label(
            ventana, 
            text="Inserte las fechas correspondientes",
            bg=ventana["bg"],
            fg="#ffffff",
            font=("Arial Rounded MT Bold", 15, "bold"),
            wraplength=340
            ).pack(pady=(5,3))

        separador = ttk.Separator(ventana, orient="horizontal")
        separador.pack(fill="x", padx=30, pady=1)

        frame_fechas = tk.Frame(
            ventana,
            bg=ventana["bg"])
        frame_fechas.pack(pady=10)

        tk.Label(
            frame_fechas,
            text="Fecha Inicio",
            bg="#586AE8",
            fg="#ffffff",
            font=("Arial Rounded MT Bold", 10, "bold")
            ).grid(row=0, column=0, padx=10, pady=5)

        fecha_inicio = DateEntry(
            frame_fechas,
            width=10,
            font=("Segoe UI", 8),
            justify="center",
            date_pattern="dd/mm/yyyy"
            )
        fecha_inicio.grid(row=1, column=0, padx=30)

        tk.Label(frame_fechas,
                text="Fecha Fin",
                bg=ventana["bg"],
                fg="#ffffff",
                font=("Arial Rounded MT Bold", 10, "bold")
                ).grid(row=0, column=1, padx=10)

        fecha_fin = DateEntry(
            frame_fechas,
            width=10,
            font=("Segoe UI", 8),
            justify="center",
            date_pattern="dd/mm/yyyy"
            )
        fecha_fin.grid(row=1, column=1, padx=30)

        frame_btn = tk.Frame(ventana)
        frame_btn.pack(pady=5)

        btn_confirmar = tk.Button(
            frame_btn,
            text="Confirmar",
            width=13,
            command=confirmar
        )
        btn_confirmar.pack()
        ventana.mainloop()
        return fechas["inicio"], fechas["fin"]
    except Exception as e:
        print(f"❌  {e}")

class AutenticacionWindows:
    '''
    Autenticación integrada de Windows (NTLM/Negotiate) para requests, con el usuario que tiene la sesión abierta en el PC
    (lo mismo que hace Edge al abrir el tablero). Usa SSPI de pywin32: no pide ni guarda contraseñas.
    '''
    def __call__(self, peticion):
        peticion.register_hook("response", self._responder_reto)
        return peticion

    def _responder_reto(self, respuesta, **kwargs):
        import base64, sspi
        from urllib.parse import urlparse

        if respuesta.status_code != 401 or "Authorization" in respuesta.request.headers:
            return respuesta
        ofrecidos = respuesta.headers.get("WWW-Authenticate", "")
        esquema = next((e for e in ("Negotiate", "NTLM") if e.lower() in ofrecidos.lower()), None)
        if esquema is None:
            return respuesta
        cliente = sspi.ClientAuth(esquema, targetspn=f"HTTP/{urlparse(respuesta.url).hostname}")
        _, token = cliente.authorize(None)
        for _ in range(3):
            # El saludo NTLM debe ir por la misma conexión: se libera la anterior y se reenvía la petición con el token
            respuesta.content
            respuesta.raw.release_conn()
            reintento = respuesta.request.copy()
            reintento.headers["Authorization"] = f"{esquema} {base64.b64encode(token[0].Buffer).decode()}"
            nueva = respuesta.connection.send(reintento, **kwargs)
            nueva.history.append(respuesta)
            reto = next((parte.strip()[len(esquema):].strip() for parte in nueva.headers.get("WWW-Authenticate", "").split(",")
                        if parte.strip().startswith(esquema)), "")
            if nueva.status_code != 401 or not reto:
                return nueva
            _, token = cliente.authorize(base64.b64decode(reto))
            respuesta = nueva
        return respuesta

def detalle_error_powerbi(sesion, id_informe, cuerpo, respuesta):
    '''
    Explica por qué falló una exportación. El error de "Exportar datos" casi nunca dice la causa, así que se ejecuta la
    misma consulta del visual (querydata), que sí devuelve el error real (p. ej. una división por cero en una medida).
    '''
    import copy, json

    try:
        detalle = "; ".join(respuesta.json()["error"].get("details") or []) or respuesta.text[:300]
    except Exception:
        return respuesta.text[:300]

    def buscar_detalles(nodo):
        if isinstance(nodo, dict):
            for clave, valor in nodo.items():
                if clave == "details" and isinstance(valor, str):
                    yield valor
                else:
                    yield from buscar_detalles(valor)
        elif isinstance(nodo, list):
            for valor in nodo:
                yield from buscar_detalles(valor)

    try:
        consulta = copy.deepcopy(cuerpo["executeSemanticQueryRequest"])
        for query in consulta["queries"]:
            query["Query"]["Commands"] = [c for c in query["Query"]["Commands"] if "SemanticQueryDataShapeCommand" in c]
            query["QueryId"] = ""
        datos = sesion.post(f"{SERVIDOR_POWERBI}/powerbi/api/explore/reports/{id_informe}/querydata", params={"synchronous": "true"},
                            json=consulta, timeout=600).json()
        causa = next(buscar_detalles(datos), None)
        if causa:
            return f"{causa} (detalle del servidor: {detalle})"
    except Exception:
        pass
    return detalle

def quitar_columnas_exportacion(cuerpo, quitar):
    '''
    Devuelve una copia de la petición "Exportar datos" sin las columnas indicadas (QueryName) y los encabezados quitados.
    Ajusta la consulta, sus proyecciones, el orden de las columnas del archivo y el orden de las filas.
    '''
    import copy

    cuerpo = copy.deepcopy(cuerpo)
    comandos = cuerpo["executeSemanticQueryRequest"]["queries"][0]["Query"]["Commands"]
    consulta = next(c["SemanticQueryDataShapeCommand"] for c in comandos if "SemanticQueryDataShapeCommand" in c)
    exportacion = next(c["ExportDataCommand"] for c in comandos if "ExportDataCommand" in c)

    seleccion = consulta["Query"]["Select"]
    conservar = [i for i, columna in enumerate(seleccion) if columna["Name"] not in quitar]
    if len(conservar) == len(seleccion):
        raise ValueError(f"la petición no tiene las columnas {quitar}")
    nuevo_indice = {viejo: nuevo for nuevo, viejo in enumerate(conservar)}
    consulta["Query"]["Select"] = [seleccion[i] for i in conservar]
    for agrupacion in consulta["Binding"]["Primary"]["Groupings"]:
        agrupacion["Projections"] = [nuevo_indice[p] for p in agrupacion["Projections"] if p in nuevo_indice]
    propiedades_quitadas = {nombre.split(".", 1)[-1] for nombre in quitar}
    orden_filas = [o for o in consulta["Query"].get("OrderBy", []) if o["Expression"].get("Measure", {}).get("Property") not in propiedades_quitadas]
    if orden_filas:
        consulta["Query"]["OrderBy"] = orden_filas
    else:
        consulta["Query"].pop("OrderBy", None)

    columnas = exportacion["Columns"]
    encabezados_quitados = [columna["Name"] for columna in columnas if columna["QueryName"] in quitar]
    conservar_columnas = [i for i, columna in enumerate(columnas) if columna["QueryName"] not in quitar]
    indice_columnas = {viejo: nuevo for nuevo, viejo in enumerate(conservar_columnas)}
    exportacion["Columns"] = [columnas[i] for i in conservar_columnas]
    exportacion["Ordering"] = [indice_columnas[o] for o in exportacion["Ordering"] if o in indice_columnas]
    return cuerpo, encabezados_quitados

def descarga_de_informes(fecha_inicio, fecha_fin):
    '''
    Descarga por HTTP, sin navegador, los 4 informes del tablero MARGEN UTILIDAD FRANQUICIAS (Power BI Report Server).
    Cada informe es la misma petición "Exportar datos" que hace el tablero (POST .../export/xlsx), con los filtros que
    antes se elegían en pantalla (marcas BrandA, BrandC, BrandD, BrandE y BrandG; códigos IMP, REM, PRO, PRE y
    ONLINE en el informe 3) y el rango de fechas. El servidor devuelve el .xlsx y se guarda tal cual, igual que la
    descarga del navegador. Las peticiones están en exportaciones_powerbi.json; si cambian los visuales del tablero,
    se regeneran con tools/capturar_exportaciones_powerbi.py. Si el tablero no puede exportar un informe completo, se
    reintenta sin las columnas de COLUMNAS_PRESCINDIBLES_POWERBI.
    '''
    import json, uuid
    import requests
    from datetime import datetime, timedelta
    from urllib.parse import quote

    desde = datetime.strptime(fecha_inicio, "%d/%m/%Y")
    hasta = datetime.strptime(fecha_fin, "%d/%m/%Y") + timedelta(days=1)  # el tablero filtra "antes del día siguiente"
    reemplazos = {
        "__DESDE_ISO__": desde.strftime("%Y-%m-%d"),
        "__HASTA_ISO__": hasta.strftime("%Y-%m-%d"),
        "__DESDE__": desde.strftime("%d/%m/%Y"),
        "__HASTA__": hasta.strftime("%d/%m/%Y"),
    }
    with open(RUTA_PLANTILLAS_POWERBI, encoding="utf-8") as archivo:
        plantillas = json.load(archivo)["informes"]

    with requests.Session() as sesion:
        sesion.auth = AutenticacionWindows()
        sesion.headers.update({"Accept": "application/json, text/plain, */*", "X-PowerBI-ResourceKey": "any"})
        try:
            print("🔃 CONECTANDO CON EL TABLERO DE POWER BI...")
            informe = sesion.get(f"{SERVIDOR_POWERBI}/reports/api/v2.0/PowerBIReports(Path='{quote(RUTA_INFORME_POWERBI)}')", timeout=60)
            informe.raise_for_status()
            id_informe = informe.json()["Id"]
            modelo = sesion.get(f"{SERVIDOR_POWERBI}/powerbi/api/explore/reports/{id_informe}/modelsAndExploration", params={"preferReadOnlySession": "true"}, timeout=300)
            modelo.raise_for_status()
            id_modelo = modelo.json()["models"][0]["id"]
        except Exception as e:
            print("NO FUE POSIBLE CONECTARSE AL TABLERO DE POWER BI")
            print(f"❌  {e}")
            return

        def exportar(cuerpo):
            respuesta = sesion.post(f"{SERVIDOR_POWERBI}/powerbi/api/explore/reports/{id_informe}/export/xlsx", json=cuerpo,
                                    headers={"ActivityId": str(uuid.uuid4()), "RequestId": str(uuid.uuid4())}, timeout=600)
            if respuesta.status_code == 200 and respuesta.content.startswith(b"PK"):
                return respuesta, None
            return None, f"el servidor respondió {respuesta.status_code}: {detalle_error_powerbi(sesion, id_informe, cuerpo, respuesta)}"

        for numero, plantilla in enumerate(plantillas, start=1):
            ruta = INFORMES_POWERBI[plantilla["clave"]]
            try:
                texto = json.dumps(plantilla["cuerpo"], ensure_ascii=False)
                faltantes = [marcador for marcador in reemplazos if marcador not in texto]
                if faltantes:
                    raise ValueError(f"la plantilla no tiene los marcadores de fecha {faltantes}; regenérala con tools/capturar_exportaciones_powerbi.py")
                for marcador, valor in reemplazos.items():
                    texto = texto.replace(marcador, valor)
                cuerpo = json.loads(texto)
                cuerpo["executeSemanticQueryRequest"]["modelId"] = id_modelo

                print(f"⬇️ DESCARGANDO INFORME {numero}...")
                respuesta, error = exportar(cuerpo)
                if error:
                    prescindibles = COLUMNAS_PRESCINDIBLES_POWERBI.get(plantilla["clave"])
                    if not prescindibles:
                        raise RuntimeError(error)
                    cuerpo, encabezados = quitar_columnas_exportacion(cuerpo, prescindibles)
                    print(f"⚠️ EL TABLERO NO PUDO EXPORTAR EL INFORME {numero} COMPLETO: {error}")
                    print(f"🔃 SE REINTENTA SIN LA COLUMNA {', '.join(encabezados)} (EL FLUJO NO LA USA)...")
                    respuesta, error_reintento = exportar(cuerpo)
                    if error_reintento:
                        raise RuntimeError(f"{error} | sin {', '.join(encabezados)} tampoco: {error_reintento}")
                    print(f"⚠️ INFORME {numero} DESCARGADO SIN LA COLUMNA {', '.join(encabezados)}")
                print(f" INFORME {numero} DESCARGADO EXITOSAMENTE")
                print(f"🔃 GUARDANDO INFORME {numero} EN... {ruta}")
                with open(ruta, "wb") as archivo:
                    archivo.write(respuesta.content)
                print(f" INFORME {numero} GUARDADO EXITOSAMENTE")
            except Exception as e:
                print(f"NO SE PUDO DESCARGAR EL INFORME {numero} ({plantilla['visual']})")
                print(f"❌  {e}")

def obtener_categoria(estrategia_texto):
    import re

    texto = str(estrategia_texto).upper()

    match = re.search(r"(\d+(?:[.,]\d+)?)\s*%", texto)

    if not match:
        return "FULL PRICE" if texto.strip() == "FULL PRICE" else "SIN %"

    valor = float(match.group(1).replace(",", "."))
    numero = str(int(valor)) if valor.is_integer() else str(valor)

    if "ADICIONAL" in texto:
        return f"{numero} ADICIONAL"
    else:
        return numero

def marca_de_codigo(codigo, estrategia=""):
    '''
    Marca (clave de NOMBRES_MARCAS) de una estrategia según las letras con las que empieza su código, sin importar el
    separador: "BRB-1775" y "BRB.1873" -> BRB, "BG-1518" -> BG, "BE-4946" -> BRE (EQUIVALENCIAS_PREFIJOS).
    Si el código no empieza por una marca (p. ej. "T-1867"), se usa el texto de la estrategia (MARCA_POR_TEXTO_ESTRATEGIA).
    Devuelve None si no se puede identificar.
    '''
    import re

    coincidencia = re.match(r"\s*([A-Za-z]+)", str(codigo))
    letras = coincidencia.group(1).upper() if coincidencia else ""
    if letras in NOMBRES_MARCAS:
        return letras
    if letras in EQUIVALENCIAS_PREFIJOS:
        return EQUIVALENCIAS_PREFIJOS[letras]
    for prefijo in sorted(NOMBRES_MARCAS, key=len, reverse=True):  # p. ej. "BRBX" -> BRB, "BGX" -> BG
        if letras.startswith(prefijo):
            return prefijo
    for prefijo, patron in MARCA_POR_TEXTO_ESTRATEGIA.items():
        if re.match(patron, str(estrategia).upper()):
            return prefijo
    return None

def rango_esperado(prefijo, categoria):
    '''
    Rango de MARGEN FRANQUICIA que debe tener una estrategia según TABLA_RANGOS (o el mínimo, si es "SIN %").
    En las marcas de MARCAS_POR_TRAMOS (BrandE), un % sin fila propia toma la fila de la tabla con el mayor % que no lo
    supere: 22% usa la fila de 21%, 33% la de 31%, 70% la de 60% y 5 ADICIONAL la de 5%.
    Devuelve None si la tabla no tiene regla para esa marca y ese descuento.
    '''
    rango = TABLA_RANGOS.get(categoria, {}).get(prefijo)
    if rango is not None or prefijo not in MARCAS_POR_TRAMOS or categoria in ("FULL PRICE", "SIN %"):
        return rango
    porcentaje = float(categoria.split()[0])
    filas = sorted((float(clave), valores[prefijo]) for clave, valores in TABLA_RANGOS.items()
                   if clave not in ("FULL PRICE", "SIN %") and "ADICIONAL" not in clave and prefijo in valores)
    anteriores = [rango_fila for porcentaje_fila, rango_fila in filas if porcentaje_fila <= porcentaje]
    return anteriores[-1] if anteriores else TABLA_RANGOS["FULL PRICE"].get(prefijo)

def formatear_hoja(ws):
    from openpyxl.utils import get_column_letter
    from openpyxl.styles import Font, PatternFill

    fill_header = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    font_header = Font(color="FFFFFF", bold=True)

    for cell in ws[1]:
        cell.fill = fill_header
        cell.font = font_header

    ws.auto_filter.ref = ws.dimensions

    fill_alterno = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
    for fila in range(2, ws.max_row + 1):
        if fila % 2 == 0:
            for cell in ws[fila]:
                cell.fill = fill_alterno

    for columna in ws.columns:
        largo_max = max((len(str(c.value)) for c in columna if c.value is not None), default=10)
        letra = get_column_letter(columna[0].column)
        ws.column_dimensions[letra].width = largo_max + 3

        if columna[0].value in ("MARGEN FRANQUICIA", "Promedio de % Descuento"):
            for c in columna[1:]:
                c.number_format = '0.0%'

def margen_franquicias_por_tienda():
    import pandas as pd

    try:
        df = pd.read_excel(RUTA_INFORME_RESUMEN_ESTRATEGIAS_COMERCIALES, header = 2)
        print("SE ELIMINARON LAS 2 PRIMERAS FILAS DE RESUMEN DE ESTRATEGIAS COMERCIALES")
        df_venta = df[df['TIPO MOVIMIENTO'].str.strip() == 'VENTA'].copy()
        df_codigos = df_venta[df_venta['CÓDIGO'].isin(['PRE','REM','PRO','IMP','ONLINE'])].copy()
        df_venta = df_venta[~df_venta['CÓDIGO'].isin(['PRE','REM','PRO','IMP','ONLINE'])]
        df_venta = df_venta.drop(columns=["TIPO MOVIMIENTO"])

        df = pd.read_excel(RUTA_INFORME_MARGEN_FRANQUICIAS, header = 2)
        df = df.drop(columns= df.columns[-3:])
        df_menos_de_umbral = df[df['MARGEN FRANQUICIA'] < 0.27]

        df_por_marca_menor_umbral = {marca: grupo for marca, grupo in df_menos_de_umbral.groupby("TIPO TIENDA")}

        for marca, df_menor_umbral in df_por_marca_menor_umbral.items():
            nombre_marca = NOMBRES_MARCAS.get(marca, marca)

            ruta_archivo = rf"{CARPETA_MARGEN_FRANQUICIAS_POR_TIENDA}\MARGEN FRANQUICIA {nombre_marca}.xlsx"
            with pd.ExcelWriter(ruta_archivo, engine='openpyxl') as writer:
                df_menor_umbral.to_excel(writer, sheet_name= f'Margen Franquicia {nombre_marca}', index=False)
                formatear_hoja(writer.sheets[f"Margen Franquicia {nombre_marca}"])
        print(" MARGENDE FRANQUICIAS POR TIENDA GAURDADO EXITOSAMENTE")

        print("SE ELIMINAN LAS 2 PRIMERAS FILAS Y LAS 3 ULTIMAS COLUMNAS")
        with pd.ExcelWriter(rf"{RUTA_OUTPUT}\MARGEN FRANQUICIAS POR TIENDA.xlsx", engine= 'openpyxl') as writer:
            df_menos_de_umbral.to_excel(writer, sheet_name= 'Margen Franquicias', index=False)
            df_codigos.to_excel(writer, sheet_name= 'Descuentos Manuales', index=False)
            df_venta.to_excel(writer, sheet_name= 'Estrategias Comerciales', index=False)
            print('SE CREA LA HOJA Descuentos de Franquicias')
            formatear_hoja(writer.sheets['Margen Franquicias']), formatear_hoja(writer.sheets['Descuentos Manuales']), formatear_hoja(writer.sheets['Estrategias Comerciales'])
            print("SE APLICÓ EL FORMATO A LAS HOJAS DEL ARCHIVO")
    except Exception as e:
        print(f"❌  {e}")

def validacion_margen_franquicias():
    import pandas as pd
    try:
        df = pd.read_excel(RUTA_INFORME_RESUMEN_ESTRATEGIAS_COMERCIALES, header=2)
        df_venta = df[df['TIPO MOVIMIENTO'].str.strip() == 'VENTA'].copy()
        df_venta = df_venta[~df_venta['CÓDIGO'].isin(['PRE','REM','PRO','IMP','ONLINE'])]
        df_venta = df_venta.drop(columns=["TIPO MOVIMIENTO"])
        resultados = []
        for _, fila in df_venta.iterrows():
            codigo_completo = str(fila["CÓDIGO"]).strip()
            estrategia_texto = str(fila["ESTRATEGIA"]).strip()
            margen = round(fila["MARGEN FRANQUICIA"] * 100, 1)
            categoria = None

            if codigo_completo == "FULL PRICE":
                rango = RANGO_FULL_PRICE_SIN_MARCA
            else:
                prefijo = marca_de_codigo(codigo_completo, estrategia_texto)
                categoria = obtener_categoria(estrategia_texto)
                rango = rango_esperado(prefijo, categoria)

            if rango is None:
                resultados.append("NO CUMPLE CON LOS PARAMETROS")
            elif categoria == "SIN %":
                resultados.append("OK" if margen >= rango else "NO CUMPLE CON LOS PARAMETROS")
            elif rango[0] <= margen <= rango[1]:
                resultados.append("OK")
            else:
                resultados.append("NO CUMPLE CON LOS PARAMETROS")

        df_venta["VALIDACIÓN"] = resultados
        with pd.ExcelWriter(rf"{RUTA_OUTPUT}\RESUMEN ESTRATEGIAS COMERCIALES.xlsx", engine='openpyxl') as writer:
            df_venta.to_excel(writer, sheet_name="Estrategias Comerciales", index=False)
            formatear_hoja(writer.sheets["Estrategias Comerciales"])
    
    except Exception as e:
        print(f"❌  {e}")

def separar_por_marca():
    import os
    import pandas as pd
    try:
        df_validacion = pd.read_excel(rf"{RUTA_OUTPUT}\RESUMEN ESTRATEGIAS COMERCIALES.xlsx")
        if not os.path.exists(RUTA_INPUT):
            print("LA CARPETA ESTÁ VACIA")
            exit()
        archivos = os.listdir(RUTA_INPUT)
        if len(archivos) == 0:
            print("NO HAY ARCHIVOS EXISTENTES EN LA ARPETA")
            exit()
        if not os.path.isfile(RUTA_INFORME_RESUMEN_ESTRATEGIAS_COMERCIALES):
            print(f"NO SE ENCONTRÓ EL ARCHIVO {RUTA_INFORME_RESUMEN_ESTRATEGIAS_COMERCIALES} EN LA CARPETA")
            exit()

        df_sin_full_price = df_validacion[df_validacion["CÓDIGO"] != "FULL PRICE"].copy()
        # La marca sale de las letras con las que empieza el código, sin importar el separador, o del texto de la
        # estrategia (ver marca_de_codigo). El código original se conserva en los archivos y correos.
        df_sin_full_price["MARCA"] = [marca_de_codigo(codigo, estrategia) for codigo, estrategia in zip(df_sin_full_price["CÓDIGO"], df_sin_full_price["ESTRATEGIA"])]
        for codigo, marca in zip(df_sin_full_price["CÓDIGO"], df_sin_full_price["MARCA"]):
            if pd.notna(marca) and str(codigo).split("-")[0].strip() != marca:
                print(f"  CÓDIGO '{codigo}' ASIGNADO A {NOMBRES_MARCAS[marca]}")

        sin_marca = df_sin_full_price["MARCA"].isna()
        if sin_marca.any():
            with pd.ExcelWriter(RUTA_ESTRATEGIAS_SIN_MARCA, engine='openpyxl') as writer:
                df_sin_full_price[sin_marca].drop(columns=["MARCA"]).to_excel(writer, sheet_name="Sin marca", index=False)
                formatear_hoja(writer.sheets["Sin marca"])
            print(f"  ⚠️ {sin_marca.sum()} ESTRATEGIA(S) SIN MARCA IDENTIFICADA ({', '.join(df_sin_full_price.loc[sin_marca, 'CÓDIGO'].astype(str))}): "
                  f"NO ENTRAN EN NINGÚN CORREO. DETALLE EN {RUTA_ESTRATEGIAS_SIN_MARCA}")
        df_sin_full_price = df_sin_full_price[~sin_marca].copy()

        # Se agrupa por nombre de marca para que los prefijos de una misma marca (BRH y BRHT) queden en un solo archivo
        df_sin_full_price["MARCA"] = df_sin_full_price["MARCA"].map(NOMBRES_MARCAS)
        dfs_por_marca = {marca: grupo for marca, grupo in df_sin_full_price.groupby("MARCA")}

        for marca, df in dfs_por_marca.items():
            df = df.drop(columns=["MARCA"])
            nombre_marca = NOMBRES_MARCAS.get(marca, marca)
            ruta_archivo = rf"{RUTA_ESTRATEGIAS_COMERCIALES}\RESUMEN ESTRATEGIAS COMERCIALES {nombre_marca}.xlsx"
            with pd.ExcelWriter(ruta_archivo, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name="Estrategias Comerciales", index=False)
                formatear_hoja(writer.sheets['Estrategias Comerciales'])
        return dfs_por_marca
    except Exception as e:
        print(f"❌  {e}")

def filtrar_rango_de_descuento():
    import os
    import pandas as pd

    try:
        if not os.path.exists(RUTA_INPUT):
            print("LA CARPETA NO EXISTE")
            exit()
        archivos = os.listdir(RUTA_INPUT)
        if len(archivos) == 0:
            print("NO HAY ARCHIVOS EXISTENTES EN LA CARPETA")
            exit()
        if not os.path.isfile(RUTA_INFORME_VALORES_POR_RANGO_DE_DESCUENTOS):
            print(f"NO SE ENCONTRO EL ARCHIVO {RUTA_INFORME_VALORES_POR_RANGO_DE_DESCUENTOS} EN LA CARPETA")
            exit()

        df_descuentos_generales = pd.read_excel(RUTA_INFORME_VALORES_POR_RANGO_DE_DESCUENTOS, header=2)
        print("SE ELIMINARON LAS 2 PRIMERAS FILAS")
        df_rango_descuentos = df_descuentos_generales[df_descuentos_generales['RANGO DESCUENTO'] == r'50% - 99%'].copy()
        print(rf"SE FILTRÓ POR DESCUENTOS ENTRE EL 50% - 99%")

        df_rango_descuentos["MARCA"] = df_rango_descuentos["TIENDA"].str[:3]
        df_rango_descuentos.loc[df_rango_descuentos["MARCA"] == "OUT", "MARCA"] = "BRE"
        df_rango_descuentos.loc[df_rango_descuentos["MARCA"] == "BGX", "MARCA"] = "BG"

        dfs_por_marca_descuentos = {marca: grupo for marca, grupo in df_rango_descuentos.groupby("MARCA")}

        for marca, df in dfs_por_marca_descuentos.items():
            nombre_marca = NOMBRES_MARCAS.get(marca, marca)

            ruta_archivo = rf"{RUTA_RANGOS_DE_DESCUENTOS}\VALORES POR RANGO DE DESCUENTO {nombre_marca}.xlsx"
            with pd.ExcelWriter(ruta_archivo, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name=f"RANGO DESCUENTO {nombre_marca}", index=False)
                formatear_hoja(writer.sheets[f"RANGO DESCUENTO {nombre_marca}"])
        print(" VALORES POR RANGOS DE DESCUENTYOS GAURDADO EXITOSAMENTE")

        return dfs_por_marca_descuentos

    except Exception as e:
        print(f"❌  {e}")


def filtrar_y_enviar_por_marca(fecha_inicio, fecha_fin):
    import os
    import pathlib
    import pandas as pd
    try:
        OUTLOOK_PATH = r"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE"
        kill_process("OUTLOOK.EXE"), kill_process("ai.exe")
        open_app(OUTLOOK_PATH, "ai.exe", "Bandeja de entrada")

        with open(rf"{pathlib.Path(__file__).resolve().parent}\style.css", "r", encoding="utf-8") as archivo:
            estilos_css = archivo.read()
        
        if not os.path.exists(RUTA_INPUT):
            print("LA CARPETA NO EXISTE")
            exit()

        archivos = os.listdir(RUTA_INPUT)
        if len(archivos) == 0:
            print("NO HAY ARCHIVOS EXISTENTES EN LA CARPETA")
            exit()

        lista_margenes_brand_e = []
        lista_no_cumple_brand_e = []
        lista_descuentos_brand_e = []
        lista_estrategias_brand_e = []

        df_descuentos_manuales = pd.read_excel(rf"{RUTA_INPUT}\INFORME DESCUENTOS MANUALES.xlsx", header= 2)
        df_descuentos_manuales['MARCA'] = df_descuentos_manuales['TIENDA'].str[:3]
        df_descuentos_manuales.loc[df_descuentos_manuales["MARCA"] == "OUT", "MARCA"] = "BRE"
        df_descuentos_manuales.loc[df_descuentos_manuales["MARCA"] == "BGX", "MARCA"] = "BG"
        
        df_descuentos_manuales_por_marca = {marca: grupo for marca, grupo in df_descuentos_manuales.groupby("MARCA")}
        print(df_descuentos_manuales["MARCA"].unique())
        print(list(NOMBRES_MARCAS.keys()))

        totales_por_marca = {}
        for marca, df in df_descuentos_manuales_por_marca.items():
            total_unidades = df['UNIDADES'].astype(float).sum()
            total_facturacion = df["FACTURACIÓN SELL-OUT NETA"].astype(float).sum()
            totales_por_marca[marca] = {
                "unidades" : f"{total_unidades:,.0f}",
                "facturacion": f"{total_facturacion:,.0f}"
            }

        def construir_cuerpo(nombre_marca, df_margenes, df_no_cumple_estrategias, df_descuentos, totales):
            tabla_htm_margenes = df_margenes.to_html(index=False, formatters={"MARGEN FRANQUICIA": lambda x: f"{x*100:.1f}%"})
            tabla_html_estrategias = df_no_cumple_estrategias.to_html(index=False, formatters={"MARGEN FRANQUICIA": lambda x: f"{x*100:.1f}%"})
            tabla_html_descuentos = df_descuentos.to_html(index=False, formatters={"Promedio de % Descuento": lambda x: f"{x*100:.1f}%"})
            if str(nombre_marca).strip() == "BrandG":
                umbral_txt = "20%"
            elif str(nombre_marca).strip() == "BrandB":
                umbral_txt = "28%"
            else:
                umbral_txt = "27%"

            seccion_margen = ""
            if df_margenes.empty:
                seccion_margen = f"""
                            <h3>2. Tiendas con margen crítico</h3>
                             Todas las tiendas cumplen con el margen total mínimo garantizable del {umbral_txt}<br><br>
            """
            else:
                seccion_margen = f"""
                            <h3>2. Tiendas con margen crítico</h3>
                            {tabla_htm_margenes}<br>
                            Resultados que se encuentran por debajo de los niveles esperados. Se solicita validar las condiciones comerciales y/o descuentos aplicados que puedan estar explicando este comportamiento.<br><br>
            """

            seccion_estrategias = ""
            if df_no_cumple_estrategias.empty:
                seccion_estrategias = f"""
                            <h3>1. Estrategias comerciales por debajo del margen mínimo garantizable</h3>
                             Todas las tiendas cumplen con el margen total mínimo garantizable del {umbral_txt}<br><br>
            """
            else:
                seccion_estrategias = f"""
                            <h3>1. Estrategias comerciales por debajo del margen mínimo garantizable</h3>
                            Se identifican las siguientes estrategias comerciales con un porcentaje inferior al {umbral_txt} establecido como margen mínimo garantizable:<br>
                            {tabla_html_estrategias}<br>
                            Estos resultados requieren especial atención, dado que impactan directamente la rentabilidad esperada de la operación de franquicias.<br><br>
            """

            seccion_descuentos = ""
            if df_descuentos.empty:
                seccion_descuentos = f"""
                            <h3>3. Impacto de descuentos manuales</h3>
                            Todas las tiendas cumplen con el margen total mínimo de Descuentos Manuales<br>
                            Durante el periodo analizado se registraron <b>{totales['unidades']}</b> unidades vendidas mediante descuentos manuales, por un valor de <b>${totales['facturacion']}</b> y no se evidencia un nivel relevante de utilización.<br><br>

                            Es importante considerar que la aplicación de descuentos manuales tiene un impacto directo sobre el margen de las franquicias, por lo que resulta relevante realizar seguimiento a su frecuencia, 
                            concentración y justificación comercial, especialmente en las tiendas que presentan los mayores niveles de descuento.<br>
            """
            else:
                seccion_descuentos = f"""
                            <h3>3. Impacto de descuentos manuales</h3>
                            Durante el periodo analizado se registraron <b>{totales['unidades']}</b> unidades vendidas mediante descuentos manuales, por un valor de <b>${totales['facturacion']}</b> evidenciando un nivel relevante de utilización.<br><br>
                            Las tiendas con mayores porcentajes de descuento aplicado sobre el P.V.P. fueron:<br>
                            {tabla_html_descuentos}<br>
                            Es importante considerar que la aplicación de descuentos manuales tiene un impacto directo sobre el margen de las franquicias, por lo que resulta relevante realizar seguimiento a su frecuencia, 
                            concentración y justificación comercial, especialmente en las tiendas que presentan los mayores niveles de descuento.<br>
            """

            cuerpo = f"""
                        <style>
                            {estilos_css}
                        </style>

                        Buenas tardes, <br>
                        Comparto para su revisión y seguimiento el reporte de Margen de Franquicias <b>{nombre_marca}</b> correspondiente al periodo del 
                        <b>{fecha_inicio}</b> al <b>{fecha_fin}</b>, adjunto encontrará margen por tienda, estrategias comerciales implementadas y descuentos manuales.<br><br>
                        <hr>
                        <h3 class="principales_hayazgos">Principales hallazgos</h3>
                        <hr>
                        {seccion_estrategias}
                        {seccion_margen}
                        {seccion_descuentos}
                        <h3>Seguimiento recomendado</h3>
                        Los resultados anteriores representan oportunidades de revisión para proteger el margen y fortalecer el control sobre las estrategias comerciales, 
                        priorizando aquellas tiendas y estrategias que presentan desviaciones significativas frente a los niveles esperados.<br><br>
                        <b>El detalle completo por tienda, estrategia comercial y descuentos aplicados se encuentra disponible en el siguiente tablero:</b>
                        <a href="{RUTA_MARGEN_FRANQUICIAS_PB}" target="_blank"><h4>Reporte Power BI – Margen Utilidad Franquicias</h4></A>
                        
                        <hr><br>
                    """
            return cuerpo

        def crear_adjunto(nombre_marca, df_estrategias, df_margenes, df_descuentos):
            ruta_adjunto = rf"{RUTA_OUTPUT}\MARGEN FRANQUICIAS {nombre_marca}.xlsx"
            with pd.ExcelWriter(ruta_adjunto, engine='openpyxl') as writer:
                df_estrategias.to_excel(writer, sheet_name="Estrategias Comerciales", index=False)
                formatear_hoja(writer.sheets["Estrategias Comerciales"])
                df_margenes.to_excel(writer, sheet_name="Margen Franquicias", index=False)
                formatear_hoja(writer.sheets["Margen Franquicias"])
                df_descuentos.to_excel(writer, sheet_name="Descuentos Manuales", index=False)
                formatear_hoja(writer.sheets["Descuentos Manuales"])
            return ruta_adjunto

        for marca in NOMBRES_MARCAS:
            if marca == "BRHT":
                continue
            nombre_marca = NOMBRES_MARCAS[marca]
            ruta_archivos_margenes = rf"{CARPETA_MARGEN_FRANQUICIAS_POR_TIENDA}\MARGEN FRANQUICIA {nombre_marca}.xlsx"
            ruta_archivos_estrategias = rf"{RUTA_ESTRATEGIAS_COMERCIALES}\RESUMEN ESTRATEGIAS COMERCIALES {nombre_marca}.xlsx"
            totales = totales_por_marca.get(marca,{"unidades": "0", "facturacion": "0"})
            ruta_archivos_descuentos = rf"{RUTA_RANGOS_DE_DESCUENTOS}\VALORES POR RANGO DE DESCUENTO {nombre_marca}.xlsx"
            
            if not os.path.isfile(ruta_archivos_estrategias):
                print(f"  NO SE ENCONTRÓ EL ARCHIVO DE ESTRATEGIAS COMERCIALES {nombre_marca}, LA MARCA CUMPLIÓ CON LOS PARAMETROS")
                df_estrategias = pd.DataFrame()
                df_no_cumple_estrategias = pd.DataFrame()
            else:
                df_estrategias = pd.read_excel(ruta_archivos_estrategias)
                df_no_cumple_estrategias = df_estrategias[df_estrategias["VALIDACIÓN"] == "NO CUMPLE CON LOS PARAMETROS"]

            if not os.path.isfile(ruta_archivos_margenes):
                print(f"  NO SE ENCONTRÓ EL ARCHIVO DE MARGEN FRANQUICIAS {nombre_marca}, SE CONSIDERA CUMPLIDO")
                df_margenes = pd.DataFrame()
            else:
                df_margenes = pd.read_excel(ruta_archivos_margenes)
                df_margenes = df_margenes[["MARCA", "TIENDA", "MARGEN FRANQUICIA"]].copy()
                df_margenes["MARCA"] = df_margenes["MARCA"].map(lambda x: NOMBRES_MARCAS.get(str(x).strip(), str(x).strip()))

            if not os.path.isfile(ruta_archivos_descuentos):
                print(f"  NO SE ENCONTRÓ EL ARCHIVO DE DESCUENTOS MANUALES {nombre_marca}, SE CONSIDERA CUMPLIDO")
                df_descuentos = pd.DataFrame()
            else:
                df_descuentos = pd.read_excel(ruta_archivos_descuentos)
                df_descuentos = df_descuentos[["TIENDA", "Promedio de % Descuento"]].copy()

            df_no_cumple_estrategias.insert(0, "MARCA", nombre_marca)
            df_descuentos.insert(0, "MARCA", nombre_marca)
            df_estrategias.insert(0, "MARCA", nombre_marca)

            if marca in ("BRE", "BRF", "BRH"):
                lista_margenes_brand_e.append(df_margenes)
                lista_no_cumple_brand_e.append(df_no_cumple_estrategias)
                lista_descuentos_brand_e.append(df_descuentos)
                lista_estrategias_brand_e.append(df_estrategias)
                print(f"REGISTROS DE {nombre_marca} ACUMULADOS PARA EL CORREO UNIFICADO BrandE")
                continue

            cuerpo = construir_cuerpo(nombre_marca, df_margenes, df_no_cumple_estrategias, df_descuentos, totales)

            rutas_adjuntos = [crear_adjunto(nombre_marca, df_estrategias, df_margenes, df_descuentos)]

            destinatarios = CORREOS_POR_MARCAS.get(marca)
            if destinatarios:
                send_mail(
                    rutas_archivos=rutas_adjuntos,
                    asunto=f"MARGEN FRANQUICIAS - {nombre_marca} - SEMANA DEL {fecha_inicio} AL {fecha_fin}",
                    cuerpo= cuerpo,
                    destinatarios=destinatarios
                )
                print(f"CORREO DE {nombre_marca} ENVIADO CON EXITO")

        if lista_estrategias_brand_e or lista_margenes_brand_e or lista_descuentos_brand_e:
            df_margenes_brand_e = pd.concat(lista_margenes_brand_e, ignore_index=True) if lista_margenes_brand_e else pd.DataFrame()
            df_no_cumple_brand_e = pd.concat(lista_no_cumple_brand_e, ignore_index=True) if lista_no_cumple_brand_e else pd.DataFrame()
            df_descuentos_brand_e = pd.concat(lista_descuentos_brand_e, ignore_index=True) if lista_descuentos_brand_e else pd.DataFrame()

            total_unidades_brand_e = 0
            total_facturacion_brand_e = 0
            hay_totales_grupo = False
            for marca_grupo in ("BRE", "BRF", "BRH"):
                totales_marca = totales_por_marca.get(marca_grupo)
                if totales_marca:
                    total_unidades_brand_e += float(totales_marca["unidades"].replace(",", ""))
                    total_facturacion_brand_e += float(totales_marca["facturacion"].replace(",", ""))
                    hay_totales_grupo = True
            if hay_totales_grupo:
                totales_grupo = {"unidades": f"{total_unidades_brand_e:,.0f}", "facturacion": f"{total_facturacion_brand_e:,.0f}"}
            else:
                totales_grupo = {"unidades": "0", "facturacion": "0"}

            df_estrategias_brand_e = pd.concat(lista_estrategias_brand_e, ignore_index=True) if lista_estrategias_brand_e else pd.DataFrame()
            rutas_adjuntos = [crear_adjunto("BrandE", df_estrategias_brand_e, df_margenes_brand_e, df_descuentos_brand_e)]
            print(" ARCHIVO MARGEN FRANQUICIAS BrandE CREADO PARA ADJUNTAR")

            cuerpo = construir_cuerpo("BrandE", df_margenes_brand_e, df_no_cumple_brand_e, df_descuentos_brand_e, totales_grupo)

            destinatarios = CORREOS_POR_MARCAS.get("BRE")
            if destinatarios:
                send_mail(
                    rutas_archivos=rutas_adjuntos,
                    asunto=f"MARGEN FRANQUICIAS - BrandE - SEMANA DEL {fecha_inicio} AL {fecha_fin}",
                    cuerpo=cuerpo,
                    destinatarios=destinatarios
                )
                print("CORREO UNIFICADO BrandE (BrandE + BrandF + BrandH) ENVIADO CON EXITO")

    except Exception as e:
        print(f"❌  {e}")

# ---FLUJO PRINCIPAL------------------------------ df_validaacion es el df_venta con filtro de esta funcion 

def main():
    try:
        fecha_inicio = None
        fecha_fin = None
        if OBTENER_FECHAS:
            cerrar_instancias_excel()
            print("Limpiando Carpetas...")
            clean_folder(RUTA_INPUT), clean_folder(RUTA_OUTPUT), clean_folder(RUTA_ESTRATEGIAS_COMERCIALES), clean_folder(RUTA_RANGOS_DE_DESCUENTOS), clean_folder(CARPETA_MARGEN_FRANQUICIAS_POR_TIENDA)
            print("Carpetas limpias")
            print("Selecionnando Fechas...")
            fecha_inicio, fecha_fin = fecahas_margenes_franquicias()
            print(f"FECHAS SELECCIONADAS\nFecha Inicio: {fecha_inicio}\nFecha Fin: {fecha_fin}")
        if DESCARGA_INFORMES_POWERBI:
            if fecha_inicio is None:
                print("  ACTIVA OBTENER_FECHAS_MARGENES_FRANQUICIAS PARA OBTENER LAS FECHAS")
                return
            descarga_de_informes(fecha_inicio, fecha_fin)
        if MARGEN_FRANQUICIAS_POR_TIENDA:
            cerrar_instancias_excel()
            margen_franquicias_por_tienda()
        if VALIDACION_MARGEN_FRANQUICIAS:
            validacion_margen_franquicias()
        if FILTRAR_RANGOS_DE_DESCUENTOS:
            filtrar_rango_de_descuento()
        if ENVIAR_CORREOS:
            if fecha_inicio is None:
                print("  ACTIVA OBTENER_FECHAS_MARGENES_FRANQUICIAS PARA OBTENER LAS FECHAS")
                return
            print(f"MODO {'PRUEBA' if MODO_PRUEBA else 'PRODUCCIÓN'}: LOS CORREOS SE ENVÍAN A LOS DESTINATARIOS DE {'PRUEBA' if MODO_PRUEBA else 'PRODUCCIÓN'}")
            separar_por_marca()
            filtrar_y_enviar_por_marca(fecha_inicio, fecha_fin)
    except Exception as e:
        print(f"Ocurrió un error en el flujo principal: {e}")

if __name__ == "__main__":
    main()