"""
Regenera src/exportaciones_powerbi.json: las peticiones "Exportar datos" que src/main.py envía por HTTP al tablero
MARGEN UTILIDAD FRANQUICIAS (Power BI Report Server).

Solo hace falta correrlo si cambian los visuales del tablero (columnas, filtros, títulos). Abre Edge, hace en pantalla
los mismos pasos que hacía antes el bot (marcas, fechas, códigos IMP/REM/PRO/PRE/ONLINE y "Exportar datos" en los 4
visuales), intercepta el cuerpo de cada petición POST .../export/xlsx y lo guarda como plantilla, cambiando las fechas
por marcadores (__DESDE_ISO__, __HASTA_ISO__, __DESDE__, __HASTA__) que main.py reemplaza en cada ejecución.

Uso:  python tools/capturar_exportaciones_powerbi.py [--fecha-inicio dd/mm/aaaa] [--fecha-fin dd/mm/aaaa]
      (sin fechas usa el mes anterior completo; deben ser fechas con datos en el tablero)
"""
import argparse
import json
import os
from datetime import date, datetime, timedelta
from pathlib import Path

URL_TABLERO = os.environ.get("REPORT_SERVER_URL", "https://reports.example.com") + "/reports/powerbi/Power%20BI/Finance/FRANCHISE%20MARGIN%20DASHBOARD"
RUTA_PLANTILLAS = Path(__file__).resolve().parents[1] / "src" / "exportaciones_powerbi.json"
INFORMES = [
    ("margen_franquicias", "MARGEN FRANQUICIAS POR TIENDA"),
    ("resumen_estrategias", "RESÚMEN ESTRATEGIAS COMERCIALES"),
    ("valores_por_rango", "VALORES POR RANGO DE DESCUENTOS"),
    ("descuentos_manuales", "DESCUENTOS MANUALES"),
]


def capturar(fecha_inicio, fecha_fin):
    from playwright.sync_api import sync_playwright

    cuerpos = []

    def exportar(page, iframe, girar_antes=False):
        # Intercepta la petición de exportación (se guarda aunque el servidor responda con error)
        if girar_antes:
            page.mouse.wheel(0, 100)
        with page.expect_request(lambda r: r.method == "POST" and "/export/xlsx" in r.url, timeout=120000) as peticion:
            iframe.get_by_test_id("export-btn").wait_for(state="visible")
            iframe.get_by_test_id("export-btn").click()
        cuerpos.append(peticion.value.post_data_json)
        print(f"   petición {len(cuerpos)} capturada ({INFORMES[len(cuerpos) - 1][1]})")
        page.wait_for_timeout(3000)

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, channel="msedge", args=["--start-maximized"])
        context = browser.new_context(accept_downloads=True, no_viewport=True)
        page = context.new_page()
        page.goto(URL_TABLERO)
        try:
            # El título del iframe usa espacios no separables
            iframe = page.locator("iframe[title=\"Power BI Report Viewer\"]").content_frame
            cargando = page.get_by_role("heading", name="Cargando datos...")
            if cargando.is_visible():
                cargando.wait_for(state="hidden", timeout=60000)
            iframe.locator("path").nth(2).wait_for(state="visible", timeout=90000)
            iframe.locator("path").nth(4).click()

            iframe.get_by_text("Todas").first.wait_for(state="visible")
            iframe.get_by_text("Todas").first.click()
            iframe.locator(".glyphicon.checkbox").first.wait_for(state="visible")
            iframe.locator(".glyphicon.checkbox").first.click()
            page.keyboard.down("Control")
            for hijo in (2, 3, 4, 5):
                iframe.locator(f"div:nth-child({hijo}) > .slicerItemContainer > .slicerCheckbox > .glyphicon").click()
            page.keyboard.up("Control")

            iframe.get_by_role("textbox", name="Fecha de inicio. Intervalo de").wait_for(state="visible")
            iframe.get_by_role("textbox", name="Fecha de finalización.").fill(fecha_fin)
            iframe.get_by_role("textbox", name="Fecha de inicio. Intervalo de").fill(fecha_inicio)
            page.mouse.wheel(0, 100)

            # INFORME 1
            iframe.locator(".tableEx > div:nth-child(8)").wait_for(state="visible")
            iframe.locator(".tableEx > div:nth-child(8)").click()
            iframe.get_by_test_id("visual-more-options-btn").wait_for(state="visible")
            iframe.get_by_test_id("visual-more-options-btn").click()
            iframe.get_by_test_id("pbimenu-item.Exportar datos").click()
            exportar(page, iframe, girar_antes=True)
            page.mouse.wheel(0, -500)

            # INFORME 2
            iframe.locator("path").nth(4).click()
            page.mouse.wheel(0, 100)
            iframe.get_by_role("heading", name="RESÚMEN ESTRATEGIAS").hover()
            iframe.get_by_test_id("visual-more-options-btn").wait_for(state="visible")
            iframe.get_by_test_id("visual-more-options-btn").click()
            iframe.get_by_test_id("pbimenu-item.Exportar datos").click()
            exportar(page, iframe, girar_antes=True)

            # INFORME 3
            page.mouse.wheel(0, -500)
            iframe.get_by_role("combobox", name="ID").click()
            iframe.get_by_role("textbox", name="Buscar").press_sequentially("IMP")
            iframe.get_by_role("option", name="IMP").wait_for(state="visible")
            iframe.get_by_role("option", name="IMP").click()
            for codigo in ("REM", "PRO", "PRE", "ONLINE"):
                iframe.get_by_role("textbox", name="Buscar").dblclick()
                iframe.get_by_role("textbox", name="Buscar").press_sequentially(codigo)
                page.keyboard.down("Control")
                iframe.get_by_role("option", name=codigo).wait_for(state="visible")
                iframe.get_by_role("option", name=codigo).click()
                page.keyboard.up("Control")
            iframe.get_by_role("heading", name="VALORES POR RANGO DE").hover()
            iframe.get_by_role("button", name="Más opciones").wait_for(state="visible")
            iframe.get_by_role("button", name="Más opciones").click()
            iframe.get_by_test_id("pbimenu-item.Exportar datos").wait_for(state="visible")
            iframe.get_by_test_id("pbimenu-item.Exportar datos").click()
            exportar(page, iframe, girar_antes=True)

            # INFORME 4
            hover4 = iframe.get_by_role("group", name="DESCUENTOS MANUALES").get_by_role("grid")
            hover4.hover()
            hover4.click()
            iframe.get_by_test_id("visual-more-options-btn").wait_for(state="visible")
            iframe.get_by_test_id("visual-more-options-btn").click()
            iframe.get_by_test_id("pbimenu-item.Exportar datos").wait_for(state="visible")
            iframe.get_by_test_id("pbimenu-item.Exportar datos").click()
            exportar(page, iframe, girar_antes=True)
        finally:
            context.close()
            browser.close()
    return cuerpos


def a_plantilla(cuerpo, desde, hasta):
    """Cambia las fechas de la petición por marcadores. Cada fecha debe aparecer exactamente una vez."""
    texto = json.dumps(cuerpo, ensure_ascii=False)
    for valor, marcador in ((desde.strftime("%Y-%m-%d"), "__DESDE_ISO__"), (hasta.strftime("%Y-%m-%d"), "__HASTA_ISO__"),
                            (desde.strftime("%d/%m/%Y"), "__DESDE__"), (hasta.strftime("%d/%m/%Y"), "__HASTA__")):
        veces = texto.count(valor)
        if veces != 1:
            raise SystemExit(f"Se esperaba la fecha '{valor}' una sola vez en la petición y aparece {veces}; revisa la captura.")
        texto = texto.replace(valor, marcador)
    return json.loads(texto)


def main():
    hoy = date.today()
    fin_mes_anterior = hoy.replace(day=1) - timedelta(days=1)
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--fecha-inicio", default=fin_mes_anterior.replace(day=1).strftime("%d/%m/%Y"))
    parser.add_argument("--fecha-fin", default=fin_mes_anterior.strftime("%d/%m/%Y"))
    args = parser.parse_args()
    desde = datetime.strptime(args.fecha_inicio, "%d/%m/%Y")
    hasta = datetime.strptime(args.fecha_fin, "%d/%m/%Y") + timedelta(days=1)  # el tablero filtra "antes del día siguiente"

    print(f"Capturando las peticiones de exportación con fechas {args.fecha_inicio} - {args.fecha_fin}...")
    cuerpos = capturar(args.fecha_inicio, args.fecha_fin)
    if len(cuerpos) != len(INFORMES):
        raise SystemExit(f"Se capturaron {len(cuerpos)} peticiones y se esperaban {len(INFORMES)}; no se modificó {RUTA_PLANTILLAS.name}.")
    plantillas = {
        "descripcion": "Peticiones 'Exportar datos' (POST /powerbi/api/explore/reports/<id>/export/xlsx) del tablero MARGEN UTILIDAD FRANQUICIAS, "
                       "en el orden de descarga. main.py reemplaza __DESDE_ISO__/__HASTA_ISO__ (aaaa-mm-dd) y __DESDE__/__HASTA__ (dd/mm/aaaa); "
                       "HASTA es el día siguiente a la fecha fin. Se regeneran con tools/capturar_exportaciones_powerbi.py.",
        "capturado": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "informes": [{"clave": clave, "visual": visual, "cuerpo": a_plantilla(cuerpo, desde, hasta)}
                     for (clave, visual), cuerpo in zip(INFORMES, cuerpos)],
    }
    RUTA_PLANTILLAS.write_text(json.dumps(plantillas, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"Plantillas guardadas en {RUTA_PLANTILLAS}")


if __name__ == "__main__":
    main()
