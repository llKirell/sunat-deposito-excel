import os
import re
import threading
import traceback
from datetime import datetime
from tkinter import filedialog

import customtkinter as ctk
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from selenium import webdriver
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select, WebDriverWait


URL_CONSULTA = "http://www.aduanet.gob.pe/cl-ad-itconsdeposito/eDepoS01Alias?accion=cargarFrmBusquedaCtaCte"
ADUANA_OBJETIVO = "118 - MARITIMA DEL CALLAO"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(BASE_DIR, "salidas")
TIMEOUT = 30

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")


def texto_limpio(texto):
    if not texto:
        return ""
    return re.sub(r"\s+", " ", texto).strip()


def formatear_declaracion(valor):
    digitos = re.sub(r"\D", "", valor or "")
    return digitos.zfill(6) if digitos else ""


def nombre_hoja_seguro(nombre):
    nombre = re.sub(r"[\[\]\*:/\\\?]", "_", texto_limpio(nombre))[:31]
    return nombre or "Consulta"


def extraer_codigo_dua(texto):
    texto = texto_limpio(texto)
    match = re.search(r"(\d{3}\s*-\s*\d{4}\s*-\s*\d+)", texto)
    if match:
        return re.sub(r"\s+", "", match.group(1))
    return texto or "Consulta"


def extraer_filas_tabla(tabla):
    filas = []
    for tr in tabla.find_elements(By.XPATH, "./tbody/tr | ./tr"):
        celdas = tr.find_elements(By.XPATH, "./th|./td")
        if not celdas:
            continue
        fila = [texto_limpio(celda.text) for celda in celdas]
        if any(fila):
            filas.append(fila)
    return filas


def obtener_tablas_con_filas(driver):
    tablas = []
    for tabla in driver.find_elements(By.TAG_NAME, "table"):
        if tabla.find_elements(By.XPATH, "./tbody/tr/td/table | ./tr/td/table | ./tbody/tr/th/table | ./tr/th/table"):
            continue
        filas = extraer_filas_tabla(tabla)
        if filas:
            tablas.append((tabla, filas))
    return tablas


def normalizar_cabecera(texto):
    texto = texto_limpio(texto).upper()
    reemplazos = {
        "NÂ°": "N",
        "NÂº": "N",
        "N°": "N",
        "Nº": "N",
        "FÃSICA": "FISICA",
        "FÃSIC": "FISIC",
        "FÍSICA": "FISICA",
        "FÍSIC": "FISIC",
        "DESCRIPCIÃ“N": "DESCRIPCION",
        "DESCRIPCIÓN": "DESCRIPCION",
        "CERT.": "CERT",
        "INSP.": "INSP",
    }
    for origen, destino in reemplazos.items():
        texto = texto.replace(origen, destino)
    texto = re.sub(r"[^A-Z0-9\. ]+", " ", texto)
    texto = re.sub(r"\s+", " ", texto).strip()
    return texto


def es_cabecera_objetivo(cabecera):
    encabezados = [normalizar_cabecera(celda) for celda in cabecera]
    tiene_eli = any(valor.startswith("ELI") for valor in encabezados)
    tiene_partida = any("PARTIDA" in valor for valor in encabezados)
    tiene_cert = any(("CERT" in valor and "INSP" in valor) or valor.startswith("N CERT") for valor in encabezados)
    return tiene_eli and tiene_partida and tiene_cert


def buscar_tabla_detalle(driver):
    for tabla, filas in obtener_tablas_con_filas(driver):
        if filas and es_cabecera_objetivo(filas[0]):
            return tabla
    raise TimeoutException("No se encontro la tabla principal de detalle.")


def recortar_tabla_util(detalle):
    if not detalle:
        raise ValueError("La tabla detalle esta vacia.")

    cabecera_norm = [normalizar_cabecera(celda) for celda in detalle[0]]
    inicio = next((i for i, valor in enumerate(cabecera_norm) if valor.startswith("ELI")), None)
    fin = next(
        (
            i
            for i, valor in enumerate(cabecera_norm)
            if ("CERT" in valor and "INSP" in valor) or valor.startswith("N CERT")
        ),
        None,
    )

    if inicio is None or fin is None or fin < inicio:
        raise ValueError("No se pudo identificar el rango exacto desde Eli hasta Nº Cert. Insp.")

    ancho = fin - inicio + 1
    tabla_recortada = []
    for fila in detalle:
        fila_util = fila[inicio : fin + 1]
        if len(fila_util) < ancho:
            fila_util.extend([""] * (ancho - len(fila_util)))
        if tabla_recortada and not any(texto_limpio(celda) for celda in fila_util):
            break
        tabla_recortada.append(fila_util)
    return tabla_recortada


def ordenar_detalle_por_numero_serie(detalle):
    if len(detalle) <= 1:
        return detalle

    cabecera = detalle[0]
    filas = detalle[1:]

    def clave_orden(fila):
        if len(fila) < 2:
            return (10**9, "")
        valor = texto_limpio(fila[1])
        match = re.search(r"\d+", valor)
        if match:
            return (int(match.group()), valor)
        return (10**9, valor)

    filas_ordenadas = sorted(filas, key=clave_orden)
    return [cabecera] + filas_ordenadas


def guardar_debug(driver, declaracion, sufijo_extra=""):
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    sufijo = f"{formatear_declaracion(declaracion)}_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
    if sufijo_extra:
        sufijo = f"{sufijo}_{sufijo_extra}"
    ruta_html = os.path.join(OUTPUT_DIR, f"debug_{sufijo}.html")
    ruta_png = os.path.join(OUTPUT_DIR, f"debug_{sufijo}.png")
    with open(ruta_html, "w", encoding="utf-8") as archivo:
        archivo.write(driver.page_source)
    driver.save_screenshot(ruta_png)
    return ruta_html, ruta_png


def extraer_bloques_resultado(driver):
    tabla_detalle = buscar_tabla_detalle(driver)
    detalle = recortar_tabla_util(extraer_filas_tabla(tabla_detalle))
    detalle = ordenar_detalle_por_numero_serie(detalle)
    numero_dua = extraer_codigo_dua(driver.find_element(By.TAG_NAME, "body").text)

    if not detalle:
        raise ValueError("No se pudo extraer la tabla principal del resultado.")

    return {
        "numero_dua": numero_dua,
        "detalle": detalle,
    }


def aplicar_estilo_tabla(ws, fila_inicio, fila_fin, col_fin):
    borde = Border(
        left=Side(style="thin", color="9CC2E5"),
        right=Side(style="thin", color="9CC2E5"),
        top=Side(style="thin", color="9CC2E5"),
        bottom=Side(style="thin", color="9CC2E5"),
    )
    azul_oscuro = PatternFill("solid", fgColor="1F4E78")
    fuente_encabezado = Font(bold=True, color="FFFFFF")
    alineacion_centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    alineacion_general = Alignment(horizontal="left", vertical="center", wrap_text=True)

    for fila in ws.iter_rows(min_row=fila_inicio, max_row=fila_fin, min_col=1, max_col=col_fin):
        for celda in fila:
            celda.border = borde
            celda.alignment = alineacion_general

    for celda in ws[fila_inicio]:
        celda.fill = azul_oscuro
        celda.font = fuente_encabezado
        celda.alignment = alineacion_centro


def exportar_excel(resultados, ruta_salida):
    wb = Workbook()
    wb.remove(wb.active)

    for indice, resultado in enumerate(resultados, start=1):
        numero_dua_hoja = resultado.get("declaracion_consultada") or extraer_codigo_dua(
            resultado["numero_dua"] or f"Consulta_{indice}"
        )
        ws = wb.create_sheet(title=nombre_hoja_seguro(f"N° DUA_{numero_dua_hoja}"))

        detalle = resultado["detalle"]
        for fila_idx, fila in enumerate(detalle, start=1):
            for col_idx, valor in enumerate(fila, start=1):
                ws.cell(row=fila_idx, column=col_idx, value=valor)

        aplicar_estilo_tabla(ws, 1, len(detalle), len(detalle[0]))

        anchos = {
            1: 5,
            2: 8,
            3: 14,
            4: 11,
            5: 43,
            6: 9,
            7: 11,
            8: 9,
            9: 11,
            10: 11,
            11: 14,
        }
        for columna, ancho in anchos.items():
            ws.column_dimensions[chr(64 + columna)].width = ancho

        ws.row_dimensions[1].height = 24
        ws.auto_filter.ref = f"A1:K{len(detalle)}"
        ws.freeze_panes = "A2"

    wb.save(ruta_salida)


def crear_driver(mostrar_navegador=True):
    opciones = webdriver.ChromeOptions()
    opciones.add_argument("--start-maximized")
    opciones.add_argument("--disable-notifications")
    opciones.add_argument("--log-level=3")
    if not mostrar_navegador:
        opciones.add_argument("--headless=new")
        opciones.add_argument("--window-size=1600,1200")
    return webdriver.Chrome(options=opciones)


def cambiar_a_ultima_ventana(driver):
    handles = driver.window_handles
    if handles:
        driver.switch_to.window(handles[-1])


def hay_indicios_resultado(driver):
    try:
        body = texto_limpio(driver.find_element(By.TAG_NAME, "body").text).upper()
    except Exception:
        body = ""
    return "ELI" in body and "PARTIDA" in body and "CERT" in body


def esperar_resultado(driver, wait, url_inicial, ventanas_iniciales):
    def condicion(drv):
        if len(drv.window_handles) > ventanas_iniciales:
            cambiar_a_ultima_ventana(drv)
        try:
            return drv.current_url != url_inicial or hay_indicios_resultado(drv)
        except Exception:
            return False

    wait.until(condicion)
    cambiar_a_ultima_ventana(driver)


def consultar_declaracion(driver, wait, anio, declaracion):
    driver.get(URL_CONSULTA)

    combo = wait.until(EC.presence_of_element_located((By.ID, "codi_aduan")))
    Select(combo).select_by_visible_text(ADUANA_OBJETIVO)

    caja_anio = wait.until(EC.presence_of_element_located((By.NAME, "ano_prese")))
    caja_numero = wait.until(EC.presence_of_element_located((By.NAME, "nume_corre")))

    caja_anio.clear()
    caja_anio.send_keys(str(anio))

    numero_formateado = formatear_declaracion(declaracion)
    caja_numero.clear()
    caja_numero.send_keys(numero_formateado)

    url_inicial = driver.current_url
    ventanas_iniciales = len(driver.window_handles)
    boton = driver.find_element(By.NAME, "btnConsultar")
    driver.execute_script("arguments[0].click();", boton)

    try:
        esperar_resultado(driver, wait, url_inicial, ventanas_iniciales)
    except Exception as exc:
        ruta_html, ruta_png = guardar_debug(driver, declaracion, "espera")
        raise RuntimeError(
            f"No se detecto la vista de resultado. Se guardaron archivos de diagnostico en: {ruta_html} y {ruta_png}"
        ) from exc

    try:
        data = extraer_bloques_resultado(driver)
    except Exception as exc:
        ruta_html, ruta_png = guardar_debug(driver, declaracion, "extraccion")
        raise RuntimeError(
            f"{exc} | Se guardaron archivos de diagnostico en: {ruta_html} y {ruta_png}"
        ) from exc

    data["declaracion_consultada"] = numero_formateado
    return data


class AppSunat(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Consulta SUNAT Deposito")
        self.geometry("860x700")
        self.minsize(820, 640)

        os.makedirs(OUTPUT_DIR, exist_ok=True)
        self._construir_ui()

    def _construir_ui(self):
        self.grid_columnconfigure(0, weight=1)

        frame = ctk.CTkFrame(self, corner_radius=18, fg_color="#F7FAFC")
        frame.grid(row=0, column=0, padx=18, pady=18, sticky="nsew")
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(5, weight=1)

        ctk.CTkLabel(
            frame,
            text="Consulta de Deposito SUNAT",
            font=ctk.CTkFont(size=26, weight="bold"),
            text_color="#103A5E",
        ).grid(row=0, column=0, padx=24, pady=(24, 6), sticky="w")

        ctk.CTkLabel(
            frame,
            text="Ingresa uno o varios numeros de declaracion. El sistema exporta solo el cuadro desde Eli hasta Nº Cert. Insp.",
            font=ctk.CTkFont(size=14),
            text_color="#486581",
            justify="left",
        ).grid(row=1, column=0, padx=24, pady=(0, 18), sticky="w")

        fila_superior = ctk.CTkFrame(frame, fg_color="transparent")
        fila_superior.grid(row=2, column=0, padx=24, pady=(0, 16), sticky="ew")
        fila_superior.grid_columnconfigure(0, weight=1)
        fila_superior.grid_columnconfigure(1, weight=3)

        self.entry_anio = ctk.CTkEntry(fila_superior, height=38)
        self.entry_anio.insert(0, str(datetime.now().year))
        self.entry_anio.grid(row=0, column=0, padx=(0, 8), sticky="ew")

        self.entry_ruta = ctk.CTkEntry(fila_superior, height=38)
        self.entry_ruta.insert(0, OUTPUT_DIR)
        self.entry_ruta.grid(row=0, column=1, padx=(8, 8), sticky="ew")

        self.btn_seleccionar_ruta = ctk.CTkButton(
            fila_superior,
            text="Seleccionar carpeta",
            width=170,
            height=38,
            fg_color="#E2E8F0",
            hover_color="#CBD5E1",
            text_color="#0F172A",
            command=self.seleccionar_carpeta_salida,
        )
        self.btn_seleccionar_ruta.grid(row=0, column=2, sticky="ew")

        etiquetas = ctk.CTkFrame(frame, fg_color="transparent")
        etiquetas.grid(row=3, column=0, padx=24, pady=(0, 4), sticky="ew")
        etiquetas.grid_columnconfigure((0, 1), weight=1)
        ctk.CTkLabel(etiquetas, text="Año", text_color="#103A5E", font=ctk.CTkFont(weight="bold")).grid(
            row=0, column=0, sticky="w"
        )
        ctk.CTkLabel(
            etiquetas,
            text="Carpeta de salida",
            text_color="#103A5E",
            font=ctk.CTkFont(weight="bold"),
        ).grid(row=0, column=1, sticky="w", padx=(8, 0))

        ctk.CTkLabel(
            frame,
            text="Numeros de declaracion",
            text_color="#103A5E",
            font=ctk.CTkFont(weight="bold"),
        ).grid(row=4, column=0, padx=24, pady=(10, 6), sticky="w")

        self.txt_declaraciones = ctk.CTkTextbox(frame, height=200, corner_radius=12)
        self.txt_declaraciones.grid(row=5, column=0, padx=24, pady=(0, 16), sticky="nsew")
        self.txt_declaraciones.insert("1.0", "001472")

        opciones = ctk.CTkFrame(frame, fg_color="transparent")
        opciones.grid(row=6, column=0, padx=24, pady=(0, 12), sticky="ew")
        opciones.grid_columnconfigure(0, weight=1)

        self.var_navegador = ctk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            opciones,
            text="Mostrar navegador durante la consulta",
            variable=self.var_navegador,
        ).grid(row=0, column=0, sticky="w")

        acciones = ctk.CTkFrame(frame, fg_color="transparent")
        acciones.grid(row=7, column=0, padx=24, pady=(4, 12), sticky="ew")
        acciones.grid_columnconfigure((0, 1), weight=1)

        self.btn_ejecutar = ctk.CTkButton(
            acciones,
            text="Consultar y exportar",
            height=42,
            fg_color="#0E7490",
            hover_color="#155E75",
            command=self.iniciar_proceso,
        )
        self.btn_ejecutar.grid(row=0, column=0, padx=(0, 8), sticky="ew")

        ctk.CTkButton(
            acciones,
            text="Abrir carpeta de salida",
            height=42,
            fg_color="#E2E8F0",
            hover_color="#CBD5E1",
            text_color="#0F172A",
            command=self.abrir_carpeta_salida,
        ).grid(row=0, column=1, padx=(8, 0), sticky="ew")

        self.lbl_estado = ctk.CTkLabel(
            frame,
            text="Listo para consultar.",
            text_color="#0F766E",
            font=ctk.CTkFont(weight="bold"),
        )
        self.lbl_estado.grid(row=8, column=0, padx=24, pady=(4, 6), sticky="w")

        ctk.CTkLabel(
            frame,
            text="Bitacora",
            text_color="#103A5E",
            font=ctk.CTkFont(weight="bold"),
        ).grid(row=9, column=0, padx=24, pady=(4, 6), sticky="w")

        self.txt_log = ctk.CTkTextbox(frame, height=160, corner_radius=12)
        self.txt_log.grid(row=10, column=0, padx=24, pady=(0, 24), sticky="ew")
        self.txt_log.configure(state="disabled")

    def _append_log(self, mensaje):
        marca = datetime.now().strftime("%H:%M:%S")
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", f"[{marca}] {mensaje}\n")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")
        self.update_idletasks()

    def log(self, mensaje):
        self.after(0, lambda: self._append_log(mensaje))

    def _set_estado_ui(self, mensaje, color):
        self.lbl_estado.configure(text=mensaje, text_color=color)
        self.update_idletasks()

    def set_estado(self, mensaje, color="#0F766E"):
        self.after(0, lambda: self._set_estado_ui(mensaje, color))

    def set_boton_estado(self, estado):
        self.after(0, lambda: self.btn_ejecutar.configure(state=estado))

    def obtener_declaraciones(self):
        contenido = self.txt_declaraciones.get("1.0", "end").splitlines()
        return [formatear_declaracion(linea) for linea in contenido if formatear_declaracion(linea)]

    def abrir_carpeta_salida(self):
        ruta = self.entry_ruta.get().strip() or OUTPUT_DIR
        os.makedirs(ruta, exist_ok=True)
        os.startfile(ruta)

    def seleccionar_carpeta_salida(self):
        carpeta = filedialog.askdirectory(
            title="Selecciona la carpeta donde guardar el Excel",
            initialdir=self.entry_ruta.get().strip() or OUTPUT_DIR,
        )
        if carpeta:
            self.entry_ruta.delete(0, "end")
            self.entry_ruta.insert(0, carpeta)

    def iniciar_proceso(self):
        anio = self.entry_anio.get().strip()
        declaraciones = self.obtener_declaraciones()
        ruta_salida = self.entry_ruta.get().strip() or OUTPUT_DIR

        if not anio.isdigit():
            self.set_estado("El año debe ser numerico.", "#B91C1C")
            return
        if not declaraciones:
            self.set_estado("Ingresa al menos un numero de declaracion.", "#B91C1C")
            return

        os.makedirs(ruta_salida, exist_ok=True)
        self.btn_ejecutar.configure(state="disabled")
        self.set_estado("Procesando consultas...", "#0F172A")
        self.log(f"Se iniciara la consulta para {len(declaraciones)} declaracion(es).")

        hilo = threading.Thread(
            target=self.procesar_consultas,
            args=(int(anio), declaraciones, ruta_salida, self.var_navegador.get()),
            daemon=True,
        )
        hilo.start()

    def procesar_consultas(self, anio, declaraciones, ruta_salida, mostrar_navegador):
        driver = None
        try:
            driver = crear_driver(mostrar_navegador=mostrar_navegador)
            wait = WebDriverWait(driver, TIMEOUT)
            resultados = []

            for posicion, declaracion in enumerate(declaraciones, start=1):
                self.log(f"Consultando {declaracion} ({posicion}/{len(declaraciones)})...")
                resultado = consultar_declaracion(driver, wait, anio, declaracion)
                resultados.append(resultado)
                self.log(f"Consulta correcta: {resultado['numero_dua'] or declaracion}")

            nombre_archivo = f"consulta_deposito_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            ruta_excel = os.path.join(ruta_salida, nombre_archivo)
            exportar_excel(resultados, ruta_excel)

            self.log(f"Excel generado en: {ruta_excel}")
            self.set_estado("Proceso completado con exito.", "#15803D")

        except Exception as error:
            self.log(f"Error: {error}")
            self.log(traceback.format_exc())
            self.set_estado("Ocurrio un error durante la consulta.", "#B91C1C")
        finally:
            if driver:
                try:
                    driver.quit()
                except Exception:
                    pass
            self.set_boton_estado("normal")


if __name__ == "__main__":
    app = AppSunat()
    app.mainloop()
