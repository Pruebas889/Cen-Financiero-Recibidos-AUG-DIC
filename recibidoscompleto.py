import os
import time
import json
import logging
import atexit
import signal
import re
import shutil
from datetime import datetime, timedelta
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.common.exceptions import (
    TimeoutException,
    NoSuchElementException
)
from webdriver_manager.chrome import ChromeDriverManager

# Ruta al archivo de progreso
PROGRESS_FILE = "progress2021.json"

# Progreso en memoria (se usa para guardar en caso de cierre inesperado)
CURRENT_PROGRESS = None

# --- Google Sheets configuration (set these before running) ---
# Use a Google Cloud service account JSON key and share the spreadsheet with
# the service account email. Install dependencies: pip install gspread google-auth
SHEETS_CREDENTIALS = r"C:\Users\jperdomolc\Videos\Recibidos agosto-diciembre 2021\cen-financiero-375e3d73c44a.json"  # <-- update to your path
SPREADSHEET_ID = "10RBwvXndOU2TrFVcnzimXa5j-sl41lkGUO_7eIRp3Kg"  # <-- update to your spreadsheet id (from the sheet URL)
WORKSHEET_NAME = "recibidos-agosto-diciembre"

# Optional runtime flag: if libs not installed or config not provided, script will skip sheet writes
_HAVE_GS_LIBS = True
try:
    import gspread
    from google.oauth2.service_account import Credentials
except Exception:
    _HAVE_GS_LIBS = False

# Cache for worksheet object
_GS_WORKSHEET = None

def _connect_sheet():
    """Return a gspread worksheet object (cached)."""
    global _GS_WORKSHEET
    if not _HAVE_GS_LIBS:
        logging.warning("gspread/google-auth no están instalados; se omitirá la escritura en Sheets")
        return None
    if not SHEETS_CREDENTIALS or not SPREADSHEET_ID:
        logging.warning("SHEETS_CREDENTIALS o SPREADSHEET_ID no está configurado; se omitirá la escritura en Sheets")
        return None
    if _GS_WORKSHEET is not None:
        return _GS_WORKSHEET

    try:
        # Use gspread.service_account if available to simplify auth
        try:
            client = gspread.service_account(filename=SHEETS_CREDENTIALS)
        except Exception:
            # Fallback to manual credentials
            scopes = ["https://www.googleapis.com/auth/spreadsheets"]
            creds = Credentials.from_service_account_file(SHEETS_CREDENTIALS, scopes=scopes)
            client = gspread.authorize(creds)

        sh = client.open_by_key(SPREADSHEET_ID)
        ws = sh.worksheet(WORKSHEET_NAME)
        _GS_WORKSHEET = ws
        logging.info("Conectado a Google Sheet correctamente")
        return ws
    except Exception as e:
        logging.error(f"Error conectando a Google Sheets: {e}")
        return None

def append_row_to_sheet(row_values, max_retries=3):
    """Append a row to the configured worksheet with retries.

    row_values: list of values (ordered as columns)
    """
    ws = _connect_sheet()
    if ws is None:
        logging.debug("Worksheet no disponible; fila no será escrita.")
        return False

    attempt = 0
    backoff = 1
    while attempt < max_retries:
        try:
            # Encontrar la siguiente fila vacía comenzando desde A2
            data = ws.get_all_values()
            next_row = len(data) + 1
            if next_row == 1:  # Si la hoja está vacía, comenzar en 2
                next_row = 2
            
            # Construir el rango para mantener estructura (ej: A2:Q2 si hay 17 columnas)
            num_cols = len(row_values)
            range_start = f'A{next_row}'
            range_end = f'{chr(65 + num_cols - 1)}{next_row}'  # Convertir número a letra (A=65 en ASCII)
            table_range = f'{range_start}:{range_end}'
            
            # Insertar en el rango específico
            ws.update(table_range, [row_values], value_input_option='USER_ENTERED')
            logging.info(f"Fila añadida a Google Sheets en rango {table_range}")
            return True
        except Exception as e:
            attempt += 1
            logging.warning(f"Error escribiendo en Sheets (intento {attempt}): {e}")
            time.sleep(backoff)
            backoff *= 2

    logging.error("No se pudo escribir la fila en Google Sheets después de reintentos")
    return False

def extract_row_data(fila, fecha, pagina, archivos_procesados, identificador=None, nota=""):
    """Extrae los valores desde la fila Selenium entre 'emisor' y 'fecha_vencimiento'.

    Asume el orden de columnas tal como el HTML de la tabla. Retorna lista en el orden de
    las columnas definido en el contrato.
    """
    # Default values
    cols = [''] * 11  # we'll extract 11 columns from emisor..fecha_vencimiento
    try:
        tds = fila.find_elements(By.TAG_NAME, 'td')
        # According to header, the 'emisor' column is at index 2 (0 checkbox,1 descargar)
        base_idx = 2
        for i in range(11):
            idx = base_idx + i
            try:
                cols[i] = tds[idx].text.strip()
            except Exception:
                cols[i] = ''
    except Exception as e:
        logging.debug(f"No se pudieron leer tds de la fila: {e}")

    # Build final row following the agreed columns mapping
    timestamp = datetime.now().isoformat()
    fecha_str = fecha
    identificador_val = identificador if identificador else (cols[0] if cols else "")  # fallback

    # NOTE: cols[4] (numero_documento) intentionally omitted because it duplicates the identificador
    row = [
        timestamp,            # 1 timestamp
        fecha_str,            # 2 fecha
        identificador_val,    # 3 identificador
        cols[0],              # 4 emisor
        cols[1],              # 5 emisor_nombre
        cols[2],              # 6 tipo_emisor
        cols[3],              # 7 tipo_documento
        cols[5],              # 8 cufe (was cols[5])
        cols[6],              # 9 valor_total
        cols[7],              # 10 estado_negocio
        cols[8],              # 11 fecha_creacion
        cols[9],              # 12 fecha_documento
        cols[10],             # 13 fecha_vencimiento
        archivos_procesados,  # 14 archivos_procesados
        nota,                 # 15 nota
        # 16 estado will be appended by caller
    ]
    return row


def cargar_progreso():
    """Carga el progreso desde el archivo JSON."""
    estructura_default = {
        "last_execution": datetime.now().isoformat(),
        "processed_dates": {},
        "current_date": ""
    }
    
    try:
        if os.path.exists(PROGRESS_FILE):
            try:
                with open(PROGRESS_FILE, 'r', encoding='utf-8') as f:
                    contenido = f.read().strip()
                    if not contenido:  # Si el archivo está vacío
                        logging.warning("Archivo progress.json está vacío, usando estructura default")
                        guardar_progreso(estructura_default)
                        return estructura_default
                    try:
                        return json.loads(contenido)
                    except json.JSONDecodeError as je:
                        logging.error(f"Error decodificando JSON: {je}. Usando estructura default")
                        # Hacer backup del archivo corrupto antes de sobreescribirlo
                        backup_name = f"progress_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
                        try:
                            shutil.copy2(PROGRESS_FILE, backup_name)
                            logging.info(f"Backup del archivo corrupto guardado como {backup_name}")
                        except Exception as be:
                            logging.error(f"No se pudo hacer backup del archivo corrupto: {be}")
                        guardar_progreso(estructura_default)
                        return estructura_default
            except IOError as e:
                logging.error(f"Error de I/O leyendo el archivo: {e}. Usando estructura default")
                guardar_progreso(estructura_default)
                return estructura_default
            except Exception as e:
                logging.error(f"Error leyendo el archivo: {e}. Usando estructura default")
                guardar_progreso(estructura_default)
                return estructura_default
        else:
            logging.info("Archivo progress.json no existe, creando nuevo")
            guardar_progreso(estructura_default)
            return estructura_default
    except Exception as e:
        logging.error(f"Error al cargar el progreso: {e}, usando estructura default")
        return estructura_default

def actualizar_progreso_documento(fecha, pagina, identificador, progreso, completada=False):
    """Actualiza el progreso guardando la página e identificador actual."""
    if fecha not in progreso["processed_dates"]:
        progreso["processed_dates"][fecha] = {
            "completed": False,
            "timestamp": datetime.now().isoformat(),
            "last_page": 1,
            "last_id": "",
            "processed_ids": []
        }
    
    fecha_data = progreso["processed_dates"][fecha]
    if completada:
        fecha_data["completed"] = True
    else:
        fecha_data["last_page"] = pagina
        fecha_data["last_id"] = identificador
        if identificador and identificador not in fecha_data["processed_ids"]:
            fecha_data["processed_ids"].append(identificador)
    
    guardar_progreso(progreso)

def obtener_ultimo_progreso(fecha, progreso):
    """Obtiene la última página e identificador procesado para una fecha."""
    if fecha in progreso["processed_dates"]:
        data = progreso["processed_dates"][fecha]
        return {
            "completed": data.get("completed", False),
            "last_page": data.get("last_page", 1),
            "last_id": data.get("last_id", ""),
            "processed_ids": data.get("processed_ids", [])
        }
    return {
        "completed": False,
        "last_page": 1,
        "last_id": "",
        "processed_ids": []
    }

def guardar_progreso(progreso):
    """Guarda el progreso en el archivo JSON."""
    try:
        # Escribir con encoding explícito para evitar problemas de caracteres
        with open(PROGRESS_FILE, 'w', encoding='utf-8') as f:
            json.dump(progreso, f, indent=4, ensure_ascii=False)
        logging.debug(f"Progreso guardado exitosamente")
    except IOError as e:
        logging.error(f"Error de I/O al guardar progreso: {e}")
        # Intentar guardar con nombre alternativo como backup
        try:
            backup_name = f"progress_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
            with open(backup_name, 'w', encoding='utf-8') as f:
                json.dump(progreso, f, indent=4, ensure_ascii=False)
            logging.warning(f"Progreso guardado en backup: {backup_name}")
        except Exception as e2:
            logging.error(f"No se pudo guardar ni el backup: {e2}")
    except json.JSONEncodeError as e:
        logging.error(f"Error de JSON al guardar progreso: {e}")
    except Exception as e:
        logging.error(f"Error desconocido al guardar el progreso: {e}")

def fecha_ya_procesada(fecha, progreso):
    """Verifica si una fecha ya fue procesada completamente."""
    if fecha in progreso["processed_dates"]:
        return progreso["processed_dates"][fecha].get("completed", False)
    return False

def marcar_fecha_procesada(fecha, progreso):
    """Marca una fecha como procesada completamente."""
    actualizar_progreso_documento(fecha, 0, "", progreso, completada=True)


# --- Configuración de logging ---
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("automatizacion.log", encoding='utf-8')
    ]
)

# Ruta donde quieres que Chrome descargue los archivos
DOWNLOADS_EMITIDOS = r"C:\Users\jperdomolc\Downloads\cambiar-aug-dic-recibidos"

def cerrar_modal_si_aparece(driver, timeout=5):
    """Detecta y cierra el modal de error "Mensaje de Notificación" si aparece.
    
    Usa XPATH y CSS Selector según los datos proporcionados:
    - XPATH botón: //*[@id="msgModal"]/div/div/div[3]/button
    - CSS botón: #msgModal > div > div > div.modal-footer > button
    - ID contenedor: msgModal
    - ID título: myModalLabel
    
    Retorna True si se cerró un modal, False si no apareció o en caso de error.
    """
    try:
        # Primero verificar si el modal está visible usando el ID del contenedor
        try:
            modal_elem = WebDriverWait(driver, timeout).until(
                EC.visibility_of_element_located((By.ID, "msgModal"))
            )
            logging.warning("⚠ Se detectó modal 'Mensaje de Notificación' - intenta cerrarse")
        except TimeoutException:
            # El modal no apareció
            return False
        
        # El modal está visible. Ahora buscar y hacer clic en el botón aceptar
        botones_a_intentar = [
            (By.XPATH, '//*[@id="msgModal"]/div/div/div[3]/button', "XPATH oficial"),
            (By.CSS_SELECTOR, '#msgModal > div > div > div.modal-footer > button', "CSS oficial"),
            (By.CSS_SELECTOR, '#msgModal button.btn', "CSS alternativo btn"),
            (By.CSS_SELECTOR, '.modal-footer button', "CSS genérico"),
            (By.XPATH, '//button[contains(@class, "btn")]', "XPATH genérico"),
        ]
        
        boton_clickeado = False
        for locator_type, locator_value, descripcion in botones_a_intentar:
            try:
                boton = WebDriverWait(driver, 2).until(
                    EC.element_to_be_clickable((locator_type, locator_value))
                )
                logging.info(f"  → Botón encontrado: {descripcion}")
                driver.execute_script("arguments[0].click();", boton)
                logging.info(f"  → Botón clickeado: {descripcion}")
                boton_clickeado = True
                time.sleep(0.5)
                break
            except Exception as e:
                logging.debug(f"  ✗ No se pudo usar {descripcion}: {e}")
                continue
        
        if not boton_clickeado:
            logging.warning("  ⚠ Botón no encontrado con ningún selector, intentando ESC")
            try:
                actions = webdriver.ActionChains(driver)
                actions.send_keys(Keys.ESCAPE).perform()
                time.sleep(0.5)
            except Exception as e:
                logging.warning(f"  ✗ ESC falló: {e}")
                # Último intento: forzar cierre con JavaScript
                try:
                    driver.execute_script("""
                        var modal = document.getElementById('msgModal');
                        if(modal) { 
                            modal.style.display = 'none'; 
                            modal.classList.remove('in');
                        }
                        var backdrop = document.querySelector('.modal-backdrop');
                        if(backdrop) { backdrop.style.display = 'none'; }
                    """)
                    logging.info("  → Modal ocultado por JavaScript")
                    time.sleep(0.5)
                except Exception as js_error:
                    logging.error(f"  ✗ Fallo en JavaScript: {js_error}")
        
        # Esperar a que el modal desaparezca completamente
        try:
            WebDriverWait(driver, 3).until(
                EC.invisibility_of_element_located((By.ID, "msgModal"))
            )
            logging.info("✓ Modal de notificación cerrado exitosamente")
            time.sleep(1)
            return True
        except TimeoutException:
            logging.warning("⚠ Modal aún visible tras intento de cierre, forzando ocultamiento")
            try:
                driver.execute_script("""
                    document.getElementById('msgModal').style.display = 'none';
                    var backdrops = document.querySelectorAll('.modal-backdrop');
                    backdrops.forEach(b => b.style.display = 'none');
                """)
                time.sleep(1)
                return True
            except Exception as e:
                logging.error(f"✗ No se pudo forzar cierre: {e}")
                return False
                    
    except Exception as e:
        logging.debug(f"Error inesperado en cerrar_modal_si_aparece: {e}")
        return False


def iniciar_driver(download_dir=None):
    """Inicializa y retorna una instancia del navegador Chrome."""
    service = ChromeService(ChromeDriverManager().install())
    options = webdriver.ChromeOptions()
    # Use provided download_dir or fallback to constant
    final_dir = download_dir or DOWNLOADS_EMITIDOS
    prefs = {
        "download.default_directory": final_dir,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True
    }
    options.add_experimental_option("prefs", prefs)
    driver = webdriver.Chrome(service=service, options=options)
    logging.info(f"Chrome configurado para descargar en: {final_dir}")
    return driver

from datetime import datetime, timedelta
import shutil

def detectar_tipo_archivo(ruta_archivo):
    """Detecta el tipo de archivo basado en su contenido.
    
    Examina el contenido del archivo para determinar si es PDF o XML
    basado en sus firmas características.
    
    Args:
        ruta_archivo (str): Ruta al archivo a analizar
        
    Returns:
        str: '.pdf' o '.xml' si se detecta el tipo, None si no se puede determinar
    """
    MAGIC_PDF = b'%PDF'
    XML_HEADERS = ('<?xml', '<xml')
    BUFFER_SIZE = 1024  # Para PDF y cabecera XML
    SCAN_SIZE = 10240   # 10 KB para buscar XML/AttachedDocument

    def es_pdf(contenido):
        return contenido.startswith(MAGIC_PDF)

    def es_xml_cabecera(contenido):
        try:
            texto = contenido.decode('utf-8', errors='ignore')
            return any(header in texto for header in XML_HEADERS)
        except Exception:
            return False

    def contiene_attacheddocument(contenido):
        try:
            texto = contenido.decode('utf-8', errors='ignore')
            # Detecta XML adjunto clásico
            if 'AttachedDocument' in texto or '<?xml' in texto:
                return True
            # Detecta nuevo formato: raíz <Invoice>
            if '<Invoice' in texto and 'xmlns="urn:oasis:names:specification:ubl:schema:xsd:Invoice-2"' in texto:
                return True
            return False
        except Exception:
            return False

    try:
        with open(ruta_archivo, 'rb') as f:
            inicio = f.read(BUFFER_SIZE)
            f.seek(0)
            scan = f.read(SCAN_SIZE)

        if es_pdf(inicio):
            return '.pdf'
        if es_xml_cabecera(inicio):
            return '.xml'
        if contiene_attacheddocument(scan):
            return '.xml'
        return None
    except Exception as e:
        logging.error(f"Error al detectar tipo de archivo {ruta_archivo}: {e}")
        return None

def sanitize_identifier(identificador):
    """Sanitiza un identificador para usarlo en nombres de archivo: deja solo letras, números, guiones y guiones bajos."""
    if not identificador:
        return None
    # Reemplazar cualquier carácter que no sea alfanumérico por guion bajo
    import re
    ident = re.sub(r'[^A-Za-z0-9\-_.]', '_', identificador)
    # Limitar longitud razonable
    return ident[:64]


def renombrar_archivo_seguro(ruta_vieja, identificador=None):
    """Renombra un archivo a su tipo correcto usando solo el identificador como nombre.
    
    Por ejemplo: 'undefined' -> 'BM0616275.xml'
    En caso de conflicto: 'BM0616275-1.xml'
    
    Args:
        ruta_vieja (str): Ruta completa al archivo a renombrar
        identificador (str, opcional): Identificador a usar como nuevo nombre
        
    Returns:
        str: Ruta al archivo renombrado, o None si hubo error
    """
    def get_next_available_path(base_path, extension):
        """Encuentra la siguiente ruta disponible agregando un contador si es necesario."""
        if not os.path.exists(base_path):
            return base_path
            
        contador = 1
        directorio = os.path.dirname(base_path)
        nombre_base = os.path.splitext(os.path.basename(base_path))[0]
        
        while True:
            nuevo_nombre = f"{nombre_base}-{contador}{extension}"
            nueva_ruta = os.path.join(directorio, nuevo_nombre)
            if not os.path.exists(nueva_ruta):
                return nueva_ruta
            contador += 1

    try:
        # Validaciones iniciales
        if not identificador:
            logging.error("Se requiere un identificador para renombrar el archivo")
            return None
            
        tipo_archivo = detectar_tipo_archivo(ruta_vieja)
        if not tipo_archivo:
            logging.error(f"No se pudo determinar el tipo de archivo para {ruta_vieja}")
            return None

        # Preparar el nuevo nombre
        directorio = os.path.dirname(ruta_vieja)
        ident_seguro = sanitize_identifier(identificador)
        ruta_base = os.path.join(directorio, f"{ident_seguro}{tipo_archivo}")
        
        # Obtener ruta disponible
        ruta_nueva = get_next_available_path(ruta_base, tipo_archivo)
        
        # Renombrar el archivo
        os.rename(ruta_vieja, ruta_nueva)
        logging.info(f"Archivo renombrado exitosamente a: {os.path.basename(ruta_nueva)}")
        return ruta_nueva

    except Exception as e:
        logging.error(f"Error al renombrar el archivo: {e}")
        return None


def _is_temporary_download(filename):
    """Detecta si un nombre de archivo corresponde a una descarga temporal (Chrome/otros)."""
    n = filename.lower()
    return n.endswith('.crdownload') or n.endswith('.part') or '.crdownload' in n or '.part' in n


def _file_is_stable(path, wait_seconds=1.0, checks=2):
    """Comprueba que el tamaño del archivo no cambie durante `checks` comprobaciones separadas por `wait_seconds`.
    Retorna True si estable (probablemente la descarga finalizó).
    """
    try:
        last_size = os.path.getsize(path)
    except OSError:
        return False

    for _ in range(checks):
        time.sleep(wait_seconds)
        try:
            new_size = os.path.getsize(path)
        except OSError:
            return False
        if new_size != last_size:
            last_size = new_size
            continue
    return True
                               

def _wait_for_downloaded_files(carpeta_descargas, expected=2, since_time=None, timeout=60):
    """Espera hasta `expected` archivos descargados que cumplan condiciones:
    - Solo busca en la carpeta 'Emitidos'.
    - No tiene extensión temporal (.crdownload/.part).
    - Fue modificado/creado después de `since_time` (si se provee).
    - Su tamaño está estable.

    Retorna la lista de rutas encontradas (puede tener menos de expected si timeout).
    """
    start = time.time()
    encontrados = []

    while (time.time() - start) < timeout and len(encontrados) < expected:
        try:
            # Solo buscar en la carpeta 'Emitidos'
            candidatos = os.listdir(DOWNLOADS_EMITIDOS)
            for nombre in candidatos:
                ruta = os.path.join(DOWNLOADS_EMITIDOS, nombre)
                if not (nombre.lower().endswith('.pdf') or nombre.lower().endswith('.xml')):
                    continue
                if _is_temporary_download(nombre):
                    continue
                if ruta not in encontrados:
                    encontrados.append(ruta)
                    if len(encontrados) >= expected:
                        break
            
            if len(encontrados) < expected:
                time.sleep(0.5)
                
        except OSError:
            time.sleep(0.5)
            continue

    return encontrados

def crear_estructura_carpetas(fecha):
    """Crea la estructura de carpetas numeradas."""
    """
    Crea la estructura de carpetas para el año/mes/día y subcarpetas PDF y XML.

    Antes la ruta estaba fija en 'Enero'. Ahora se genera dinámicamente a partir de
    la fecha (formato 'DD/MM/YYYY') y crea la carpeta del mes (en español) dentro
    de 'Comprobantes Recibidos/<AÑO>/<MES>' y luego la carpeta del día.

    Ejemplo de resultado:
    Comprobantes Recibidos/2020/Febrero/05/PDF
    Comprobantes Recibidos/2020/Febrero/05/XML
    """
    # Intentar parsear la fecha esperada 'DD/MM/YYYY'
    try:
        dt = datetime.strptime(fecha, '%d/%m/%Y')
        dia = f"{dt.day:02d}"
        mes_num = dt.month
        anio = str(dt.year)
    except Exception:
        # Si no está en el formato esperado, caer al comportamiento anterior: tomar el primer segmento como día
        parts = fecha.split('/')
        dia = parts[0] if parts else '01'
        mes_num = 1
        anio = '2021'

    # Nombres de meses en español (capitalizados como en tu estructura)
    meses = {
        1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril', 5: 'Mayo', 6: 'Junio',
        7: 'Julio', 8: 'Agosto', 9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'
    }
    nombre_mes = meses.get(mes_num, f'Mes{mes_num}')

        # Carpeta base para 'Comprobantes Recibidos' y ruta específica por año/mes/dia
    # Carpeta base para 'Comprobantes Recibidos' y ruta específica por año/mes/dia
    ruta_descargas = r"C:\Users\jperdomolc\Downloads\cambiar-aug-dic-recibidos"
    logging.debug(f"Usando ruta de descargas: {ruta_descargas}")
    carpeta_base = os.path.join(r"C:\Users\jperdomolc\Videos\Recibidos agosto-diciembre 2021\recibidos-aug-dic-2021", anio, nombre_mes)
    ruta_fecha = os.path.join(carpeta_base, dia)
    
    
    

    # Creamos las carpetas PDF y XML dentro de la carpeta numerada
    carpetas = ['PDF', 'XML']
    rutas_creadas = {}

    for carpeta in carpetas:
        ruta_completa = os.path.join(ruta_fecha, carpeta)
        os.makedirs(ruta_completa, exist_ok=True)
        rutas_creadas[carpeta] = ruta_completa

    return rutas_creadas
    

def procesar_tabla_actual(driver, fecha, progreso):
    """Procesa la tabla de resultados actualmente visible (paginación, descargas y registros).

    Esta función extrae la lógica que antes estaba inline en `procesar_descargas` para poder
    invocarla tanto en la búsqueda por día completo como por intervalos horario de 2 horas.

    Retorna True si todo se procesó correctamente, "REINICIAR" si se detectó que
    el flujo requiere reiniciar el driver, o False en caso de error.
    """
    try:
        try:
            WebDriverWait(driver, 60).until(
                EC.invisibility_of_element_located((By.CSS_SELECTOR, '.fixed-table-loading'))
            )
            logging.info("Loader de consulta desapareció, la tabla está lista para procesar.")
        except TimeoutException:
            logging.warning("El loader de consulta no desapareció tras 60 segundos. Puede que la tabla no esté lista.")

        # Crear la estructura de carpetas UNA vez para la fecha (se usará dentro del bucle)
        rutas_carpetas = crear_estructura_carpetas(fecha)
        
        # Variables de control para la paginación
        pagina_actual = 1
        
        # Esperar a que la tabla se cargue inicialmente
        try:
            WebDriverWait(driver, 15).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, '#table > tbody > tr'))
            )
        except TimeoutException:
            logging.error(f"No se encontraron resultados en la tabla para la fecha {fecha}")
            return False

        # Si hay progreso previo y quedó en una página > 1, intentar navegar allí antes de procesar
        ultimo_progreso = obtener_ultimo_progreso(fecha, progreso)
        try:
            if ultimo_progreso.get("last_page", 1) and int(ultimo_progreso.get("last_page", 1)) > 1:
                objetivo = int(ultimo_progreso.get("last_page", 1))
                logging.info(f"Se detectó progreso previo. Intentando navegar a la página {objetivo} para reanudar...")
                try:
                    # Intentar encontrar el botón de número de página y clickearlo
                    pagina_link = driver.find_element(By.XPATH, f"//ul[contains(@class,'pagination')]//li[contains(@class,'page-number')]/a[text()='{objetivo}']")
                    pagina_link.click()
                    WebDriverWait(driver, 8).until(
                        EC.text_to_be_present_in_element((By.CSS_SELECTOR, 'ul.pagination li.page-number.active a'), str(objetivo))
                    )
                    pagina_actual = objetivo
                    logging.info(f"Navegado a la página {pagina_actual} para reanudar")
                    time.sleep(1.5)
                except Exception:
                    # Fallback: usar '>' repetidamente hasta alcanzar la página objetivo o detectar wrap-around
                    logging.info("No se pudo clickear directamente el número de página; avanzando con '>' hasta alcanzar objetivo (fallback)")
                    intentos_nav = 0
                    while pagina_actual < objetivo and intentos_nav < 20:
                        try:
                            siguiente = driver.find_element(By.CSS_SELECTOR, 'li.page-next:not(.disabled) a')
                            siguiente.click()
                            time.sleep(1)
                            try:
                                activo = driver.find_element(By.CSS_SELECTOR, 'ul.pagination li.page-number.active a').text.strip()
                                pagina_actual = int(activo)
                            except Exception:
                                pass
                            intentos_nav += 1
                        except Exception:
                            break
                    logging.info(f"Posición final tras fallback de navegación: página {pagina_actual}")
        except Exception as e:
            logging.warning(f"Error intentando reanudar en página guardada: {e}")

        while True:  # Procesamos cada página
            try:
                # Obtener las filas de la página actual
                filas = WebDriverWait(driver, 10).until(
                    EC.presence_of_all_elements_located((By.CSS_SELECTOR, '#table > tbody > tr'))
                )
            except TimeoutException:
                logging.info(f"No se encontraron filas en la página {pagina_actual}")
                break
                
            if not filas:
                logging.info("No hay más registros para procesar.")
                break
                
            num_filas = len(filas)
            logging.info(f"Procesando página {pagina_actual}: {num_filas} registros encontrados para la fecha {fecha}")
            
            # Inicializar contador de errores stale element
            errores_stale_consecutivos = 0
            
            # Procesar las filas de la página actual
            for indice, fila in enumerate(filas, 1):
                try:
                    # Extraer el identificador único de la fila
                    try:
                        # Extraer valores desde los TDs: receptor (No. Identificación del Receptor) y
                        # numero_documento (No. Documento). Según la estructura de la tabla:
                        # td[3] => receptor, td[6] => numero_documento (puede contener un botón).
                        tds = fila.find_elements(By.TAG_NAME, 'td')
                        receptor = tds[3].text.strip() if len(tds) > 3 else ''
                        numero_documento = ''
                        if len(tds) > 6:
                            try:
                                # el número usualmente está dentro de un <button>
                                btn = tds[6].find_element(By.TAG_NAME, 'button')
                                numero_documento = btn.text.strip()
                            except Exception:
                                numero_documento = tds[6].text.strip()

                        # Preferir numero_documento como identificador; si no existe usar receptor; si no, fallback fila#
                        if numero_documento:
                            identificador = numero_documento
                        elif receptor:
                            identificador = receptor
                        else:
                            identificador = f"fila{pagina_actual}-{indice}"
                    except Exception:
                        identificador = f"fila{pagina_actual}-{indice}"
                    logging.info(f"Procesando documento {identificador} (fila {indice} de {num_filas} en página {pagina_actual})")

                    # Solo verificamos si el documento ya fue procesado
                    if identificador in ultimo_progreso["processed_ids"]:
                        logging.info(f"Documento {identificador} ya fue procesado previamente, saltando...")
                        continue                    # Encontramos el botón de descarga en la fila actual
                    boton_descarga = fila.find_element(By.CSS_SELECTOR, 'button[onclick*="openInvoiceFileDownloadModal"], button.btn.btn-default[onclick*="openInvoiceFileDownloadModal"]')
                    # Antes de hacer click, asegurarnos que no haya modales residuales que intercepten el click
                    try:
                        # Si existe el modal de confirmación abierto, intentar cerrarlo/esperar que desaparezca
                        modal_selector = '#download_confirmation'
                        modal_elem = driver.find_element(By.CSS_SELECTOR, modal_selector)
                        if modal_elem.is_displayed():
                            logging.info('Se detectó modal residual antes de iniciar descarga; intentando cerrarlo')
                            try:
                                # intentar cerrar con botón en el footer
                                try:
                                    btn_footer = modal_elem.find_element(By.CSS_SELECTOR, '.modal-footer button')
                                    btn_footer.click()
                                except Exception:
                                    # intentar cerrar con la X
                                    try:
                                        modal_elem.find_element(By.CSS_SELECTOR, '.close').click()
                                    except Exception:
                                        # intentar click en backdrop
                                        try:
                                            driver.find_element(By.CSS_SELECTOR, 'div.modal-backdrop').click()
                                        except Exception:
                                            # intentar enviar ESC
                                            actions = webdriver.ActionChains(driver)
                                            actions.send_keys(Keys.ESCAPE).perform()
                            except Exception:
                                pass
                            
                            # esperar a que desaparezca
                            try:
                                WebDriverWait(driver, 8).until(
                                    EC.invisibility_of_element_located((By.CSS_SELECTOR, modal_selector))
                                )
                            except Exception:
                                logging.warning('No se pudo cerrar modal residual antes de la descarga; continuando con precaución')
                    except Exception:
                        pass

                    boton_descarga.click()
                    time.sleep(2)

                    # Seleccionar formatos de descarga
                    xml_checkbox = WebDriverWait(driver, 10).until(
                        EC.presence_of_element_located((By.ID, 'xml_invoice'))
                    )

                    # Marcar siempre el XML si está disponible
                    if not xml_checkbox.is_selected():
                        xml_checkbox.click()
                        # Pequeña pausa para asegurar la interacción del checkbox
                        time.sleep(0.5)

                    # Intentar marcar PDF si está disponible
                    try:
                        pdf_checkbox = driver.find_element(By.ID, 'pdf_representation')
                        if not pdf_checkbox.is_selected():
                            pdf_checkbox.click()
                            # Pequeña pausa tras marcar el PDF
                            time.sleep(0.5)
                        archivos_esperados = 2
                    except NoSuchElementException:
                        logging.info(f"PDF no disponible para {identificador}. Continuando solo con XML.")
                        archivos_esperados = 1

                    time.sleep(1)

                    # Iniciar descarga
                    boton_continuar = driver.find_element(By.XPATH, '//*[@id="download"]')
                    boton_continuar.click()
                    # Pausa corta tras presionar continuar para que el modal/UX responda
                    time.sleep(3)
                    
                    # DETECTAR MODAL DE ERROR DESPUÉS DE INTENTAR DESCARGAR
                    logging.debug(f"Verificando modal de notificación después de click en download para {identificador}")
                    if cerrar_modal_si_aparece(driver, timeout=2):
                        logging.error(f"✗ Modal de error detectado durante descarga de {identificador} - archivo no disponible o error en servidor")
                        # Registrar como fallido
                        try:
                            nota = 'Error al descargar - Archivo no disponible o error en servidor'
                            row = extract_row_data(fila, fecha, pagina_actual, 0, identificador=identificador, nota=nota)
                            row.append('Fallido')
                            append_row_to_sheet(row)
                        except Exception as e:
                            logging.error(f"Error registrando fallo en Sheets: {e}")
                        try:
                            actualizar_progreso_documento(fecha, pagina_actual, identificador, progreso)
                        except Exception as e:
                            logging.error(f"Error actualizando progreso: {e}")
                        time.sleep(1)
                        continue  # Ir al siguiente documento

                    # Confirmar descarga
                    boton_aceptar = WebDriverWait(driver, 10).until(
                        EC.presence_of_element_located((By.CSS_SELECTOR, '#download_confirmation > div > div > div.modal-footer > button'))
                    )
                    boton_aceptar.click()
                    # Esperar a que el modal de confirmación desaparezca para evitar que bloquee futuros clicks
                    try:
                        WebDriverWait(driver, 20).until(
                            EC.invisibility_of_element_located((By.CSS_SELECTOR, '#download_confirmation'))
                        )
                    except Exception:
                        logging.warning('El modal de descarga no desapareció tras aceptar; intentando forzar cierre')
                        try:
                            # Intentar cerrar con la X o clic en backdrop
                            try:
                                driver.find_element(By.CSS_SELECTOR, '#download_confirmation .close').click()
                            except Exception:
                                try:
                                    driver.find_element(By.CSS_SELECTOR, 'div.modal-backdrop').click()
                                except Exception:
                                    try:
                                        actions = webdriver.ActionChains(driver)
                                        actions.send_keys(Keys.ESCAPE).perform()
                                    except Exception:
                                        # Como último recurso, esconder el modal mediante JS
                                        try:
                                            driver.execute_script("var m = document.querySelector('#download_confirmation'); if(m){ m.style.display='none'; } var b = document.querySelector('.modal-backdrop'); if(b){ b.parentNode.removeChild(b); }")
                                        except Exception:
                                            logging.error('No se pudo forzar el cierre del modal de descarga')
                        except Exception:
                            logging.exception('Error intentando forzar cierre del modal de descarga')
                    # Pequeña espera adicional para estabilizar la UI
                    time.sleep(0.6)

                    # DETECTAR MODAL DE NOTIFICACIÓN INMEDIATAMENTE DESPUÉS DE LA DESCARGA
                    logging.debug(f"Buscando modal de notificación después de descargar para {identificador}")
                    if cerrar_modal_si_aparece(driver):
                        logging.info(f"Modal de error detectado y cerrado para {identificador}. Registrando como fallido")
                        # Registrar intento fallido en Google Sheets
                        try:
                            nota = 'Error en descarga - Modal de notificación detectado'
                            row = extract_row_data(fila, fecha, pagina_actual, 0, identificador=identificador, nota=nota)
                            row.append('Fallido')
                            appended = append_row_to_sheet(row)
                            if not appended:
                                logging.warning(f"No se pudo escribir en Sheets para {identificador}")
                        except Exception as e:
                            logging.error(f"Error registrando en Sheets para {identificador}: {e}")
                        # Marcar como procesado (fallido)
                        try:
                            actualizar_progreso_documento(fecha, pagina_actual, identificador, progreso)
                        except Exception as e:
                            logging.error(f"Error actualizando progress.json para {identificador}: {e}")
                        # Pausa antes de continuar con el siguiente documento
                        time.sleep(1)
                        continue  # Ir al siguiente documento
                    

                    # Detectar si aparece el modal de "Cargando" y si se queda pegado
                    inicio_espera = time.time()
                    timeout_carga = 15  # Máximo 15 segundos esperando el modal de carga
                    while time.time() - inicio_espera < timeout_carga:
                        try:
                            modal_cargando = driver.find_element(By.CSS_SELECTOR, 'div.modal-body img[src*="loading.gif"]')
                            if modal_cargando.is_displayed():
                                time.sleep(2)  # Esperar un poco por si termina solo
                                continue
                            break  # Si no está visible, continuamos
                        except NoSuchElementException:
                            break  # Si no existe el modal, continuamos

                    # Si después del timeout sigue el modal de carga, hacer click fuera para cerrarlo y registrar en Sheets como Fallido
                    try:
                        modal_cargando = driver.find_element(By.CSS_SELECTOR, 'div.modal-body img[src*="loading.gif"]')
                        if modal_cargando.is_displayed():
                            logging.warning(f"Modal de carga se quedó abierto para {identificador} - intentando cerrar")
                            # Registrar intento fallido en Google Sheets para trazabilidad
                            try:
                                nota = 'Modal de carga se quedó abierto'
                                row = extract_row_data(fila, fecha, pagina_actual, 0, identificador=identificador, nota=nota)
                                row.append('Fallido')
                                appended = append_row_to_sheet(row)
                                if not appended:
                                    logging.warning(f"No se pudo escribir en Sheets la fila de modal de carga fallido para {identificador}")
                            except Exception as e:
                                logging.error(f"Error registrando en Sheets (modal de carga fallido) para {identificador}: {e}")
                            # Marcar el identificador como procesado (fallido) para no repetirlo en ejecuciones futuras
                            try:
                                actualizar_progreso_documento(fecha, pagina_actual, identificador, progreso)
                            except Exception as e:
                                logging.error(f"Error actualizando progress.json para fallido {identificador}: {e}")
                            # Click en el fondo del modal para cerrarlo
                            try:
                                modal_backdrop = driver.find_element(By.CSS_SELECTOR, 'div.modal-backdrop')
                                modal_backdrop.click()
                            except:
                                # Si no podemos hacer click en el backdrop, click en el body
                                driver.find_element(By.TAG_NAME, 'body').click()
                            time.sleep(2)
                            continue  # Seguir con la siguiente fila
                    except NoSuchElementException:
                        pass  # Si no existe el modal, continuamos normal

                    # Detectar si apareció un modal de error/notification (por ejemplo: "ERROR AL OBTENER EL ARCHIVO")
                    try:
                        # Buscamos el span con id 'mensaje' dentro de cualquier modal
                        error_span = WebDriverWait(driver, 2).until(
                            EC.presence_of_element_located((By.CSS_SELECTOR, 'div.modal .modal-body #mensaje'))
                        )
                        texto_error = (error_span.text or '').strip()
                        if texto_error:
                            logging.warning(f"Se detectó modal de notificación para {identificador}: {texto_error[:120]}")
                            # Intentar cerrar el modal usando el botón 'Aceptar' en el footer
                            try:
                                aceptar_btn = driver.find_element(By.CSS_SELECTOR, 'div.modal-footer button')
                                aceptar_btn.click()
                            except Exception:
                                # Fallback: intentar cerrar con la X o click en el backdrop/body
                                try:
                                    driver.find_element(By.CSS_SELECTOR, '.modal .close').click()
                                except Exception:
                                    try:
                                        driver.find_element(By.CSS_SELECTOR, 'div.modal-backdrop').click()
                                    except Exception:
                                        driver.find_element(By.TAG_NAME, 'body').click()
                            time.sleep(1)
                            # Saltar al siguiente registro ya que hubo un error en la obtención
                            logging.info(f"Saltando {identificador} por error en obtención")
                            continue
                    except TimeoutException:
                        # No apareció el modal de error; continuar normalmente
                        pass

                    # Esperar y procesar descargas
                    carpeta_descargas = os.path.join(os.path.expanduser('~'), 'Downloads')
                    descarga_inicio = time.time()

                    rutas_encontradas = _wait_for_downloaded_files(
                        carpeta_descargas,
                        expected=archivos_esperados,
                        since_time=descarga_inicio,
                        timeout=60
                    )

                    # --- INICIO LÓGICA INTEGRADA ---
                    # --- INICIO LÓGICA INTEGRADA (CORREGIDA) ---
                    archivos_procesados = 0
                    archivos_encontrados = []

                    # 1. Detectar archivos descargados (undefined + PDF/XML recientes)
                    if rutas_encontradas:
                        archivos_encontrados.extend(rutas_encontradas)

                    for nombre in os.listdir(carpeta_descargas):
                        ruta = os.path.join(carpeta_descargas, nombre)
                        try:
                            mtime = os.path.getmtime(ruta)
                        except Exception:
                            continue
                        if mtime < descarga_inicio - 5:
                            continue
                        if not (nombre.lower().endswith('.pdf') or nombre.lower().endswith('.xml')):
                            continue
                        if _is_temporary_download(nombre):
                            continue
                        if ruta not in archivos_encontrados:
                            archivos_encontrados.append(ruta)

                    # 2. EXTRAER DATOS REALES DE LA FILA
                    numero_documento = ""
                    receptor_id = ""

                    try:
                        tds = fila.find_elements(By.TAG_NAME, 'td')
                        # Columna 4 → No. Identificación del Receptor (índice 3)
                        if len(tds) > 2:
                            receptor_id = tds[2].text.strip()
                        # Columna 7 → No. Documento (índice 6) → dentro de <button> que contiene <a>
                        if len(tds) > 6:
                            celda_doc = tds[6]
                            try:
                                btn = celda_doc.find_element(By.TAG_NAME, 'button')
                                numero_documento = btn.text.strip()
                                if not numero_documento:                     # si el botón está vacío, buscar en <a>
                                    try:
                                        a_tag = btn.find_element(By.TAG_NAME, 'a')
                                        numero_documento = a_tag.text.strip()
                                    except:
                                        pass
                            except:
                                numero_documento = celda_doc.text.strip()
                    except Exception as e:
                        logging.warning(f"No se pudieron extraer datos de la fila: {e}")

                    # 3. CONSTRUIR NOMBRE: NoDocumento_ReceptorID
                    if numero_documento and receptor_id:
                        nombre_base = f"{numero_documento}_{receptor_id}"
                    elif numero_documento:
                        nombre_base = numero_documento
                    elif receptor_id:
                        nombre_base = receptor_id
                    else:
                        nombre_base = identificador          # fallback

                    nombre_seguro = sanitize_identifier(nombre_base)

                    # 4. MOVER Y RENOMBRAR ARCHIVOS (REFACTORIZADO - CORREGIDO)
                    for ruta_archivo in archivos_encontrados:
                        tipo_archivo = detectar_tipo_archivo(ruta_archivo)
                        if tipo_archivo not in ['.pdf', '.xml']:
                            logging.warning(f"Archivo con tipo no reconocido: {ruta_archivo}")
                            continue

                        try:
                            # Determinar carpeta destino según tipo
                            carpeta_destino = rutas_carpetas['PDF'] if tipo_archivo == '.pdf' else rutas_carpetas['XML']
                            
                            # Preparar nombre final seguro: nombre_base + extensión
                            nombre_seguro = sanitize_identifier(nombre_base)
                            ruta_destino = os.path.join(carpeta_destino, f"{nombre_seguro}{tipo_archivo}")
                            
                            # Evitar sobrescritura: agregar contador si ya existe
                            contador = 1
                            ruta_final = ruta_destino
                            while os.path.exists(ruta_final):
                                ruta_final = os.path.join(carpeta_destino, f"{nombre_seguro}-{contador}{tipo_archivo}")
                                contador += 1
                            
                            # MOVER y RENOMBRAR de una sola vez
                            shutil.move(ruta_archivo, ruta_final)
                            logging.info(f"✓ Archivo movido y renombrado: {os.path.basename(ruta_archivo)} → {os.path.basename(ruta_final)}")
                            logging.info(f"  Ubicación final: {ruta_final}")
                            archivos_procesados += 1
                            
                        except Exception as e:
                            logging.error(f"Error moviendo/renombrando {os.path.basename(ruta_archivo)} a {carpeta_destino}: {e}")
                            continue

                    # 5. REGISTRAR RESULTADO EN HOJA Y PROGRESO
                    if archivos_procesados > 0:
                        actualizar_progreso_documento(fecha, pagina_actual, identificador, progreso)
                        row = extract_row_data(fila, fecha, pagina_actual, archivos_procesados,
                                            identificador=identificador, nota='')
                        row.append('Exitoso')
                        append_row_to_sheet(row)
                    else:
                        nota = 'No se descargaron archivos'
                        row = extract_row_data(fila, fecha, pagina_actual, 0,
                                            identificador=identificador, nota=nota)
                        row.append('Fallido')
                        append_row_to_sheet(row)
                        actualizar_progreso_documento(fecha, pagina_actual, identificador, progreso)

                    time.sleep(1)
                except Exception as e:
                    logging.error(f"Error procesando documento en página {pagina_actual}, fila {indice}: {e}")
                    
                    # Verificar si es un error de stale element
                    if "stale element reference" in str(e):
                        errores_stale_consecutivos += 1
                        if errores_stale_consecutivos >= 3:
                            logging.warning("Detectados 3 o más errores stale element consecutivos. Forzando reinicio del proceso...")
                            # Simular una interrupción controlada
                            guardar_progreso(progreso)  # Guardar el progreso actual
                            driver.quit()  # Cerrar el navegador actual
                            return "REINICIAR"  # Señal especial para reiniciar
                    else:
                        errores_stale_consecutivos = 0  # Resetear contador si no es stale element
                    
                    try:
                        driver.find_element(By.CSS_SELECTOR, '.modal .close').click()
                        time.sleep(1)
                    except:
                        pass
                    continue

            # Al terminar todas las filas de la página actual
            logging.info(f"Completado el procesamiento de la página {pagina_actual}")

            # Navegación de paginación: evitamos usar el botón 'last' (>>) porque puede saltar y confundir
            # Comportamiento deseado: procesar los números visibles (por ejemplo 1..5), luego hacer click en '>'
            # para cargar el siguiente bloque; si al avanzar la página activa vuelve a 1 o a un número
            # menor o igual al actual, asumimos que la paginación terminó y salimos.

            try:
                # Obtener el número de página activo actual (si está disponible en la UI)
                try:
                    activo_elem = driver.find_element(By.CSS_SELECTOR, 'ul.pagination li.page-number.active a')
                    activo_text = activo_elem.text.strip()
                    pagina_actual = int(activo_text)
                except Exception:
                    # Si no podemos leerlo, mantenemos el valor que tengamos
                    logging.debug('No se pudo leer la página activa; manteniendo pagina_actual actual')

                # Intentar avanzar a la siguiente página visible
                try:
                    siguiente = driver.find_element(By.CSS_SELECTOR, 'li.page-next:not(.disabled) a')
                except NoSuchElementException:
                    logging.info("No hay más páginas disponibles (botón 'siguiente' deshabilitado)")
                    break

                # Click en '>' para avanzar
                siguiente.click()
                time.sleep(1)  # pequeña espera para que la paginación actualice

                # Leer el nuevo número de página activo y decidir
                try:
                    nuevo_activo = WebDriverWait(driver, 8).until(
                        EC.presence_of_element_located((By.CSS_SELECTOR, 'ul.pagination li.page-number.active a'))
                    )
                    nuevo_text = nuevo_activo.text.strip()
                    try:
                        nuevo_num = int(nuevo_text)
                    except Exception:
                        logging.warning(f"Número de página activo no numérico: '{nuevo_text}' -> finalizando paginación para evitar bucle")
                        break

                    logging.info(f"Navegación: página anterior={pagina_actual}, nueva={nuevo_num}")

                    # Si la paginación volvió a 1 o a un número menor o igual al actual, asumimos fin
                    if nuevo_num <= pagina_actual:
                        logging.info("La paginación volvió a un número menor o igual al actual; asumiendo fin de paginación.")
                        break

                    # Si avanzó correctamente, actualizamos página_actual y esperamos la recarga
                    pagina_actual = nuevo_num
                    time.sleep(1)
                    logging.info(f"Navegando a la página {pagina_actual}")

                except TimeoutException:
                    logging.warning("No se pudo detectar el número de página activo después de avanzar; finalizando para evitar bucle.")
                    break

            except Exception as e:
                logging.warning(f"Error durante la navegación de paginación: {e}")
                break

        # Marcar la fecha como procesada
        logging.info(f"Finalizando paginación para la fecha {fecha}.")
        marcar_fecha_procesada(fecha, progreso)

        logging.info(f"Proceso de descarga completado para la fecha {fecha}")
        return True
        
    except Exception as e:
        logging.error(f"Error procesando la tabla actual para la fecha {fecha}: {e}")
        return False

    
def procesar_descargas(driver, fecha, progreso):
    """Procesa las descargas para una fecha específica, dividiendo por horas si es necesario."""
    try:
        logging.info(f"--- Iniciando proceso para fecha: {fecha} ---")
        
        # 1. Configurar Fechas (Desde y Hasta)
        for campo_id in ['fechaDesde', 'fechaHasta']:
            campo = WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.ID, campo_id)))
            # Usar CONTROL+A y BACKSPACE para limpiar campos con máscara
            campo.click()
            campo.send_keys(Keys.CONTROL + "a")
            campo.send_keys(Keys.BACKSPACE)
            campo.send_keys(fecha)
            campo.send_keys(Keys.RETURN)
            time.sleep(0.5)

# 2. ITERAR POR RANGOS DE 30 MINUTOS (00:00-00:30, 00:30-01:00, ..., 23:30-24:00)
        logging.info("Procesando la fecha por intervalos de 30 minutos")

        # Usamos un rango total de minutos (0 a 1440 minutos en un día) con saltos de 30
        for m in range(0, 1440, 30):
            # Calculamos horas y minutos para el inicio
            h_inicio, m_inicio = divmod(m, 60)
            h_desde = f"{h_inicio:02d}:{m_inicio:02d}"
            
            # Calculamos horas y minutos para el fin
            prox_m = m + 30
            h_fin, m_fin = divmod(prox_m, 60)
            
            # Manejo especial para el cierre a las 24:00
            h_hasta = f"{h_fin:02d}:{m_fin:02d}" if prox_m < 1440 else "24:00"

            logging.info(f"==> Procesando rango horario: {h_desde} a {h_hasta}")

            # Llenar inputs de hora (limpieza profunda para cajas con máscara)
            for id_campo, valor in [('horaDesde', h_desde), ('horaHasta', h_hasta)]:
                try:
                    input_h = WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.ID, id_campo)))
                    input_h.click()
                    input_h.send_keys(Keys.CONTROL + "a")
                    input_h.send_keys(Keys.BACKSPACE)
                    input_h.send_keys(valor)
                    time.sleep(0.3)
                except Exception as e:
                    logging.warning(f"No se pudo setear {id_campo} a {valor}: {e}")

            # Clic en Buscar para aplicar el filtro horario
            try:
                boton_buscar_rango = WebDriverWait(driver, 20).until(
                    EC.element_to_be_clickable((By.XPATH, '//button[@id="buscar" and contains(@onclick, "doSubmit")]'))
                )
                driver.execute_script("arguments[0].click();", boton_buscar_rango)
                logging.info(f"Búsqueda ejecutada para rango {h_desde}-{h_hasta}")
                time.sleep(2)
                
                # Detectar si aparece el modal de notificación después de buscar
                cerrar_modal_si_aparece(driver)
                
            except Exception as e:
                logging.error(f"No se pudo clicar Buscar para rango {h_desde}-{h_hasta}: {e}")
                # Intentamos continuar con el siguiente rango
                continue

            # Esperar que cualquier loader desaparezca
            try:
                WebDriverWait(driver, 60).until(EC.invisibility_of_element_located((By.CSS_SELECTOR, '.fixed-table-loading')))
                time.sleep(1.5)
            except TimeoutException:
                logging.warning(f"Loader persistente tras buscar rango {h_desde}-{h_hasta}; intentando procesar de todas formas")

            # Procesar la tabla para este rango
            try:
                resultado = procesar_tabla_actual(driver, fecha, progreso)
                if resultado == "REINICIAR":
                    logging.info("Se solicitó reinicio desde procesar_tabla_actual")
                    return "REINICIAR"
            except Exception as e:
                logging.error(f"Error al procesar rango {h_desde}-{h_hasta}: {e}")
                # Continuar con el siguiente rango
                continue

        # Al completar todos los rangos, marcar la fecha como procesada
        marcar_fecha_procesada(fecha, progreso)
        logging.info(f"Completado procesamiento por intervalos para la fecha {fecha}")
        return True

    except Exception as e:
        logging.error(f"Error crítico en procesar_descargas: {e}")
        return False
    
def login(driver):
    """Realiza el proceso de login en el sitio."""
    try:
        driver.maximize_window()
        logging.info("WebDriver iniciado y maximizado.")
        driver.set_script_timeout(180)
        driver.get('https://cenf.cen.biz/site/')
        time.sleep(2)
        
        user_input = WebDriverWait(driver, 50).until(
            EC.presence_of_element_located((By.XPATH, '//*[@id="username"]'))
        )

        pass_input = driver.find_element(By.XPATH, '//*[@id="password"]')
        user_input.send_keys('javier_perdomo@copservir.com')
        pass_input.send_keys('Cl4v3123*')
        time.sleep(2)
        # Simulamos 4 tabuladores y un Enter
        actions = webdriver.ActionChains(driver)
        for _ in range(2):
            actions.send_keys(Keys.TAB)
        actions.send_keys(Keys.RETURN)
        actions.perform()
        time.sleep(30)
        
        # Click directo en el botón de login
        login_button = driver.find_element(By.XPATH, '//*[@id="button-login"]')
        login_button.click()
        time.sleep(1)  # Aumentamos el tiempo de espera para asegurar que la página cargue
        
        # Click en el primer botón del menú
        first_menu = driver.find_element(By.CSS_SELECTOR, 'body > section > div.leftpanel > div.leftpanelinner > ul > li:nth-child(2) > a')
        first_menu.click()
        time.sleep(1)
        
        # Click en el segundo botón del submenú
        second_menu = driver.find_element(By.CSS_SELECTOR, 'body > section > div.leftpanel > div.leftpanelinner > ul > li.nav-parent.nav-active > ul > li:nth-child(5) > a')
        second_menu.click()
        time.sleep(1)  # Esperamos a que cargue la página
        
        # Seleccionamos "Comprobantes Recibidos" del dropdown
        from selenium.webdriver.support.ui import Select
        dropdown = Select(driver.find_element(By.ID, 'queryType'))
        dropdown.select_by_value('VOUCHERS_RECEIVED')
        time.sleep(1.5)


        # Cargar progreso
        global CURRENT_PROGRESS
        progreso = cargar_progreso()
        CURRENT_PROGRESS = progreso

        # Registrar handler para guardar el progreso si el proceso se termina (Ctrl-C o cierre)
        def _handle_exit(signum=None, frame=None):
            try:
                logging.info(f"Se recibió señal {signum}; guardando progreso antes de salir...")
                if CURRENT_PROGRESS is not None:
                    guardar_progreso(CURRENT_PROGRESS)
            except Exception as e:
                logging.error(f"Error al guardar progreso en exit handler: {e}")

        # Registrar atexit y señales comunes
        atexit.register(lambda: guardar_progreso(CURRENT_PROGRESS) if CURRENT_PROGRESS is not None else None)
        try:
            signal.signal(signal.SIGINT, _handle_exit)
        except Exception:
            pass
        try:
            signal.signal(signal.SIGTERM, _handle_exit)
        except Exception:
            pass
        
        # Configuración de fechas
        fecha_inicial = datetime.strptime('01/08/2021', '%d/%m/%Y') 
        
        # Procesar desde el inicio de 2021 hasta el 31/07/2021 (inclusive)
        fecha_final = datetime.strptime('31/12/2021', '%d/%m/%Y')

        # ITERAR POR TODAS LAS FECHAS EN ORDEN SECUENCIAL (sin saltos)
        # Solo procesar fechas que NO estén marcadas como "completed"
        fecha_actual = fecha_inicial
        logging.info(f"Procesando todas las fechas de {fecha_inicial.strftime('%d/%m/%Y')} a {fecha_final.strftime('%d/%m/%Y')} en orden secuencial")
        
        intentos_maximos = 3  # Número máximo de intentos por fecha
        
        while fecha_actual <= fecha_final:
            fecha_str = fecha_actual.strftime('%d/%m/%Y')
            
            # Verificar si esta fecha ya fue completada
            if fecha_ya_procesada(fecha_str, progreso):
                logging.info(f"Fecha {fecha_str} ya fue completada previamente, saltando...")
                fecha_actual += timedelta(days=1)
                continue
            
            logging.info(f"Procesando fecha: {fecha_str}")
            
            intentos = 0
            exito = False
            
            while intentos < intentos_maximos and not exito:
                try:
                    resultado = procesar_descargas(driver, fecha_str, progreso)
                    if resultado == "REINICIAR":
                        logging.info("Reiniciando el proceso completo debido a errores stale element...")
                        driver.quit()
                        driver = iniciar_driver()
                        login(driver)  # Volver a hacer login
                        continue  # Reintentar la fecha actual
                    elif resultado:
                        exito = True
                        logging.info(f"✓ Fecha {fecha_str} procesada exitosamente")
                        fecha_actual += timedelta(days=1)
                        time.sleep(3)  # Pausa entre fechas exitosas
                    else:
                        intentos += 1
                        if intentos < intentos_maximos:
                            logging.warning(f"Reintentando fecha {fecha_str} (intento {intentos + 1}/{intentos_maximos})")
                            time.sleep(10)  # Espera antes del reintento
                        else:
                            logging.error(f"No se pudo procesar la fecha {fecha_str} después de {intentos_maximos} intentos")
                            fecha_actual += timedelta(days=1)  # Avanzar a la siguiente fecha
                except Exception as e:
                    logging.error(f"Error procesando fecha {fecha_str}: {e}")
                    intentos += 1
                    if intentos >= intentos_maximos:
                        logging.error(f"Máximo de intentos alcanzado para {fecha_str}. Avanzando a la siguiente fecha.")
                        fecha_actual += timedelta(days=1)  # Avanzar a la siguiente fecha
                    time.sleep(10)
            
        logging.info("Proceso de descarga completado para todas las fechas")
        
    except (TimeoutException, NoSuchElementException) as e:
        logging.error(f"Error en login o navegación: {e}")
        raise


def main():
    """Función principal del script."""
    driver = None
    try:
        driver = iniciar_driver()
        login(driver)
    except Exception as e:
        logging.error(f"Error en la ejecución: {e}")
        raise
    finally:
        try:
            driver.quit()
        except Exception:
            pass

if __name__ == '__main__':
    main()

def mover_y_renombrar_archivos(identificador, carpeta_destino_base):
    """Mueve archivos desde Downloads/Emitidos a la carpeta de destino y los renombra.
    
    Args:
        identificador (str): Identificador del documento para el nuevo nombre
        carpeta_destino_base (str): Ruta base de destino (ej: carpeta del día creada por crear_estructura_carpetas)
        
    Returns:
        dict: {'pdf': ruta_pdf_final, 'xml': ruta_xml_final} o {} si no encuentra archivos
    """
    carpeta_descargas = DOWNLOADS_EMITIDOS
    archivos_movidos = {}
    time.sleep(2)
    try:
        # Esperar a que aparezcan los archivos descargados
        archivos_encontrados = _wait_for_downloaded_files(
            carpeta_descargas,
            expected=2,
            since_time=time.time(),
            timeout=30
        )
        
        if not archivos_encontrados:
            logging.warning(f"No se encontraron archivos descargados para {identificador}")
            return {}
        
        logging.info(f"Se encontraron {len(archivos_encontrados)} archivo(s) para mover")
        
        # Procesar cada archivo encontrado
        for ruta_origen in archivos_encontrados:
            try:
                # Detectar tipo de archivo
                tipo_archivo = detectar_tipo_archivo(ruta_origen)
                if not tipo_archivo:
                    logging.warning(f"No se pudo detectar tipo de archivo: {ruta_origen}")
                    continue
                
                # Determinar carpeta destino según tipo
                tipo_carpeta = 'PDF' if tipo_archivo == '.pdf' else 'XML'
                ruta_carpeta_tipo = os.path.join(carpeta_destino_base, tipo_carpeta)
                
                # Asegurar que la carpeta existe
                os.makedirs(ruta_carpeta_tipo, exist_ok=True)
                
                # Preparar nombre seguro
                ident_seguro = sanitize_identifier(identificador)
                ruta_destino_base = os.path.join(ruta_carpeta_tipo, f"{ident_seguro}{tipo_archivo}")
                
                # Obtener ruta disponible (sin conflictos)
                def get_next_available_path(base_path, extension):
                    if not os.path.exists(base_path):
                        return base_path
                    contador = 1
                    directorio = os.path.dirname(base_path)
                    nombre_base = os.path.splitext(os.path.basename(base_path))[0]
                    while True:
                        nuevo_nombre = f"{nombre_base}-{contador}{extension}"
                        nueva_ruta = os.path.join(directorio, nuevo_nombre)
                        if not os.path.exists(nueva_ruta):
                            return nueva_ruta
                        contador += 1
                
                ruta_final = get_next_available_path(ruta_destino_base, tipo_archivo)
                
                # Mover archivo
                shutil.move(ruta_origen, ruta_final)
                logging.info(f"Archivo movido: {ruta_origen} -> {ruta_final}")
                
                # Guardar en diccionario de resultados
                if tipo_archivo == '.pdf':
                    archivos_movidos['pdf'] = ruta_final
                else:
                    archivos_movidos['xml'] = ruta_final
                    
            except Exception as e:
                logging.error(f"Error procesando archivo {ruta_origen}: {e}")
                continue
        
        return archivos_movidos
        
    except Exception as e:
        logging.error(f"Error en mover_y_renombrar_archivos: {e}")
        return {}