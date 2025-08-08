import traceback
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.common.action_chains import ActionChains
import sqlite3
from datetime import datetime, timedelta
import time
import pandas as pd
import os
from selenium.webdriver.common.keys import Keys
import openpyxl
import unicodedata
import re
import logging
from selenium.common.exceptions import TimeoutException

class CotizadorUnificado:
    def __init__(self):
        logging.basicConfig(filename='selenium_debug.log', level=logging.DEBUG, format='%(asctime)s %(levelname)s:%(message)s')
        self.logger = logging.getLogger(__name__)
        self.logger.debug('Inicializando CotizadorUnificado')
        self.conn = sqlite3.connect('cotizaciones.db', check_same_thread=False)
        self.crear_tabla()
        self.df = self.cargar_excel()
        self.driver = None
        self.wait = None

    def inicializar_navegador(self):
        if self.driver is None:
            chrome_options = Options()
            # Comentar temporalmente el modo headless
            # chrome_options.add_argument("--headless=new")
            chrome_options.add_argument("--start-maximized")  # Ventana visible
            chrome_options.add_experimental_option("detach", True)  # Mantener abierto
            self.driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=chrome_options)
            self.wait = WebDriverWait(self.driver, 20)
            print("[MODO PRUEBAS] Navegador visible activado")
            
            
    def esperar_y_hacer_clic(self, selector, tipo=By.CSS_SELECTOR, timeout=20):
        try:
            elemento = WebDriverWait(self.driver, timeout).until(EC.element_to_be_clickable((tipo, selector)))
            self.driver.execute_script("arguments[0].click();", elemento)
            return True
        except Exception as e:
            print(f"Error al hacer clic en {selector}: {str(e)}")
            return False

    def hacer_clic_con_scroll(self, elemento):
        try:
            self.driver.execute_script("arguments[0].scrollIntoView(true);", elemento)
            time.sleep(1)
            self.driver.execute_script("arguments[0].click();", elemento)
            return True
        except Exception as e:
            print(f"Error al hacer clic en botón: {e}")
            return False

    def normalizar_texto(self, texto):
        """Normaliza el texto eliminando tildes, caracteres especiales y convirtiendo a mayúsculas"""
        if not isinstance(texto, str):
            return texto
        # Normalizar NFD y eliminar diacríticos
        texto_normalizado = unicodedata.normalize('NFD', texto)
        texto_normalizado = re.sub(r'[\u0300-\u036f]', '', texto_normalizado)
        # Convertir a mayúsculas y eliminar caracteres especiales
        texto_normalizado = texto_normalizado.upper()
        texto_normalizado = re.sub(r'[^\w\s]', '', texto_normalizado)
        return texto_normalizado

    def seleccionar_ciudad(self, campo_id, ciudad):
        # Normalizar la ciudad para la búsqueda interna, pero mantener el formato original para la UI
        ciudad_original = ciudad
        ciudad_normalizada = self.normalizar_texto(ciudad)
        
        campo = self.wait.until(EC.element_to_be_clickable((By.ID, campo_id)))
        campo.click()
        campo.clear()
        campo.send_keys(ciudad_original)  # Usar el formato original para la interfaz
        opciones_xpath = "//ul[contains(@class, 'ui-autocomplete')]/li"
        self.wait.until(EC.presence_of_element_located((By.XPATH, opciones_xpath)))
        time.sleep(1)
        campo.send_keys(Keys.ARROW_DOWN)
        campo.send_keys(Keys.ENTER)
        time.sleep(1)

    def crear_tabla(self):
        with self.conn:
            self.conn.execute('''
                CREATE TABLE IF NOT EXISTS cotizaciones (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    empresa TEXT,
                    origen TEXT,
                    destino TEXT,
                    peso REAL,
                    valor_declarado REAL,
                    precio REAL,
                    fecha TIMESTAMP,
                    servicio TEXT,
                    tiempo_entrega TEXT,
                    transporte TEXT,
                    fecha_consulta TIMESTAMP
                )
            ''')

    def guardar_cotizacion(self, empresa, origen, destino, peso, valor_declarado, precio, servicio, tiempo_entrega, transporte):
        # Normalizar origen y destino antes de guardar
        origen_normalizado = self.normalizar_texto(origen)
        destino_normalizado = self.normalizar_texto(destino)
        
        with self.conn:
            self.conn.execute('''
                INSERT INTO cotizaciones (empresa, origen, destino, peso, valor_declarado, precio, fecha, servicio, tiempo_entrega, transporte, fecha_consulta)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (empresa, origen_normalizado, destino_normalizado, peso, valor_declarado, precio, datetime.now(), servicio, tiempo_entrega, transporte, datetime.now()))
    def cargar_excel(self):
        columnas = ['fecha', 'empresa', 'origen', 'destino', 'servicio', 'tiempo_entrega', 'transporte', 'peso', 'valor_declarado', 'precio']
        if os.path.exists('cotizaciones.xlsx'):
            return pd.read_excel('cotizaciones.xlsx')
        return pd.DataFrame(columns=columnas)

    def guardar_en_excel(self):
        try:
            with pd.ExcelWriter('cotizaciones.xlsx', mode='w', engine='openpyxl') as writer:
                self.df.to_excel(writer, index=False)
            print("✅ Cotizaciones guardadas en 'cotizaciones.xlsx'")
        except Exception as e:
            print(f"⚠️ Error guardando en Excel: {str(e)}")

    def verificar_cotizacion_existente(self, empresa, origen, destino, peso, valor_declarado):
        """Verifica si ya existe una cotización en la base de datos para los parámetros dados
        Implementa una búsqueda más robusta que no depende exclusivamente de la normalización actual"""
        self.logger.debug(f'Verificando cotización existente: {empresa}, {origen}->{destino}, {peso}kg, ${valor_declarado}')
        try:
            # Normalizar origen y destino para la búsqueda en la base de datos
            origen_normalizado = self.normalizar_texto(origen)
            destino_normalizado = self.normalizar_texto(destino)
            self.logger.debug(f'Buscando con Origen Normalizado: {origen_normalizado}, Destino Normalizado: {destino_normalizado}')
            
            cursor = self.conn.cursor()
            
            # Método 1: Búsqueda exacta con normalización actual
            cursor.execute(
                "SELECT * FROM cotizaciones WHERE empresa=? AND origen=? AND destino=? AND peso=? AND valor_declarado=?", 
                (empresa, origen_normalizado, destino_normalizado, peso, valor_declarado)
            )
            resultados = cursor.fetchall()
            
            # Si no hay resultados, intentar búsqueda alternativa
            if not resultados:
                # Método 2: Búsqueda por coincidencia parcial en origen/destino
                # Esto ayuda cuando cambian las reglas de normalización
                cursor.execute(
                    """SELECT * FROM cotizaciones 
                       WHERE empresa=? AND peso=? AND valor_declarado=? AND 
                       (origen LIKE ? OR ? LIKE origen) AND 
                       (destino LIKE ? OR ? LIKE destino)""", 
                    (empresa, peso, valor_declarado, 
                     f"%{origen_normalizado}%", f"%{origen_normalizado}%",
                     f"%{destino_normalizado}%", f"%{destino_normalizado}%")
                )
                resultados = cursor.fetchall()
            
            if resultados:
                self.logger.info(f"✅ Cotización existente encontrada para {empresa} con origen={origen}, destino={destino}, peso={peso}kg, valor={valor_declarado}")
                # print(f"✅ Cotización existente para {empresa} con origen={origen}, destino={destino}, peso={peso}kg, valor={valor_declarado}") # Reemplazado por logging
                # Guardar en checkpoint para mantener consistencia
                self._actualizar_checkpoint(empresa, origen, destino, peso, valor_declarado, resultados)
                return resultados
            else:
                self.logger.info(f"❌ No existe cotización para {empresa} con origen={origen}, destino={destino}, peso={peso}kg, valor={valor_declarado}")
                # print(f"❌ No existe cotización para {empresa} con origen={origen}, destino={destino}, peso={peso}kg, valor={valor_declarado}") # Reemplazado por logging
                return None
        except Exception as e:
            self.logger.error(f"Error al verificar cotización existente: {str(e)}", exc_info=True)
            # print(f"Error al verificar cotización existente: {str(e)}") # Reemplazado por logging
            # traceback.print_exc() # Reemplazado por logging
            return None
            
    def _actualizar_checkpoint(self, empresa, origen, destino, peso, valor_declarado, resultados):
        """Actualiza el checkpoint para mantener consistencia entre diferentes normalizaciones"""
        self.logger.debug(f'Actualizando checkpoint para {empresa}, {origen}->{destino}, {peso}kg, ${valor_declarado}')
        try:
            # Asegurar que tenemos la normalización más reciente
            origen_normalizado = self.normalizar_texto(origen)
            destino_normalizado = self.normalizar_texto(destino)
            
            # Verificar si necesitamos actualizar los registros
            for resultado in resultados:
                id_registro = resultado[0]
                origen_guardado = resultado[2]
                destino_guardado = resultado[3]
                
                # Si la normalización ha cambiado, actualizar el registro
                if origen_guardado != origen_normalizado or destino_guardado != destino_normalizado:
                    with self.conn:
                        self.conn.execute(
                            "UPDATE cotizaciones SET origen=?, destino=? WHERE id=?",
                            (origen_normalizado, destino_normalizado, id_registro)
                        )
                    self.logger.info(f"Checkpoint actualizado para ID {id_registro}: {origen_guardado}->{origen_normalizado}, {destino_guardado}->{destino_normalizado}")
                    # print(f"Checkpoint actualizado para ID {id_registro}: {origen_guardado}->{origen_normalizado}, {destino_guardado}->{destino_normalizado}") # Reemplazado por logging
        except Exception as e:
            self.logger.error(f"Error al actualizar checkpoint: {str(e)}", exc_info=True)
            # print(f"Error al actualizar checkpoint: {str(e)}") # Reemplazado por logging
            # traceback.print_exc() # Reemplazado por logging
    
    def cotizar_servientrega(self, origen, destino, peso, valor_declarado=50000):
        self.logger.info(f'Iniciando cotización Servientrega: {origen}->{destino}, {peso}kg, ${valor_declarado}')
        # Normalizar origen y destino
        origen_normalizado = self.normalizar_texto(origen)
        destino_normalizado = self.normalizar_texto(destino)
        
        # # Verificar si ya existe la cotización en la base de datos
        # resultados_existentes = self.verificar_cotizacion_existente('Servientrega', origen_normalizado, destino_normalizado, peso, valor_declarado)
        # if resultados_existentes:
        #     # Convertir los resultados existentes al formato esperado
        #     datos_cotizacion = []
        #     for res in resultados_existentes:
        #         datos_cotizacion.append((res[8], res[9], res[10], res[6]))
        #     return datos_cotizacion
            
        try:
            print("Iniciando cotización en Servientrega...")
            self.inicializar_navegador()
            self.driver.get('https://www.servientrega.com/wps/portal/cotizador')

            # Cambiar al iframe
            self.wait.until(EC.presence_of_element_located((By.TAG_NAME, "iframe")))
            iframes = self.driver.find_elements(By.TAG_NAME, "iframe")
            if iframes:
                self.driver.switch_to.frame(iframes[0])
                self.logger.debug('Cambiado al iframe de Servientrega')
            else:
                self.logger.warning("⚠️ No se encontraron iframes en Servientrega")
                # print("⚠️ No se encontraron iframes en Servientrega") # Reemplazado por logging
                return None

            # Seleccionar tipo de cotización (paquete)
            self.logger.debug('Seleccionando tipo de cotización (paquete)')
            self.esperar_y_hacer_clic(".ico2")

            # Seleccionar ciudades
            self.logger.debug(f'Seleccionando origen: {origen}')
            self.seleccionar_ciudad('cmbCiudadesOrigenPaquete', origen)
            self.logger.debug(f'Seleccionando destino: {destino}')
            self.seleccionar_ciudad('cmbCiudadesDestinoPaquete', destino)

            # Llenar formulario de dimensiones y valor
            self.logger.debug('Llenando formulario de dimensiones y valor')
            campos = {
                'txtAlto': '10',
                'txtLargo': '10',
                'txtAncho': '10',
                'txtPesoPaquete': str(int(peso)),
                'txtValorDeclaradoPaquete': 50000
            }

            for id_campo, valor in campos.items():
                campo = self.wait.until(EC.presence_of_element_located((By.ID, id_campo)))
                campo.clear()
                campo.send_keys(valor)
                try:
                    self.wait.until(EC.text_to_be_present_in_element_value((By.ID, id_campo), valor))
                except Exception as e:
                    self.logger.warning(f"Advertencia: no se pudo verificar el valor en {id_campo}: {e}")
                    # print(f"Advertencia: no se pudo verificar el valor en {id_campo}: {e}") # Reemplazado por logging

            # Hacer clic en el botón de cotizar
            self.logger.debug('Haciendo clic en el botón de cotizar')
            boton_cotizar = self.wait.until(EC.element_to_be_clickable((By.ID, "botonPaquete")))
            if not self.hacer_clic_con_scroll(boton_cotizar):
                self.logger.error("No se pudo hacer clic en 'Cotizar Envío'")
                raise Exception("No se pudo hacer clic en 'Cotizar Envío'")

            # Esperar a que aparezcan los resultados
            self.logger.debug('Esperando resultados de Servientrega')
            self.wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="products"]/div[1]')))
            resultados = self.driver.find_elements(By.XPATH, '//*[@id="products"]/div')
            self.logger.info(f'Encontrados {len(resultados)} resultados de Servientrega')
            datos_cotizacion = []

            for resultado in resultados:
                try:
                    html_resultado = resultado.get_attribute('innerHTML')
                    print(f"DEBUG: HTML del resultado:\n{html_resultado}")
                    servicio_element = resultado.find_element(
                        By.XPATH, './/p[contains(text(), "Tipo de producto")]/following-sibling::span'
                    )
                    servicio = servicio_element.get_attribute('innerText').strip()
                    tiempo_entrega = resultado.find_element(By.XPATH, './/span[contains(preceding-sibling::p, "Tiempo de entrega")]').text
                    transporte = resultado.find_element(By.XPATH, './/span[contains(preceding-sibling::p, "Tipo de transporte")]').text
                    precio_text = resultado.find_element(By.CSS_SELECTOR, '.price').text
                    
                    # --- MODIFICACIÓN CLAVE AQUÍ ---
                    # Imprimir el texto original capturado para depuración
                    print(f"DEBUG: Texto de precio capturado: '{precio_text}'")
                    
                    # Limpiar el signo de dólar, eliminar los puntos de miles y reemplazar la coma decimal por punto
                    precio_limpio = precio_text.replace('$', '').replace('.', '').replace(',', '.').strip()
                    precio = float(precio_limpio)
                    
                    # Imprimir el valor numérico después de la conversión
                    print(f"DEBUG: Precio convertido a float: {precio}")
                    # --- FIN MODIFICACIÓN CLAVE ---

                    self.logger.debug(f'Resultado Servientrega: Servicio={servicio}, Tiempo={tiempo_entrega}, Transporte={transporte}, Precio={precio}')
                    datos_cotizacion.append((servicio, tiempo_entrega, transporte, precio))
                except Exception as e:
                    self.logger.error(f"Error extrayendo datos de un resultado de Servientrega: {str(e)}", exc_info=True)



            # Guardar en base de datos y actualizar DataFrame
            self.logger.debug('Guardando resultados de Servientrega en DB y Excel')
            for cotizacion in datos_cotizacion:
                self.guardar_cotizacion(
                    empresa='Servientrega',
                    origen=origen,
                    destino=destino,
                    peso=peso,
                    valor_declarado=valor_declarado,
                    precio=cotizacion[3],
                    servicio=cotizacion[0],
                    tiempo_entrega=cotizacion[1],
                    transporte=cotizacion[2]
                )
                nueva_cotizacion = pd.DataFrame([{
                    'fecha': datetime.now(),
                    'empresa': 'Servientrega',
                    'origen': origen,
                    'destino': destino,
                    'servicio': cotizacion[0],
                    'tiempo_entrega': cotizacion[1],
                    'transporte': cotizacion[2],
                    'peso': peso,
                    'valor_declarado': valor_declarado,
                    'precio': cotizacion[3]
                }])
                self.df = pd.concat([self.df, nueva_cotizacion], ignore_index=True)

            self.guardar_en_excel()
            self.logger.info(f'Cotización Servientrega completada exitosamente para {origen}->{destino}')
            return datos_cotizacion

        except Exception as e:
            self.logger.error(f"Error en la cotización de Servientrega: {str(e)}", exc_info=True)
            # print(f"Error en la cotización de Servientrega: {str(e)}") # Reemplazado por logging
            # traceback.print_exc() # Reemplazado por logging
            return None
    def detectar_y_refrescar_si_servicio_no_disponible(self, max_reintentos=3):
        """
        Detecta si aparece la alerta '¡Servicio temporalmente no disponible!' y refresca hasta que no aparezca.
        """
        intentos = 0
        while intentos < max_reintentos:
            try:
                alerta = self.driver.find_element(By.XPATH, "//h2[contains(text(), '¡Servicio temporalmente no disponible!')]")
                if alerta.is_displayed():
                    self.logger.warning("⚠ Servicio temporalmente no disponible detectado. Refrescando página...")
                    self.driver.refresh()
                    time.sleep(3)  # Esperar a que cargue de nuevo
                    intentos += 1
                else:
                    break
            except:
                # Si no encuentra el elemento, asumimos que no está la alerta
                break
        if intentos == max_reintentos:
            raise Exception("Servicio sigue no disponible tras varios reintentos")
        
        

    def seleccionar_ciudad_coordinadora(self, campo_name, ciudad):
        try:
            self.logger.debug(f'Seleccionando ciudad Coordinadora: {ciudad}')

            # Mapeo personalizado de ciudades al formato de Coordinadora
            formatos_ciudades = {
                "bogot": "Bogo",
                "medell": "MEDELL",
                "cali": "CALI",
                "barranq": "BARRANQUILLA",
                "cartag": "CARTAGENA",
                "pereira": "PEREIRA",
                "bucaramanga": "BUCARAMANGA",
                "manizales": "MANIZALES",
                "armenia": "ARMENIA",
                "ibague": "IBAGUE",
                "villavicencio": "VILLAVICENCIO",
                "neiva": "NEIVA",
                "sincelejo": "SINCELEJO",
                "monteria": "MONTERIA",
                "cucuta": "CUCUTA",
                "valledupar": "VALLEDUPAR",
                "santa marta": "SANTA MARTA",
                "popayan": "POPAYAN",
                "pasto": "PASTO",
                "riohacha": "RIOHACHA",
                "quibdo": "QUIBDO",
                "florencia": "FLORENCIA",
                "yopal": "YOPAL",
                "leticia": "LETICIA",
                "tunja": "TUNJA",
                "mocoa": "MOCOA",
                "inírida": "INIRIDA",
                
            }

            ciudad_lower = ciudad.lower()
            ciudad_formato = ciudad
            for clave, valor in formatos_ciudades.items():
                if clave in ciudad_lower:
                    ciudad_formato = valor
                    break

            campo_input = self.wait.until(EC.element_to_be_clickable((By.NAME, campo_name)))
            self.driver.execute_script("arguments[0].scrollIntoView(true);", campo_input)
            ActionChains(self.driver).move_to_element(campo_input).click().perform()
            campo_input.clear()
            campo_input.send_keys(ciudad_formato)

            # Esperar dinámicamente por sugerencias hasta 1.5 segundos máximo
            selectors = [".sc-epnzzT", ".suggestion-item", ".ui-autocomplete li", "[data-testid='suggestion']"]
            sugerencia_clickada = False
            for selector in selectors:
                try:
                    sugerencia = WebDriverWait(self.driver, 1.5).until(
                        EC.element_to_be_clickable((By.CSS_SELECTOR, selector))
                    )
                    sugerencia.click()
                    sugerencia_clickada = True
                    self.logger.info(f"Ciudad '{ciudad_formato}' seleccionada correctamente en campo '{campo_name}' usando selector {selector}")
                    break
                except:
                    continue

            # Si no se logró hacer clic en sugerencia, usar DOWN + ENTER
            if not sugerencia_clickada:
                campo_input.send_keys(Keys.DOWN)
                campo_input.send_keys(Keys.ENTER)

            return True

        except Exception as e:
            self.logger.error(f"Error seleccionando ciudad '{ciudad}' en campo '{campo_name}': {e}", exc_info=True)
            return False



    def detectar_alerta_servicio_no_disponible(self):
        """
        Detecta si aparece la alerta de Coordinadora: '¡Servicio temporalmente no disponible!'
        """
        try:
            alerta_element = self.driver.find_element(By.XPATH, "//*[contains(text(), '¡Servicio temporalmente no disponible!')]")
            if alerta_element and alerta_element.is_displayed():
                self.logger.warning("⚠ Detectada alerta de servicio temporalmente no disponible")
                return True
        except:
            return False
        return False

    def cotizar_coordinadora(self, origen, destino, peso, valor_declarado=50000):
        self.logger.info(f'Iniciando cotización Coordinadora: {origen}->{destino}, {peso}kg, ${valor_declarado}')

        # # Verificar si ya existe la cotización
        # resultados_existentes = self.verificar_cotizacion_existente('Coordinadora', origen, destino, peso, valor_declarado)
        # if resultados_existentes:
        #     datos_cotizacion = [(res[8], res[9], res[10], res[6]) for res in resultados_existentes]
        #     return datos_cotizacion

        max_intentos = 3
        intento = 0

        while intento < max_intentos:
            try:
                self.logger.info(f"Intento {intento+1} de {max_intentos}")
                self.inicializar_navegador()
                self.driver.get("https://coordinadora.com/envios/cotizar-un-envio/")
                self.detectar_y_refrescar_si_servicio_no_disponible()
                self.driver.maximize_window()
                time.sleep(3)

                # 🔍 Verificar alerta de servicio no disponible
                if self.detectar_alerta_servicio_no_disponible():
                    raise Exception("Servicio temporalmente no disponible detectado, forzando reintento")

                # Esperar que desaparezca overlay
                try:
                    self.wait.until(EC.invisibility_of_element_located((By.CSS_SELECTOR, ".e-con-inner")))
                except:
                    self.logger.warning("Overlay no detectado o persistente.")

                # Click en "Envío Nacional"
                try:
                    nacional_element = self.wait.until(EC.element_to_be_clickable((By.ID, "nacional")))
                    self.driver.execute_script("arguments[0].click();", nacional_element)
                    time.sleep(2)
                except Exception as e:
                    self.logger.warning(f"No se pudo hacer clic en 'Envío Nacional': {e}")

                # Seleccionar ciudad origen y destino
                if not self.seleccionar_ciudad_coordinadora("ciudadOrigen", origen):
                    self.logger.warning(f"No se pudo seleccionar la ciudad de origen: {origen}")
                if not self.seleccionar_ciudad_coordinadora("ciudadDestino", destino):
                    self.logger.warning(f"No se pudo seleccionar la ciudad de destino: {destino}")
                time.sleep(2)

                # Valor declarado
                try:
                    valor_input = self.wait.until(EC.element_to_be_clickable((By.NAME, "valoracion")))
                    valor_input.clear()
                    valor_input.send_keys(str(valor_declarado))
                    time.sleep(1)
                except Exception as e:
                    self.logger.error(f"Error al ingresar valor declarado: {e}", exc_info=True)

                # Abrir sección dimensiones
                try:
                    title_dimensions = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, ".title-dimensions")))
                    self.hacer_clic_con_scroll(title_dimensions)
                    time.sleep(2)
                except Exception as e:
                    self.logger.warning(f"No se pudo abrir sección de dimensiones: {e}")

                # Ingresar peso y dimensiones
                campos = {
                    "detalles.0.pesoReal": str(peso),
                    "detalles.0.largo": "10",
                    "detalles.0.alto": "10",
                    "detalles.0.ancho": "10",
                    "detalles.0.unidades": "1"
                }
                for campo, valor in campos.items():
                    try:
                        campo_input = self.wait.until(EC.element_to_be_clickable((By.NAME, campo)))
                        campo_input.clear()
                        campo_input.send_keys(valor)
                        time.sleep(0.5)
                    except Exception as e:
                        self.logger.error(f"Error en campo {campo}: {e}", exc_info=True)

                # Clic en botón cotizar
                cotizar_selectors = [
                    ".sc-edmcci", "[type='submit']", "button[type='submit']", ".cotizar-btn",
                    "button.submit", ".btnCotizar", "form button"
                ]
                cotizar_btn = None
                for selector in cotizar_selectors:
                    try:
                        cotizar_btn = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, selector)))
                        break
                    except:
                        continue
                
                self.detectar_y_refrescar_si_servicio_no_disponible()
                
                if cotizar_btn:
                    self.driver.execute_script("arguments[0].scrollIntoView(true);", cotizar_btn)
                    self.driver.execute_script("arguments[0].click();", cotizar_btn)
                    time.sleep(5)
                else:
                    self.logger.error("No se encontró el botón de cotizar.")
                    raise Exception("Botón cotizar no encontrado")

                # Buscar precio
                precio_selectors = [
                    ".description:nth-child(2) > .description-subtitle:nth-child(1)",
                    ".description-subtitle", ".price", ".total-price", "[data-testid='price']"
                ]
                precio_element = None
                for selector in precio_selectors:
                    try:
                        precio_element = self.wait.until(EC.visibility_of_element_located((By.CSS_SELECTOR, selector)))
                        break
                    except:
                        continue

                if not precio_element:
                    self.logger.error("No se encontró el elemento de precio.")
                    raise Exception("Elemento de precio no encontrado")

                precio_texto = precio_element.text.replace('COL', '').replace('$', '').strip()
                try:
                    precio = float(precio_texto.replace('.', '').replace(',', '.'))
                except ValueError:
                    self.logger.error(f"No se pudo convertir el precio: {precio_texto}")
                    raise Exception(f"Conversión precio fallida: {precio_texto}")

                # Guardar en DB
                self.guardar_cotizacion(
                    empresa='Coordinadora',
                    origen=origen,
                    destino=destino,
                    peso=peso,
                    valor_declarado=valor_declarado,
                    precio=precio,
                    servicio='Tipo de envío',
                    tiempo_entrega='Tiempo de entrega',
                    transporte='Transporte'
                )

                # Guardar en Excel
                nueva_cotizacion = pd.DataFrame([{
                    'fecha': datetime.now(),
                    'empresa': 'Coordinadora',
                    'origen': origen,
                    'destino': destino,
                    'servicio': 'Tipo de envío',
                    'tiempo_entrega': 'Tiempo de entrega',
                    'transporte': 'Transporte',
                    'peso': peso,
                    'valor_declarado': valor_declarado,
                    'precio': precio
                }])
                self.df = pd.concat([self.df, nueva_cotizacion], ignore_index=True)
                self.guardar_en_excel()

                return [('Tipo de envío', 'Tiempo de entrega', 'Transporte', precio)]

            except Exception as e:
                self.logger.error(f"❌ Error en cotizar_coordinadora (intento {intento+1}): {e}", exc_info=True)
                intento += 1
                if intento < max_intentos:
                    self.logger.info("🔄 Reintentando cotización...")
                    try:
                        self.driver.get("https://coordinadora.com/envios/cotizar-un-envio/")
                        time.sleep(2)
                    except:
                        # Si falla, cerramos navegador y lo reiniciamos
                        self.driver.quit()
                        self.driver = None
                else:
                    self.logger.error("❌ Se alcanzó el número máximo de intentos.")
                    return None



        
    def seleccionar_ciudad_interrapidisimo(self, xpath_input, ciudad):
        try:
            # Localizar el input y centrarlo en la vista
            input_ciudad = self.wait.until(EC.element_to_be_clickable((By.XPATH, xpath_input)))
            self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", input_ciudad)
            time.sleep(1)  # Espera para asegurar que el elemento esté visible

            # Hacer clic en el campo de entrada
            try:
                self.driver.execute_script("arguments[0].click();", input_ciudad)
            except Exception as e:
                print(f"Error al hacer clic con JavaScript: {e}")
                try:
                    ActionChains(self.driver).move_to_element(input_ciudad).click().perform()
                except Exception as e:
                    print(f"Error al hacer clic con ActionChains: {e}")
                    input_ciudad.click()

            # Limpiar el campo
            input_ciudad.clear()
            time.sleep(0.5)

            # Base de datos ampliada de ciudades colombianas en formato Interrapidisimo
            formatos_ciudades = {
                # Principales ciudades
                "bogot": "BOGOTA\\CUND\\COL",
                "medell": "MEDELLIN\\ANT\\COL",
                "cali": "CALI\\VALL\\COL",
                "barranq": "BARRANQUILLA\\ATLA\\COL",
                "cartag": "CARTAGENA\\BOLI\\COL",
                "valledupar": "VALLEDUPAR\\TUN\\COL",
                "popayán": "POPAYAN\\CAUC\\COL",
                "soacha": "SOACHA\\CUND\\COL",
                "montería": "MONTERIA\\CORD\\COL",
                "pereira": "PEREIRA\\RISA\\COL",
                "santa marta": "SANTA MARTA\\MAGD\\COL",
                "sabane": "SABANETA\\ANT\\COL",
                "bucaramanga": "BUCARAMANGA\\SANT\\COL",
                "cucu": "CUCUTA\\NORT\\COL",
                "santa marta": "SANTA MARTA\\MAGD\\COL",
                "ibague": "IBAGUE\\TOLI\\COL",
                "pasto": "PASTO\\NARI\\COL",
                "chia": "CHIA\\CUND\\COL",
                "manizales": "MANIZALES\\CALD\\COL",
                "neiva": "NEIVA\\HUIL\\COL",
                "villavicencio": "VILLAVICENCIO\\META\\COL",
                "armenia": "ARMENIA_QUINDIO\\QUIN\\COL",
                "popayan": "POPAYAN\\CAUC\\COL",
                "valledupar": "VALLEDUPAR\\CESA\\COL",
                "monteria": "MONTERIA\\CORD\\COL",
                "sincelejo": "SINCELEJO\\SUCR\\COL",
                "tunja": "TUNJA\\BOYA\\COL",
                "riohacha": "RIOHACHA\\GUAJ\\COL",
                "quibdo": "QUIBDO\\CHOC\\COL",
                "florencia": "FLORENCIA\\CAQU\\COL",
                "funza": "FUNZA\\CUND\\COL",
                "ibague": "IBAGUE\\TOLI\\COL",
                "yopal": "YOPAL\\CASA\\COL",
                "mocoa": "MOCOA\\PUTU\\COL",
                "arauca": "ARAUCA\\ARAU\\COL",
                "san jose": "SAN JOSE DEL GUAVIARE\\GUAV\\COL",
                "mitu": "MITU\\VAUP\\COL",
                "puerto carreno": "PUERTO CARRENO\\VICH\\COL",
                "leticia": "LETICIA\\AMAZ\\COL",
                "inirida": "INIRIDA\\GUAI\\COL",
                "Cajicá": "CAJICA\\CUND\\COL",
                "copacabana": "COPACABANA\\ANT\\COL",
                "yumbo": "YUMBO\\VALL\\COL",
                "duitama": "DUITAMA\\BOYA\\COL",
                "cajica": "CAJICA\\CUND\\COL",
                "bello": "BELLO\\ANT\\COL",
                "caucasia": "CAUCASIA\\ANT\\COL",
                "jamund": "JAMUNDI\\VALL\\COL",
                "villa hermosa": "VILLA HERMOSA\\ANT\\COL",
                "giron": "GIRON\\SANT\\COL",
                "pradera": "PRADERA\\VALL\\COL",
                "soga": "SOGAMOSO\\BOYA\\COL",
                "tabio": "TABIO\\CUND\\COL",
                "zipa": "ZIPAQUIRA\\CUND\\COL",
                "apar": "APARTADO\\ANT\\COL",
                "ipia": "IPIALES\\NARI\\COL",
                "tulu": "TULUA\\VALL\\COL",
                "turb": "TURBO\\ANT\\COL",
                "lebr": "LEBRIJA\\SANT\\COL",
                "sibate": "SIBATE\\CUND\\COL",
                "itagui": "ITAGUI\\ANT\\COL",
                "mosquera": "MOSQUERA\\CUND\\COL",
                "palm": "PALMIRA\\VALL\\COL",
            } 

            # Buscar coincidencia en la base de datos de ciudades
            formato_ciudad = ""
            ciudad_lower = ciudad.lower()
            for clave, valor in formatos_ciudades.items():
                if clave in ciudad_lower:
                    formato_ciudad = valor
                    break

            if formato_ciudad:
                print(f"Usando formato predefinido: {formato_ciudad} para {ciudad}")
                input_ciudad.send_keys(formato_ciudad)
                time.sleep(1)
                ActionChains(self.driver).send_keys(Keys.TAB).perform()
                time.sleep(1)
                return True
            else:
                print(f"No se encontró formato predefinido para: {ciudad}")
                # Si no hay formato predefinido, intentar con los primeros caracteres
                partial = ciudad[:4] if len(ciudad) > 4 else ciudad
                print(f"Intentando con los primeros caracteres: {partial}")
                input_ciudad.send_keys(partial)
                time.sleep(1.5)
                ActionChains(self.driver).send_keys(Keys.ARROW_DOWN).perform()
                time.sleep(0.5)
                ActionChains(self.driver).send_keys(Keys.ENTER).perform()
                time.sleep(1)
                return True

        except Exception as e:
            print(f"Error general al seleccionar la ciudad {ciudad}: {e}")
            traceback.print_exc()
            return False


    def cotizar_interrapidisimo(self, origen, destino, peso, valor_declarado=50000):
        # resultados_existentes = self.verificar_cotizacion_existente('Interrapidisimo', origen, destino, peso, valor_declarado)
        # if resultados_existentes:
        #     datos_cotizacion = []
        #     for res in resultados_existentes:
        #         datos_cotizacion.append((res[8], res[9], res[10], res[6]))
        #     return datos_cotizacion

        max_intentos = 3
        intento = 0

        while intento < max_intentos:
            try:
                print(f"[Intento {intento+1}] Iniciando cotización en Interrapidisimo para peso: {peso}kg y valor declarado: {valor_declarado}...")
                self.inicializar_navegador()

                # Refrescamos o cargamos de nuevo por si venimos de un fallo
                self.driver.get("https://interrapidisimo.com/cotiza-tu-envio/")
                time.sleep(2)

                # Intentar cerrar popup
                # try:
                #     cerrar_popup = self.driver.find_element(By.CSS_SELECTOR, ".elementor-popup-modal .dialog-close-button")
                #     if cerrar_popup.is_displayed() and cerrar_popup.is_enabled():
                #         cerrar_popup.click()
                #         print("✅ Popup cerrado correctamente")
                #         time.sleep(1)
                # except Exception as e:
                #     print(f"⚠ No apareció popup o no se pudo cerrar: {e}")

                # Esperar y cambiar al iframe
                WebDriverWait(self.driver, 20).until(EC.frame_to_be_available_and_switch_to_it(0))

                # El resto de tu flujo...
                fecha_manana = (datetime.now() + timedelta(days=1)).strftime("%Y-%m-%d")
                fecha_input = self.wait.until(EC.element_to_be_clickable((By.XPATH, "/html/body/app-root/app-cotizador/div/div/div/div/form/div[1]/div/input")))
                fecha_input.clear()
                fecha_input.send_keys(fecha_manana)
                time.sleep(1)

                self.seleccionar_ciudad_interrapidisimo(
                    "/html/body/app-root/app-cotizador/div/div/div/div/form/div[2]/div/div/input", origen)
                self.seleccionar_ciudad_interrapidisimo(
                    "/html/body/app-root/app-cotizador/div/div/div/div/form/div[3]/div/div/input", destino)

                unidades_input = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, ".col-md-2 > .form-control")))
                unidades_input.clear()
                unidades_input.send_keys(str(peso))
                print(f"Peso ingresado: {peso}kg")
                time.sleep(1)

                

                # Tipo de entrega
                tipo_entrega_dropdown = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, ".tipo-entrega > .form-control")))
                tipo_entrega_dropdown.click()
                tipo_entrega_dropdown.find_element(By.XPATH, "//option[. = 'ENTREGA EN DIRECCION']").click()
                time.sleep(2)
                
                # Valor declarado
                valor_input = self.wait.until(lambda d:
                    d.find_element(By.CSS_SELECTOR, "input[formcontrolname='valorcomercial']").is_enabled()
                    and d.find_element(By.CSS_SELECTOR, "input[formcontrolname='valorcomercial']")
                )
                valor_input = self.wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "input[formcontrolname='valorcomercial']")))
                if valor_input.is_enabled():
                    self.driver.execute_script("""
                        var input = arguments[0];
                        input.value = arguments[1];
                        input.dispatchEvent(new Event('input', { bubbles: true }));
                        input.dispatchEvent(new Event('change', { bubbles: true }));
                    """, valor_input, valor_declarado)
                    print(f"✅ Valor declarado ingresado: {int(valor_declarado)}")
                else:
                    print("❌ El campo de valor declarado no está habilitado.")
                    raise Exception("Campo valor declarado no habilitado")

                time.sleep(1)

                try:
                    cerrar_popup = self.driver.find_element(By.CSS_SELECTOR, ".elementor-popup-modal .dialog-close-button")
                    if cerrar_popup.is_displayed() and cerrar_popup.is_enabled():
                        cerrar_popup.click()
                        print("✅ Popup cerrado antes de cotizar")
                        time.sleep(0.5)
                except:
                    pass

                # Botón Cotizar
                # Scroll al botón
                cotizar_button = self.wait.until(EC.element_to_be_clickable((By.XPATH, "//*[@id='btnCotizar']")))
                self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", cotizar_button)
                time.sleep(0.5)

                # Intentar click normal, luego click con JS
                try:
                    cotizar_button.click()
                except Exception as e:
                    print(f"⚠ click() normal falló: {e} → intentando con JS")
                    self.driver.execute_script("arguments[0].click();", cotizar_button)
                print("✅ Botón Cotizar presionado")
                try:
                    self.wait.until(EC.any_of(
                        EC.visibility_of_element_located((By.CSS_SELECTOR, ".conpagoencasa tr")),
                        EC.visibility_of_element_located((By.CSS_SELECTOR, "table tr")),
                        EC.visibility_of_element_located((By.XPATH, "//div[contains(@class,'modalcotizacion')]//table"))
                    ))
                except TimeoutException:
                    print("❌ No se detectaron resultados visibles después de hacer clic en Cotizar.")
                    raise TimeoutException("No se detectaron resultados.")

                # Aquí sigue todo el parsing de la tabla como ya lo tienes...
                self.wait.until(EC.presence_of_element_located((By.XPATH, "//*[@id='modalcotizacion']/div[1]/div[2]/table/tbody/tr")))
                filas = self.driver.find_elements(By.XPATH, "//*[@id='modalcotizacion']/div[1]/div[2]/table/tbody/tr")

                datos_cotizacion = []
                for fila in filas:
                    celdas = fila.find_elements(By.TAG_NAME, "td")
                    if len(celdas) >= 3:
                        servicio = celdas[0].text.strip()
                        tiempo_entrega = celdas[1].text.strip()
                        precio_texto = celdas[2].text.strip().replace('$', '').replace('.', '').replace(',', '.')
                        try:
                            precio = float(precio_texto)
                        except ValueError:
                            precio = 0.0

                        datos_cotizacion.append((servicio, tiempo_entrega, '', precio))

                # Guardado en DB y Excel como ya lo tienes
                for servicio, tiempo_entrega, transporte, precio in datos_cotizacion:
                    self.guardar_cotizacion(
                        empresa='Interrapidisimo',
                        origen=origen,
                        destino=destino,
                        peso=peso,
                        valor_declarado=valor_declarado,
                        precio=precio,
                        servicio=servicio,
                        tiempo_entrega=tiempo_entrega,
                        transporte=transporte
                    )
                    nueva_cotizacion = pd.DataFrame([{
                        'fecha': datetime.now(),
                        'empresa': 'Interrapidisimo',
                        'origen': origen,
                        'destino': destino,
                        'servicio': servicio,
                        'tiempo_entrega': tiempo_entrega,
                        'transporte': transporte,
                        'peso': peso,
                        'valor_declarado': valor_declarado,
                        'precio': precio
                    }])
                    self.df = pd.concat([self.df, nueva_cotizacion], ignore_index=True)

                self.guardar_en_excel()
                return datos_cotizacion

            except Exception as e:
                print(f"❌ Error durante la cotización en Interrapidisimo (intento {intento+1}): {str(e)}")
                traceback.print_exc()
                intento += 1

                # Si quedan intentos, refrescamos o reintentamos
                if intento < max_intentos:
                    print(f"🔄 Reintentando... ({intento+1}/{max_intentos})")
                    try:
                        self.driver.get("https://interrapidisimo.com/cotiza-tu-envio/")
                        time.sleep(2)
                    except:
                        pass
                else:
                    print("❌ Se alcanzó el número máximo de intentos.")
                    return None



    def cerrar(self):
        self.conn.close()
        if hasattr(self, 'driver') and self.driver is not None:
            self.driver.quit()
        print("Conexión a la base de datos cerrada.")
        
        
    
        
if __name__ == "__main__":
    cotizador = CotizadorUnificado()
    cotizador.inicializar_navegador()  # Inicializar el navegador antes de cotizar
    try:
        datos_servientrega = cotizador.cotizar_servientrega('Bogotá', 'Medellín', 2, 25000)
        if datos_servientrega:
            print("\nCotización Servientrega exitosa:")
            for cot in datos_servientrega:
                print(f"Servicio: {cot['servicio']}, Precio: {cot['precio']}")
                
        datos_coordinadora = cotizador.cotizar_coordinadora('Bogotá', 'Medellín', 2, 25000)
        if datos_coordinadora:
            print("\nCotización Coordinadora exitosa:")
            for cot in datos_coordinadora:
                print(f"Servicio: {cot['servicio']}, Precio: {cot['precio']}")
                

        datos_interrapidisimo = cotizador.cotizar_interrapidisimo('Bogotá', 'Medellín', 2, 25000)
        if datos_interrapidisimo:
            print("\nCotización Interrapidisimo exitosa:")
            for servicio, precio in datos_interrapidisimo:
                print(f"Servicio: {servicio}, Precio: {precio}")

        

    except Exception as e:
        print(f"Error: {str(e)}")
    finally:
        cotizador.cerrar()