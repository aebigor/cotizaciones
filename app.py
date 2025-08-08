from flask import Flask, render_template, request, redirect, url_for, send_file, flash, jsonify, Response
import os
import traceback
import pandas as pd
from datetime import datetime
from scripts.cotizador_unificado import CotizadorUnificado
import time
from datetime import datetime, timedelta
import sqlite3
import unicodedata
import re
import json
import logging
from logging.handlers import RotatingFileHandler
import tempfile
from scripts.limpieza_datos import ejecutar_limpieza_completa, limpiar_base_datos, importar_y_limpiar_excel

app = Flask(__name__)
app.config['SECRET_KEY'] = 'clave_secreta'
UPLOAD_FOLDER = 'uploads'
CONSULTAS_FOLDER = 'consultas'

# Función para normalizar texto (quitar tildes y caracteres especiales)
def normalizar_texto(texto):
    if not isinstance(texto, str):
        return texto
    # Normalizar NFD y eliminar diacríticos
    texto_normalizado = unicodedata.normalize('NFD', texto)
    texto_normalizado = re.sub(r'[\u0300-\u036f]', '', texto_normalizado)
    # Convertir a mayúsculas y eliminar caracteres especiales
    texto_normalizado = texto_normalizado.upper()
    texto_normalizado = re.sub(r'[^\w\s]', '', texto_normalizado)
    return texto_normalizado

# Configuración para SSE (Server-Sent Events)
clients = []

# Configurar logging
def setup_logging():
    # Crear el directorio de logs si no existe
    os.makedirs('logs', exist_ok=True)
    
    # Configuración del logger principal
    logger = logging.getLogger('cotizador')
    logger.setLevel(logging.DEBUG)
    
    # Handler para archivo con rotación
    file_handler = RotatingFileHandler(
        'logs/cotizador.log', 
        maxBytes=10485760,  # 10MB
        backupCount=5,
        encoding='utf-8'  # Especificar codificación UTF-8 para el archivo
    )
    
    # Formato para los logs
    formatter = logging.Formatter(
        '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
    )
    file_handler.setFormatter(formatter)
    
    # Handler para consola con codificación adecuada
    # Usar sys.stdout con codificación UTF-8 para manejar caracteres especiales
    import sys
    import io
    console_stream = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
    console_handler = logging.StreamHandler(console_stream)
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(formatter)
    
    # Agregar handlers al logger
    logger.addHandler(file_handler)
    logger.addHandler(console_handler)
    
    return logger

# Crear el logger al inicio del app.py, después de importar todo
logger = setup_logging()

# Al inicio del app.py, después de importar todo
logger.info("Inicializando aplicación de cotizaciones")


def event_stream(origen, destino, peso=None, valor=None):
    valores_declarados = [int(valor)] if valor else [50000]
    pesos = [float(peso)] if peso else range(2, 31)
    total_empresas = 3
    total_operaciones = total_empresas * len(pesos) * len(valores_declarados)
    operaciones_completadas = 0

    logger.info('Iniciando proceso de cotización para %s a %s', origen, destino)
    yield f"data: {json.dumps({'progress': 0, 'message': 'Inicializando cotizador...', 'detail': 'Preparando navegador y servicios'})}\n\n"

    try:
        cotizador = CotizadorUnificado()
        origen_norm = normalizar_texto(origen)
        destino_norm = normalizar_texto(destino)

        for peso_actual in pesos:
            for valor_actual in valores_declarados:
                empresas = ['Servientrega', 'Interrapidisimo', 'Coordinadora']
                for empresa in empresas:
                    resultados_existentes = cotizador.verificar_cotizacion_existente(
                        empresa, origen, destino, peso_actual, valor_actual
                    )
                    if resultados_existentes:
                        logger.info(f"✅ Ya existe cotización para {empresa}. Saltando scraping.")
                        operaciones_completadas += 1
                        yield f"data: {json.dumps({'progress': int((operaciones_completadas/total_operaciones)*100), 'message': f'Cotización ya existente para {empresa}', 'detail': f'Se evita scraping para {empresa} - {peso_actual}kg'})}\n\n"
                        continue

                    # Solo si no existe, hacer scraping
                    yield f"data: {json.dumps({'progress': int((operaciones_completadas/total_operaciones)*100), 'message': f'Cotizando con {empresa}...', 'detail': f'Consultando {empresa} para {origen} - {destino}'})}\n\n"
                    if empresa == 'Servientrega':
                        cotizador.cotizar_servientrega(origen, destino, peso_actual, valor_actual)
                    elif empresa == 'Interrapidisimo':
                        cotizador.cotizar_interrapidisimo(origen, destino, peso_actual, valor_actual)
                    elif empresa == 'Coordinadora':
                        cotizador.cotizar_coordinadora(origen, destino, peso_actual, valor_actual)

                    operaciones_completadas += 1

        yield f"data: {json.dumps({'progress': 100, 'message': 'Cotización completada', 'detail': 'Proceso finalizado correctamente'})}\n\n"

    except Exception as e:
        logger.error(f"Error general: {e}")
        yield f"data: {json.dumps({'progress': 0, 'message': 'Error', 'detail': str(e)})}\n\n"



@app.route('/progress')
def progress():
    """Ruta para SSE que muestra el progreso de la cotización"""
    origen = request.args.get('origen', 'Bogotá')
    destino = request.args.get('destino', 'Medellín')
    peso = request.args.get('peso')
    valor = request.args.get('valor')
    
    return Response(event_stream(origen, destino, peso, valor),
                    mimetype="text/event-stream")

@app.route('/check_existing_data')
def check_existing_data():
    """Verifica si ya existen datos para los parámetros especificados"""
    origen = request.args.get('origen', 'Bogotá')
    destino = request.args.get('destino', 'Medellín')
    peso = request.args.get('peso')
    valor = request.args.get('valor', '50000')
    
    # Ejecutar limpieza automática antes de consultar
    exito, mensaje = limpiar_base_datos()
    if not exito:
        logger.error(f"Error en limpieza automática: {mensaje}")

    # Consultar la base de datos
    conn = sqlite3.connect('cotizaciones.db')
    cursor = conn.cursor()
    
    if peso:
        # Consulta específica con peso
        cursor.execute("SELECT COUNT(*) FROM cotizaciones WHERE origen=? AND destino=? AND peso=?", 
                      (origen, destino, float(peso)))
    else:
        # Consulta general sin peso específico
        cursor.execute("SELECT COUNT(*) FROM cotizaciones WHERE origen=? AND destino=?", 
                      (origen, destino))
    
    count = cursor.fetchone()[0]
    conn.close()
    
    return jsonify({'exists': count > 0})

@app.route('/get_existing_data')
def get_existing_data():
    """Obtiene los datos existentes para los parámetros especificados"""
    origen = request.args.get('origen', 'Bogotá')
    destino = request.args.get('destino', 'Medellín')
    peso = request.args.get('peso')
    valor = request.args.get('valor')
    
    # Ejecutar limpieza automática antes de consultar
    exito, mensaje = limpiar_base_datos()
    if not exito:
        logger.error(f"Error en limpieza automática: {mensaje}")

    # Consultar la base de datos
    conn = sqlite3.connect('cotizaciones.db')
    conn.row_factory = sqlite3.Row  # Para obtener resultados como diccionarios
    cursor = conn.cursor()
    
    # Normalizar los valores de origen y destino para la búsqueda
    from scripts.limpieza_datos import limpiar_ciudad
    origen_limpio = limpiar_ciudad(origen)
    destino_limpio = limpiar_ciudad(destino)
    
    query = "SELECT * FROM cotizaciones WHERE origen=? AND destino=?"
    params = [origen_limpio, destino_limpio]
    
    if peso:
        query += " AND peso=?"
        params.append(float(peso))
    if valor:
        query += " AND valor_declarado=?"
        params.append(float(valor))
    
    cursor.execute(query, params)
    resultados = [dict(row) for row in cursor.fetchall()]
    conn.close()
    
    # Convertir a DataFrame para facilitar la eliminación de duplicados
    import pandas as pd
    df = pd.DataFrame(resultados)
    
    if not df.empty:
        # Registrar datos antes de la limpieza
        logger.info(f"Registros antes de eliminar duplicados: {len(df)}")
        
        # Eliminar duplicados considerando empresa, origen, destino, peso, valor_declarado, transporte y precio
        # Esto mantendrá solo un registro por cada combinación única de estos campos
        # independientemente del valor en el campo 'servicio'
                # Separar registros de Servientrega y otras empresas
        servientrega_mask = df['empresa'] == 'Servientrega'
        df_servientrega = df[servientrega_mask].drop_duplicates(
            subset=['empresa', 'origen', 'destino', 'peso', 'valor_declarado', 'transporte', 'precio', 'servicio']
        )
        df_otras = df[~servientrega_mask].drop_duplicates(
            subset=['empresa', 'origen', 'destino', 'peso', 'valor_declarado', 'transporte', 'precio', 'servicio']
        )
        df_sin_duplicados = pd.concat([df_servientrega, df_otras])
        
        # Registrar cuántos duplicados se eliminaron
        duplicados_eliminados = len(df) - len(df_sin_duplicados)
        logger.info(f"Duplicados eliminados: {duplicados_eliminados}")
        logger.info(f"Registros después de eliminar duplicados: {len(df_sin_duplicados)}")
        
        # Convertir de nuevo a lista de diccionarios
        resultados = df_sin_duplicados.to_dict('records')
    
    # Formatear los resultados para la respuesta JSON
    resultados_formateados = []
    for res in resultados:
        resultados_formateados.append({
            'fecha_consulta': res['fecha_consulta'],
            'empresa': res['empresa'],
            'origen': res['origen'],
            'destino': res['destino'],
            'peso': res['peso'],
            'valor_declarado': res['valor_declarado'],
            'precio': res['precio'],
            'servicio': res['servicio'],
            'tiempo_entrega': res['tiempo_entrega'],
            'transporte': res['transporte']
        })
    
    return jsonify({'resultados': resultados_formateados})

@app.route('/')
def index():
     return render_template('dashboard.html')

@app.route('/limpiar_datos', methods=['POST'])
def limpiar_datos():
    try:
        # Verificar si se subió un archivo Excel
        archivo_excel = None
        if 'archivo_excel' in request.files and request.files['archivo_excel'].filename != '':
            # Guardar el archivo subido
            archivo = request.files['archivo_excel']
            ruta_archivo = os.path.join(UPLOAD_FOLDER, f"excel_para_limpiar_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
            archivo.save(ruta_archivo)
            archivo_excel = ruta_archivo
            logger.info(f"Archivo Excel recibido: {ruta_archivo}")
        
        # Ejecutar la limpieza
        exito, mensaje = ejecutar_limpieza_completa(archivo_excel)
        
        if exito:
            flash(mensaje, "success")
        else:
            flash(mensaje, "error")
            
        return redirect(url_for('index'))
    except Exception as e:
        logger.error(f"Error en la limpieza de datos: {str(e)}")
        traceback.print_exc()
        flash(f"Error en la limpieza de datos: {str(e)}", "error")
        return redirect(url_for('index'))

# Asegurar que las carpetas existan con permisos adecuados
try:
    os.makedirs(UPLOAD_FOLDER, exist_ok=True)
    os.makedirs(CONSULTAS_FOLDER, exist_ok=True)
    # Intentar crear un archivo de prueba para verificar permisos
    test_file = os.path.join(UPLOAD_FOLDER, 'test_permissions.txt')
    with open(test_file, 'w') as f:
        f.write('test')
    os.remove(test_file)
except Exception as e:
    print(f"Error al configurar carpetas: {str(e)}")
    # Usar carpetas alternativas en el directorio temporal del sistema
    import tempfile
    temp_dir = tempfile.gettempdir()
    UPLOAD_FOLDER = os.path.join(temp_dir, 'cotizaciones_uploads')
    CONSULTAS_FOLDER = os.path.join(temp_dir, 'cotizaciones_consultas')
    os.makedirs(UPLOAD_FOLDER, exist_ok=True)
    os.makedirs(CONSULTAS_FOLDER, exist_ok=True)
    print(f"Usando carpetas alternativas: {UPLOAD_FOLDER} y {CONSULTAS_FOLDER}")

def reiniciar_base_datos():
    """Reinicia la base de datos cada 30 días o la crea si no existe"""
    # Ruta del archivo de la base de datos
    db_path = 'cotizaciones.db'
    # Ruta del archivo que guarda la fecha del último reinicio
    last_reset_file = 'last_reset.txt'

    logger.info("Verificando estado de la base de datos")
    
    try:
        # Verificar si el archivo de la base de datos existe
        if not os.path.exists(db_path):
            logger.info("Base de datos no encontrada. Creando nueva base de datos.")
            # Crear la base de datos y la tabla si no existe
            conn = sqlite3.connect(db_path)
            with conn:
                conn.execute('''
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
                # Crear índices para mejorar rendimiento
                conn.execute('''CREATE INDEX IF NOT EXISTS idx_params ON cotizaciones 
                                (empresa, origen, destino, peso, valor_declarado, servicio, transporte)''')
            conn.close()
            logger.info("Base de datos creada correctamente")

            # Crear archivo de fecha de reinicio
            with open(last_reset_file, 'w') as file:
                file.write(datetime.now().strftime('%Y-%m-%d'))
            return

        # Verificar si el archivo de la última fecha de reinicio existe
        if os.path.exists(last_reset_file):
            with open(last_reset_file, 'r') as file:
                last_reset_str = file.read().strip()
                try:
                    last_reset_date = datetime.strptime(last_reset_str, '%Y-%m-%d')
                except ValueError:
                    logger.warning(f"Formato de fecha inválido en {last_reset_file}: {last_reset_str}")
                    last_reset_date = datetime.now() - timedelta(days=31)  # Forzar reinicio
        else:
            logger.info("Archivo de fecha de último reinicio no encontrado")
            last_reset_date = datetime.now() - timedelta(days=31)  # Forzar reinicio

        # Verificar si han pasado 30 días desde el último reinicio
        dias_desde_reinicio = (datetime.now() - last_reset_date).days
        logger.info(f"Días desde último reinicio: {dias_desde_reinicio}")
        
        if dias_desde_reinicio >= 30:
            logger.info("Reiniciando base de datos (han pasado 30 días o más)")
            
            # Hacer una copia de seguridad antes de reiniciar
            backup_path = f"backup_cotizaciones_{datetime.now().strftime('%Y%m%d_%H%M%S')}.db"
            try:
                import shutil
                shutil.copy2(db_path, backup_path)
                logger.info(f"Copia de seguridad creada: {backup_path}")
            except Exception as e:
                logger.error(f"Error al crear copia de seguridad: {str(e)}")
            
            # Exportar datos existentes a Excel antes de reiniciar
            try:
                conn = sqlite3.connect(db_path)
                df = pd.read_sql_query("SELECT * FROM cotizaciones", conn)
                conn.close()
                
                backup_excel = f"backup_cotizaciones_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                df.to_excel(backup_excel, index=False)
                logger.info(f"Datos exportados a Excel: {backup_excel}")
            except Exception as e:
                logger.error(f"Error al exportar datos a Excel: {str(e)}")
            
            # Reiniciar la base de datos
            try:
                conn = sqlite3.connect(db_path)
                with conn:
                    conn.execute("DROP TABLE IF EXISTS cotizaciones")
                    conn.execute('''
                        CREATE TABLE cotizaciones (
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
                    # Crear índices para mejorar rendimiento
                    conn.execute('''CREATE INDEX IF NOT EXISTS idx_params ON cotizaciones 
                                    (empresa, origen, destino, peso, valor_declarado, servicio, transporte)''')
                conn.close()
                logger.info("Base de datos reiniciada correctamente")
                
                # Actualizar la fecha del último reinicio
                with open(last_reset_file, 'w') as file:
                    file.write(datetime.now().strftime('%Y-%m-%d'))
                logger.info("Fecha de último reinicio actualizada")
            except Exception as e:
                logger.error(f"Error al reiniciar la base de datos: {str(e)}")
        else:
            logger.info("No es necesario reiniciar la base de datos todavía")
    
    except Exception as e:
        logger.error(f"Error durante la verificación/reinicio de la base de datos: {str(e)}")
        traceback.print_exc()
        
    
# Reiniciar la base de datos al iniciar la aplicación 
            
# def actualizar_archivo_unificado():
#     """Crea o actualiza el archivo unificado de cotizaciones en Excel"""
#     try:
#         conn = sqlite3.connect('cotizaciones.db')
#         # Obtener todos los datos de la base de datos
#         df = pd.read_sql_query("SELECT * FROM cotizaciones", conn)
#         conn.close()
        
#         # Guardar en un archivo Excel unificado
#         df.to_excel('cotizaciones.xlsx', index=False)
#         print(f"Archivo unificado actualizado con {len(df)} registros")
#         return True
#     except Exception as e:
#         print(f"Error al crear archivo unificado: {str(e)}")
#         traceback.print_exc()
#         return False

# Función para guardar resultados tanto en BD como en Excel
def guardar_resultados_unificados(cotizacion_dict):
    """Guarda la cotización si no existe ya, tanto en la base como en Excel"""
    try:
        conn = sqlite3.connect('cotizaciones.db')
        cursor = conn.cursor()

        # Verificar existencia antes de insertar
        cursor.execute("""
            SELECT COUNT(*) FROM cotizaciones 
            WHERE empresa=? AND origen=? AND destino=? AND peso=? AND valor_declarado=?
        """, (
            cotizacion_dict['empresa'], cotizacion_dict['origen'], cotizacion_dict['destino'],
            cotizacion_dict['peso'], cotizacion_dict['valor_declarado']
        ))
        if cursor.fetchone()[0] > 0:
            print("❌ Ya existe la cotización, no se guarda.")
            return False

        # Guardar en BD
        with conn:
            conn.execute("""
                INSERT INTO cotizaciones 
                (empresa, origen, destino, peso, valor_declarado, precio, fecha, 
                 servicio, tiempo_entrega, transporte, fecha_consulta)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                cotizacion_dict['empresa'], cotizacion_dict['origen'], cotizacion_dict['destino'],
                cotizacion_dict['peso'], cotizacion_dict['valor_declarado'], cotizacion_dict['precio'],
                datetime.now(), cotizacion_dict['servicio'], cotizacion_dict['tiempo_entrega'],
                cotizacion_dict['transporte'], cotizacion_dict['fecha_consulta']
            ))

        conn.close()
        print("✅ Cotización guardada en BD.")
        return True

    except Exception as e:
        print(f"❌ Error al guardar cotización: {str(e)}")
        traceback.print_exc()
        return False
    
def eliminar_duplicados_en_bd():
    """Realiza una limpieza completa de la base de datos:
    1. Normaliza nombres de ciudades
    2. Elimina duplicados considerando todos los campos relevantes
    3. Reporta estadísticas de la limpieza
    """
    try:
        # Conectar a la base de datos
        conn = sqlite3.connect('cotizaciones.db')
        conn.row_factory = sqlite3.Row  # Para obtener resultados como diccionarios
        cursor = conn.cursor()
        
        # Obtener el número de registros antes de la limpieza
        cursor.execute("SELECT COUNT(*) FROM cotizaciones")
        registros_antes = cursor.fetchone()[0]
        logger.info(f"Iniciando limpieza de base de datos. Registros actuales: {registros_antes}")
        print(f"Iniciando limpieza de base de datos. Registros actuales: {registros_antes}")
        
        # Paso 1: Normalizar nombres de ciudades
        # Obtener todos los registros
        cursor.execute("SELECT id, origen, destino FROM cotizaciones")
        registros = cursor.fetchall()
        
        # Importar función de limpieza de ciudades desde el módulo limpieza_datos
        from scripts.limpieza_datos import limpiar_ciudad
        
        # Actualizar nombres de ciudades
        cambios_origen = 0
        cambios_destino = 0
        for registro in registros:
            id_registro = registro['id']
            origen_original = registro['origen']
            destino_original = registro['destino']
            
            # Limpiar nombres
            origen_limpio = limpiar_ciudad(origen_original)
            destino_limpio = limpiar_ciudad(destino_original)
            
            # Actualizar si hay cambios
            if origen_original != origen_limpio:
                cursor.execute("UPDATE cotizaciones SET origen = ? WHERE id = ?", (origen_limpio, id_registro))
                cambios_origen += 1
                
            if destino_original != destino_limpio:
                cursor.execute("UPDATE cotizaciones SET destino = ? WHERE id = ?", (destino_limpio, id_registro))
                cambios_destino += 1
        
        conn.commit()
        logger.info(f"Nombres de ciudades normalizados: {cambios_origen} orígenes y {cambios_destino} destinos")
        print(f"Nombres de ciudades normalizados: {cambios_origen} orígenes y {cambios_destino} destinos")
        
        # Paso 2: Buscar y eliminar duplicados exactos primero
        cursor.execute("""
            DELETE FROM cotizaciones
            WHERE id NOT IN (
                SELECT MAX(id) FROM cotizaciones
                GROUP BY empresa, origen, destino, peso, valor_declarado, transporte, precio, servicio
            )
        """)
        conn.commit()
        
        # Paso 3: Buscar duplicados con pequeñas variaciones en el precio (diferencia menor al 1%)
        cursor.execute("""
            SELECT c1.id, c2.id, c1.empresa, c1.origen, c1.destino, c1.peso, c1.valor_declarado, 
                   c1.precio, c2.precio, c1.transporte, c1.servicio
            FROM cotizaciones c1
            JOIN cotizaciones c2 ON 
                c1.empresa = c2.empresa AND
                c1.origen = c2.origen AND
                c1.destino = c2.destino AND
                c1.peso = c2.peso AND
                c1.valor_declarado = c2.valor_declarado AND
                c1.transporte = c2.transporte AND
                c1.servicio = c2.servicio AND
                c1.id < c2.id AND
                ABS(c1.precio - c2.precio) / CASE WHEN c1.precio = 0 THEN 1 ELSE c1.precio END < 0.01
        """)
        
        duplicados_similares = cursor.fetchall()
        ids_a_eliminar = []
        
        for dup in duplicados_similares:
            # Mantener el registro más reciente (ID mayor)
            ids_a_eliminar.append(dup[0])  # Eliminar el registro con ID menor
        
        # Eliminar los duplicados similares encontrados
        if ids_a_eliminar:
            placeholders = ','.join('?' for _ in ids_a_eliminar)
            cursor.execute(f"DELETE FROM cotizaciones WHERE id IN ({placeholders})", ids_a_eliminar)
            conn.commit()
            logger.info(f"Eliminados {len(ids_a_eliminar)} registros con precios similares")
            print(f"Eliminados {len(ids_a_eliminar)} registros con precios similares")
        
        # Verificar cuántos registros se eliminaron en total
        cursor.execute("SELECT COUNT(*) FROM cotizaciones")
        registros_despues = cursor.fetchone()[0]
        duplicados_eliminados = registros_antes - registros_despues
        
        # Paso 4: Crear índices para mejorar rendimiento si no existen
        cursor.execute("""CREATE INDEX IF NOT EXISTS idx_params ON cotizaciones 
                        (empresa, origen, destino, peso, valor_declarado, servicio, transporte, precio)""")
        conn.commit()
        
        # Paso 5: Analizar y mostrar estadísticas de la base de datos
        cursor.execute("""SELECT empresa, COUNT(*) as total FROM cotizaciones GROUP BY empresa""")
        estadisticas_empresas = cursor.fetchall()
        
        print("\nEstadísticas por empresa:")
        for empresa in estadisticas_empresas:
            print(f"  - {empresa['empresa']}: {empresa['total']} registros")
        
        conn.close()
        
        # Usar mensajes sin caracteres Unicode para evitar problemas de codificación
        logger.info(f"Limpieza completada: {duplicados_eliminados} duplicados eliminados. Registros finales: {registros_despues}")
        print(f"Limpieza completada: {duplicados_eliminados} duplicados eliminados. Registros finales: {registros_despues}")
    except Exception as e:
        logger.error(f"Error durante la limpieza de la base de datos: {str(e)}")
        print(f"Error durante la limpieza de la base de datos: {str(e)}")
        traceback.print_exc()


def actualizar_archivo_unificado():
    """Actualiza el archivo unificado de cotizaciones en Excel"""
    try:
        if not os.path.exists('cotizaciones.xlsx'):
            # Si el archivo no existe, crear uno nuevo
            df = pd.DataFrame(columns=[
                'empresa', 'origen', 'destino', 'peso', 
                'valor_declarado', 'precio', 'fecha', 'servicio', 
                'tiempo_entrega', 'transporte', 'fecha_consulta'
            ])
        else:
            # Si existe, cargar el existente
            df = pd.read_excel('cotizaciones.xlsx')
            
        # Guardar en el archivo Excel
        df.to_excel('cotizaciones.xlsx', index=False)
        print(f"✅ Archivo unificado actualizado con {len(df)} registros")
        return True
        
    except Exception as e:
        print(f"Error al actualizar archivo unificado: {str(e)}")
        traceback.print_exc()
        return False
    
#verificar desde la base de datos si ya existe la cotización
def verificar_cotizacion_existente(empresa, origen, destino, peso, valor):
    """Verifica si ya existe la cotización en la base de datos"""
    try:
        conn = sqlite3.connect('cotizaciones.db')
        cursor = conn.cursor()
        
        # Normalizar los textos para comparación consistente
        origen_norm = normalizar_texto(origen)
        destino_norm = normalizar_texto(destino)
        
        cursor.execute("""
            SELECT COUNT(*) FROM cotizaciones 
            WHERE empresa=? AND origen=? AND destino=? AND peso=? AND valor_declarado=?
        """, (empresa, origen_norm, destino_norm, float(peso), float(valor)))
        
        count = cursor.fetchone()[0]
        conn.close()
        return count > 0
    except Exception as e:
        print(f"Error al verificar cotización existente: {str(e)}")
        return False

# def verificar_cotizacion_existente(empresa, origen, destino, peso, valor):
#     """Verifica si ya existe la cotización en el archivo Excel"""
#     try:
#         if not os.path.exists('cotizaciones.xlsx'):
#             return False
            
#         df_existente = pd.read_excel('cotizaciones.xlsx')
        
#         # Filtrar los datos
#         cotizaciones = df_existente[
#             (df_existente['empresa'] == empresa) &
#             (df_existente['origen'] == origen) &
#             (df_existente['destino'] == destino) &
#             (df_existente['peso'] == float(peso)) &
#             (df_existente['valor_declarado'] == float(valor))
#         ]
        
#         existe = len(cotizaciones) > 0
#         if existe:
#             print(f"✓ Cotización existente en Excel: {empresa} - {origen} a {destino}, {peso}kg")
        
#         return existe
        
#     except Exception as e:
#         print(f"Error al verificar cotización en Excel: {str(e)}")
#         return False
def __init__(self):
    self.driver = None
    self.wait = None
    # Intentar cargar el Excel existente o crear uno nuevo
    try:
        self.df = self.cargar_excel()
    except Exception as e:
        print(f"Error al cargar Excel existente: {str(e)}")
        self.df = pd.DataFrame(columns=[
            'empresa', 'origen', 'destino', 'peso', 
            'valor_declarado', 'precio', 'fecha', 'servicio', 
            'tiempo_entrega', 'transporte', 'fecha_consulta'
        ])

def cargar_excel(self):
    """Carga el archivo Excel o crea uno nuevo si está corrupto"""
    try:
        if os.path.exists('cotizaciones.xlsx'):
            try:
                return pd.read_excel('cotizaciones.xlsx')
            except Exception as e:
                print(f"Error al leer cotizaciones.xlsx: {str(e)}")
                print("Creando nuevo archivo Excel...")
                
                # Hacer backup del archivo corrupto
                backup_name = f'cotizaciones_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
                try:
                    os.rename('cotizaciones.xlsx', backup_name)
                    print(f"Archivo corrupto respaldado como: {backup_name}")
                except:
                    print("No se pudo hacer backup del archivo corrupto")
                
                # Crear nuevo DataFrame
                df = pd.DataFrame(columns=[
                    'empresa', 'origen', 'destino', 'peso', 
                    'valor_declarado', 'precio', 'fecha', 'servicio', 
                    'tiempo_entrega', 'transporte', 'fecha_consulta'
                ])
                df.to_excel('cotizaciones.xlsx', index=False)
                print("✅ Nuevo archivo Excel creado correctamente")
                return df
        else:
            # Crear nuevo archivo si no existe
            df = pd.DataFrame(columns=[
                'empresa', 'origen', 'destino', 'peso', 
                'valor_declarado', 'precio', 'fecha', 'servicio', 
                'tiempo_entrega', 'transporte', 'fecha_consulta'
            ])
            df.to_excel('cotizaciones.xlsx', index=False)
            print("✅ Nuevo archivo Excel creado correctamente")
            return df
    except Exception as e:
        print(f"Error crítico en cargar_excel: {str(e)}")
        # Retornar DataFrame vacío en caso de error
        return pd.DataFrame(columns=[
            'empresa', 'origen', 'destino', 'peso', 
            'valor_declarado', 'precio', 'fecha', 'servicio', 
            'tiempo_entrega', 'transporte', 'fecha_consulta'
        ])

@app.route('/execute', methods=['POST'])
def execute():
    origen = normalizar_texto(request.form['origen'])
    destino = normalizar_texto(request.form['destino'])
    peso_solicitado = float(request.form['peso'])
    valor_declarado = int(request.form['valor'])
    servicio_input = request.form.get('servicio', '').strip().upper()

    cotizador = CotizadorUnificado()
    empresas = ['Servientrega', 'Interrapidisimo', 'Coordinadora']

    # Verificar si ya hay datos en la base para el peso específico
    conn = sqlite3.connect('cotizaciones.db')
    conn.row_factory = sqlite3.Row
    cursor = conn.cursor()
    cursor.execute("""
        SELECT * FROM cotizaciones 
        WHERE origen=? AND destino=? AND peso=? AND valor_declarado=?
    """, (origen, destino, peso_solicitado, valor_declarado))
    datos_existentes = cursor.fetchall()
    conn.close()

    if not datos_existentes:
        print(f"🔍 No hay datos para {peso_solicitado}kg. Consultando todos los pesos (2-30)...")
        # for peso in range(2, 31):
        for empresa in empresas:
            registros = cotizador.verificar_cotizacion_existente(empresa, origen, destino, peso_solicitado, valor_declarado)
            if not registros:
                if empresa == 'Servientrega':
                    cotizador.cotizar_servientrega(origen, destino, peso_solicitado, valor_declarado)
                elif empresa == 'Interrapidisimo':
                    cotizador.cotizar_interrapidisimo(origen, destino, int(peso_solicitado), valor_declarado)
                elif empresa == 'Coordinadora':
                    cotizador.cotizar_coordinadora(origen, destino, peso_solicitado, valor_declarado)

    # Una vez consultado todo, mostramos solo el peso solicitado
    conn = sqlite3.connect('cotizaciones.db')
    conn.row_factory = sqlite3.Row
    cursor = conn.cursor()

    if servicio_input:
        cursor.execute("""
            SELECT * FROM cotizaciones 
            WHERE origen=? AND destino=? AND peso=? AND valor_declarado=? AND UPPER(servicio)=?
        """, (origen, destino, peso_solicitado, valor_declarado, servicio_input))
    else:
        cursor.execute("""
            SELECT * FROM cotizaciones 
            WHERE origen=? AND destino=? AND peso=? AND valor_declarado=?
        """, (origen, destino, peso_solicitado, valor_declarado))

    registros_finales = cursor.fetchall()
    conn.close()

    if registros_finales:
        df = pd.DataFrame([dict(row) for row in registros_finales])
        df = df.drop_duplicates(subset=[
            'empresa', 'origen', 'destino', 'peso', 'valor_declarado', 'servicio', 'precio', 'transporte'
        ])
        resultados = df.to_dict('records')
        return render_template('dashboard.html', resultados=resultados)
    else:
        return "❌ No se encontraron resultados, incluso después de ejecutar las cotizaciones."

    
    

@app.route('/upload', methods=['POST'])
def upload():
    if 'excel_file' not in request.files:
        flash("No se ha seleccionado ningún archivo.", "error")
        return redirect(url_for('index'))

    file = request.files['excel_file']
    if file.filename == '':
        flash("No se ha seleccionado ningún archivo.", "error")
        return redirect(url_for('index'))

    if file and file.filename.endswith('.xlsx'):
        try:
            # Generar un nombre de archivo único para evitar conflictos
            filename = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{file.filename}"
            filepath = os.path.join(UPLOAD_FOLDER, filename)
            
            # Intentar guardar el archivo con manejo de errores mejorado
            try:
                file.save(filepath)
            except PermissionError:
                # Si hay error de permisos, intentar usar un directorio temporal
                import tempfile
                temp_dir = tempfile.gettempdir()
                temp_upload_folder = os.path.join(temp_dir, 'cotizaciones_uploads')
                os.makedirs(temp_upload_folder, exist_ok=True)
                filepath = os.path.join(temp_upload_folder, filename)
                file.save(filepath)
                print(f"Archivo guardado en ubicación alternativa: {filepath}")

            # Cargar el archivo Excel
            df = pd.read_excel(filepath)
            print(f"Archivo cargado: {filepath} con {len(df)} filas")
            
            # Verificar las columnas necesarias
            columnas_requeridas = ['origen', 'destino', 'peso', 'valor_declarado']
            columnas_alternativas = ['Codigo_Origen', 'Codigo_Destino', 'Peso', 'Valor_Declarado']
            
            # Comprobar si existen las columnas requeridas o sus alternativas
            columnas_df = df.columns.str.lower()
            columnas_a_usar = {}
            
            for i, col_req in enumerate(columnas_requeridas):
                if col_req in columnas_df:
                    columnas_a_usar[col_req] = col_req
                elif columnas_alternativas[i].lower() in columnas_df:
                    columnas_a_usar[col_req] = columnas_alternativas[i]
                else:
                    # Si no encuentra la columna, intentar buscar por coincidencia parcial
                    coincidencias = [col for col in df.columns if col_req in col.lower()]
                    if coincidencias:
                        columnas_a_usar[col_req] = coincidencias[0]
                    else:
                        # Para peso y valor_declarado, usar valores predeterminados si no existen
                        if col_req == 'peso':
                            columnas_a_usar[col_req] = None
                        elif col_req == 'valor_declarado':
                            columnas_a_usar[col_req] = None
                        else:
                            flash(f"El archivo no contiene la columna '{col_req}' o equivalente.", "error")
                            return redirect(url_for('index'))
            
            print(f"Columnas a usar: {columnas_a_usar}")
            
            cotizador = CotizadorUnificado()
            resultados_masivos = []
            navegador_inicializado = False
            
            # Lista de todas las empresas que queremos cotizar
            todas_empresas = ['Servientrega', 'Interrapidisimo', 'Coordinadora']
            
            # Procesar cada fila del Excel
            for index, row in df.iterrows():
                for peso in range(2, 31):  # pesos del 2 al 30
                    resultados_por_peso = []  # almacena los resultados solo de este peso

                    for index, row in df.iterrows():
                        origen = normalizar_texto(row[columnas_a_usar['origen']])
                        destino = normalizar_texto(row[columnas_a_usar['destino']])
                        valor_declarado = float(row[columnas_a_usar['valor_declarado']]) if columnas_a_usar['valor_declarado'] else 50000

                        for empresa in ['Servientrega', 'Interrapidisimo', 'Coordinadora']:
                            if not verificar_cotizacion_existente(empresa, origen, destino, peso, valor_declarado):
                                # Realiza la cotización con tu lógica existente
                                resultados = cotizador.cotizar_servientrega(origen, destino, peso, valor_declarado) if empresa == 'Servientrega' else \
                                            cotizador.cotizar_interrapidisimo(origen, destino, peso, valor_declarado) if empresa == 'Interrapidisimo' else \
                                            cotizador.cotizar_coordinadora(origen, destino, peso, valor_declarado)
                                
                                for r in resultados:
                                    cotizacion = {
                                        'fecha_consulta': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                                        'empresa': empresa,
                                        'origen': origen,
                                        'destino': destino,
                                        'peso': peso,
                                        'valor_declarado': valor_declarado,
                                        'precio': r[3],
                                        'servicio': r[0],
                                        'tiempo_entrega': r[1],
                                        'transporte': r[2]
                                    }
                                    guardar_resultados_unificados(cotizacion)
                                    resultados_por_peso.append(cotizacion)

                    # Después de procesar todas las filas con este peso, guardar Excel
                    if resultados_por_peso:
                        df_peso = pd.DataFrame(resultados_por_peso)
                        nombre_archivo = f"peso_{peso}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                        ruta_archivo = os.path.join(CONSULTAS_FOLDER, nombre_archivo)
                        df_peso.to_excel(ruta_archivo, index=False)
                        print(f"✅ Archivo generado para peso {peso}: {ruta_archivo}")


                try:
                    # Obtener origen y destino de las columnas identificadas y normalizar
                    origen = normalizar_texto(row[columnas_a_usar['origen']])
                    destino = normalizar_texto(row[columnas_a_usar['destino']])
                    
                    # Obtener peso y valor_declarado si existen, o usar valores predeterminados
                    if columnas_a_usar['peso']:
                        peso_valor = row[columnas_a_usar['peso']]
                        pesos = [float(peso_valor) if not pd.isna(peso_valor) else 29]
                    else:
                        # Si no hay columna de peso, usamos el rango de 2 a 30
                        pesos = [float(i) for i in range(2, 31)]
                    
                    if columnas_a_usar['valor_declarado']:
                        valor_declarado_valor = row[columnas_a_usar['valor_declarado']]
                        valores_declarados = [float(valor_declarado_valor) if not pd.isna(valor_declarado_valor) else 50000]
                    else:
                        valores_declarados = [50000]
                    
                    print(f"Procesando fila {index}: Origen={origen}, Destino={destino}")
                    
                    # Procesar cada peso y valor declarado
                    for peso in pesos:
                        for valor_declarado in valores_declarados:
                            # Verificar qué empresas necesitan cotización
                            empresas_faltantes = []
                            for empresa in todas_empresas:
                                if not verificar_cotizacion_existente(empresa, origen, destino, peso, valor_declarado):
                                    empresas_faltantes.append(empresa)
                            
                            if not empresas_faltantes:
                                print(f"Todas las cotizaciones para {origen}-{destino}, peso {peso}kg ya existen.")
                                
                                # Cargar datos existentes de la bse de datos para mostrarlos
                                conn = sqlite3.connect('cotizaciones.db')
                                cursor = conn.cursor()
                                cursor.execute("""
                                    SELECT empresa, origen, destino, peso, valor_declarado, precio, 
                                           servicio, tiempo_entrega, transporte, fecha_consulta 
                                    FROM cotizaciones 
                                    WHERE origen=? AND destino=? AND peso=? AND valor_declarado=?
                                """, (origen, destino, peso, valor_declarado))
                                
                                for res in cursor.fetchall():
                                    resultados_masivos.append({
                                        'fecha_consulta': res[9],
                                        'empresa': res[0],
                                        'origen': res[1],
                                        'destino': res[2],
                                        'peso': res[3],
                                        'valor_declarado': res[4],
                                        'precio': res[5],
                                        'servicio': res[6],
                                        'tiempo_entrega': res[7],
                                        'transporte': res[8]
                                    })
                                conn.close()
                                print(f"✅ Datos cargados del Excel: {res['empresa']} - {res['origen']} a {res['destino']}, {res['peso']}kg")
                                # except Exception as e:
                                print(f"❌ Error al procesar fila del Excel: {str(e)}")
                                continue
                                # Modificar esta sección donde procesas los resultados existentes
                                # if os.path.exists('cotizaciones.xlsx'):
                                #     df_existente = pd.read_excel('cotizaciones.xlsx')
                                #     resultados_existentes = df_existente[
                                #         (df_existente['origen'] == origen) &
                                #         (df_existente['destino'] == destino) &
                                #         (df_existente['peso'] == peso) &
                                #         (df_existente['valor_declarado'] == valor_declarado)
                                #     ]
                                #     for _, res in resultados_existentes.iterrows():
                                #         try:
                                #             resultados_masivos.append({
                                #                 'fecha_consulta': res.get('fecha_consulta', res.get('fecha', str(datetime.now()))),
                                #                 'empresa': res['empresa'],
                                #                 'origen': res['origen'],
                                #                 'destino': res['destino'],
                                #                 'peso': float(res['peso']),
                                #                 'valor_declarado': float(res['valor_declarado']),
                                #                 'precio': float(res['precio']),
                                #                 'servicio': str(res['servicio']),
                                #                 'tiempo_entrega': str(res['tiempo_entrega']),
                                #                 'transporte': str(res['transporte'])
                                #             })
                                         
                            
                            # Inicializar navegador si es necesario
                            if not navegador_inicializado and empresas_faltantes:
                                cotizador.inicializar_navegador()
                                navegador_inicializado = True
                            
                            # Realizar cotizaciones faltantes
                            for empresa in empresas_faltantes:
                                try:
                                    resultados = None
                                    print(f"Cotizando con {empresa} para {origen}-{destino}, peso {peso}kg...")
                                    
                                    if empresa == 'Servientrega':
                                        resultados = cotizador.cotizar_servientrega(origen, destino, peso, valor_declarado)
                                    elif empresa == 'Interrapidisimo':
                                        resultados = cotizador.cotizar_interrapidisimo(origen, destino, peso, valor_declarado)
                                    elif empresa == 'Coordinadora':
                                        resultados = cotizador.cotizar_coordinadora(origen, destino, peso, valor_declarado)
                                    
                                    if resultados:
                                        # Guardar resultados
                                        conn = sqlite3.connect('cotizaciones.db')
                                        for cotizacion in resultados:
                                            cotizacion_dict = {
                                                'fecha_consulta': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                                'empresa': empresa,
                                                'origen': origen,
                                                'destino': destino,
                                                'peso': peso,
                                                'valor_declarado': valor_declarado,
                                                'precio': cotizacion[3],
                                                'servicio': cotizacion[0],
                                                'tiempo_entrega': cotizacion[1],
                                                'transporte': cotizacion[2]
                                            }
                                            resultados_masivos.append(cotizacion_dict)
                                            
                                            guardar_resultados_unificados(cotizacion_dict)
    
                                            print(f"Cotización exitosa con {empresa}: {len(resultados)} resultados")
                                            
                                            # Insertar en la base de datos
                                            with conn:
                                                conn.execute('''
                                                    INSERT INTO cotizaciones 
                                                    (empresa, origen, destino, peso, valor_declarado, precio, fecha, servicio, tiempo_entrega, transporte, fecha_consulta)
                                                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                                                ''', (
                                                    empresa, origen, destino, peso, valor_declarado, cotizacion[3],
                                                    datetime.now(), cotizacion[0], cotizacion[1], cotizacion[2],
                                                    cotizacion_dict['fecha_consulta']
                                                ))
                                                print(f"✅ Cotización guardada en la base de datos: Empresa={empresa}, Origen={origen}, Destino={destino}, Peso={peso}kg, Valor Declarado={valor_declarado}, Precio={cotizacion[3]}")
                                                
                                        conn.close()
                                        print(f"Cotización exitosa con {empresa}: {len(resultados)} resultados")
                                except Exception as e:
                                    print(f"Error con {empresa} para {origen}-{destino}, peso {peso}kg: {str(e)}")
                                    traceback.print_exc()
                
                except Exception as e:
                    print(f"Error procesando fila {index}: {str(e)}")
                    traceback.print_exc()
                    continue
            
            # Cerrar el navegador después de todas las cotizaciones
            if navegador_inicializado:
                cotizador.cerrar()
            
            # Actualizar archivo unificado
            actualizar_archivo_unificado()
            
            # Guardar resultados en Excel
            if resultados_masivos:
                resultados_df = pd.DataFrame(resultados_masivos)
                resultados_filepath = os.path.join(CONSULTAS_FOLDER, f"resultados_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
                resultados_df.to_excel(resultados_filepath, index=False)
                print(f"Resultados guardados en {resultados_filepath}")
                
                flash(f"Consulta masiva ejecutada con éxito. Se procesaron {len(df)} filas y se obtuvieron {len(resultados_masivos)} resultados.", "success")
            else:
                flash("No se obtuvieron resultados nuevos de la consulta masiva.", "warning")
            
            return redirect(url_for('index'))

        except Exception as e:
            flash(f"Error procesando el archivo: {str(e)}", "error")
            traceback.print_exc()
            return redirect(url_for('index'))

    else:
        flash("El archivo debe ser un archivo Excel (.xlsx).", "error")
        return redirect(url_for('index'))

@app.route('/download')
def download():
    try:
        archivos = os.listdir(CONSULTAS_FOLDER)
        if not archivos:
            flash("No hay archivos disponibles para descargar.", "error")
            return redirect(url_for('index'))

        archivo_mas_reciente = max(archivos, key=lambda x: os.path.getctime(os.path.join(CONSULTAS_FOLDER, x)))
        archivo_path = os.path.join(CONSULTAS_FOLDER, archivo_mas_reciente)
        return send_file(archivo_path, as_attachment=True)

    except Exception as e:
        flash(f"Error al descargar el archivo: {str(e)}", "error")
        return redirect(url_for('index'))
        
@app.route('/download_unificado')
def download_unificado():
    try:
        # Conectar a la base de datos y obtener todos los registros
        conn = sqlite3.connect('cotizaciones.db')
        query = """
            SELECT 
                fecha_consulta, empresa, origen, destino, 
                peso, valor_declarado, precio, servicio, 
                tiempo_entrega, transporte
            FROM cotizaciones 
            ORDER BY fecha_consulta DESC
        """
        df = pd.read_sql_query(query, conn)
        conn.close()

        if df.empty:
            flash("No hay datos disponibles para descargar.", "warning")
            return redirect(url_for('index'))
            
        # Registrar datos antes de la limpieza
        registros_antes = len(df)
        logger.info(f"Registros antes de eliminar duplicados para exportación: {registros_antes}")
        
        # Eliminar duplicados considerando empresa, origen, destino, peso, valor_declarado, transporte y precio
        # Esto mantendrá solo un registro por cada combinación única de estos campos
        # independientemente del valor en el campo 'servicio'
                # Separar registros de Servientrega y otras empresas
        servientrega_mask = df['empresa'] == 'Servientrega'
        df_servientrega = df[servientrega_mask].drop_duplicates(
            subset=['empresa', 'origen', 'destino', 'peso', 'valor_declarado', 'transporte', 'precio', 'servicio']
        )
        df_otras = df[~servientrega_mask].drop_duplicates(
            subset=['empresa', 'origen', 'destino', 'peso', 'valor_declarado', 'transporte', 'precio', 'servicio']
        )
        df_sin_duplicados = pd.concat([df_servientrega, df_otras])
        
        # Registrar cuántos duplicados se eliminaron
        duplicados_eliminados = registros_antes - len(df_sin_duplicados)
        logger.info(f"Duplicados eliminados para exportación: {duplicados_eliminados}")
        logger.info(f"Registros después de eliminar duplicados para exportación: {len(df_sin_duplicados)}")
        
        # Usar el DataFrame sin duplicados para la exportación
        df = df_sin_duplicados

        # Crear nombre único para el archivo
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        filename = f'cotizaciones_export_{timestamp}.xlsx'
        export_path = os.path.join(CONSULTAS_FOLDER, filename)

        # Guardar DataFrame en Excel con formato mejorado
        with pd.ExcelWriter(export_path, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Cotizaciones')
            
            # Obtener la hoja de trabajo
            worksheet = writer.sheets['Cotizaciones']
            
            # Ajustar el ancho de las columnas
            for idx, col in enumerate(df.columns):
                max_length = max(
                    df[col].astype(str).apply(len).max(),
                    len(str(col))
                ) + 2
                worksheet.column_dimensions[chr(65 + idx)].width = max_length

        # Usar mensajes sin caracteres Unicode para evitar problemas de codificación
        logger.info(f"Archivo exportado: {filename} con {len(df)} registros")
        print(f"Archivo exportado: {filename} con {len(df)} registros")
        
        # Enviar el archivo al usuario
        return send_file(
            export_path,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

    except Exception as e:
        # Usar mensajes sin caracteres Unicode para evitar problemas de codificación
        logger.error(f"Error al exportar datos: {str(e)}")
        print(f"Error al exportar datos: {str(e)}")
        flash(f"Error al generar el archivo de descarga: {str(e)}", "error")
        return redirect(url_for('index'))
        
@app.route('/consulta_db')
def consulta_db():
    conn = sqlite3.connect('cotizaciones.db')
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM cotizaciones ORDER BY fecha_consulta DESC")
    resultados = cursor.fetchall()
    conn.close()
    
    resultados_list = []
    for res in resultados:
        resultados_list.append({
            'fecha_consulta': res[11],
            'empresa': res[1],
            'origen': res[2],
            'destino': res[3],
            'peso': res[4],
            'valor_declarado': res[5],
            'precio': res[6],
            'servicio': res[8],
            'tiempo_entrega': res[9],
            'transporte': res[10]
        })
    
    return render_template('consulta_db.html', resultados=resultados_list)

if __name__ == '__main__':
    reiniciar_base_datos()
    eliminar_duplicados_en_bd()# Llamar a la función al inicio
    app.run(debug=True, host='127.0.0.1', port=5003)