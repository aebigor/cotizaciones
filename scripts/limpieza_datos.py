import pandas as pd
import sqlite3
import os
import re
import unicodedata
import logging
from datetime import datetime

# Configurar logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    filename='limpieza_datos.log'
)
logger = logging.getLogger(__name__)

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

# Función para limpiar nombres de ciudades
def limpiar_ciudad(ciudad):
    if not isinstance(ciudad, str):
        return ciudad
    
    # Normalizar el texto primero
    ciudad = normalizar_texto(ciudad)
    
    # Manejar específicamente el caso "BOGOTA - BOGOTA"
    if re.search(r'BOGOTA\s*[-]?\s*BOGOTA', ciudad, re.IGNORECASE):
        return "BOGOTA"
    
    # Eliminar guiones y espacios múltiples
    ciudad = re.sub(r'\s*-\s*', ' ', ciudad)  # Reemplazar guiones con espacios
    ciudad = re.sub(r'\s+', ' ', ciudad)      # Eliminar espacios múltiples
    
    # Eliminar patrones como "BOGOTA BOGOTA" o "MEDELLIN MEDELLIN"
    # Buscar patrones donde la misma palabra se repite
    palabras = ciudad.split()
    if len(palabras) > 1:
        # Si hay palabras repetidas consecutivas, dejar solo una
        palabras_unicas = []
        for i, palabra in enumerate(palabras):
            if i == 0 or palabra != palabras[i-1]:
                palabras_unicas.append(palabra)
        
        # Si la primera y última palabra son iguales (ej: "BOGOTA DC BOGOTA")
        if len(palabras) >= 3 and palabras[0] == palabras[-1]:
            palabras_unicas = palabras_unicas[:-1]
        
        ciudad = ' '.join(palabras_unicas)
    
    # Eliminar sufijos comunes que se repiten
    ciudad = re.sub(r'(\w+)\s+\1', r'\1', ciudad)
    
    # Normalizar ciudades comunes
    ciudad_original = ciudad
    
    # Patrones específicos para ciudades principales
    patrones_ciudades = {
        r'BOGOTA\s+D\.?C\.?': 'BOGOTA',
        r'MEDELLIN\s+ANTIOQUIA': 'MEDELLIN',
        r'CALI\s+VALLE': 'CALI',
        r'BARRANQUILLA\s+ATLANTICO': 'BARRANQUILLA',
        r'CARTAGENA\s+BOLIVAR': 'CARTAGENA',
        r'BUCARAMANGA\s+SANTANDER': 'BUCARAMANGA',
        r'PEREIRA\s+RISARALDA': 'PEREIRA',
        r'MANIZALES\s+CALDAS': 'MANIZALES',
        r'CUCUTA\s+NORTE\s+DE\s+SANTANDER': 'CUCUTA',
        r'IBAGUE\s+TOLIMA': 'IBAGUE',
        r'VILLAVICENCIO\s+META': 'VILLAVICENCIO',
        r'SANTA\s+MARTA\s+MAGDALENA': 'SANTA MARTA',
        r'PASTO\s+NARINO': 'PASTO',
        r'MONTERIA\s+CORDOBA': 'MONTERIA',
        r'NEIVA\s+HUILA': 'NEIVA',
        r'POPAYAN\s+CAUCA': 'POPAYAN',
        r'ARMENIA\s+QUINDIO': 'ARMENIA'
    }
    
    # Aplicar patrones
    for patron, reemplazo in patrones_ciudades.items():
        ciudad = re.sub(patron, reemplazo, ciudad)
    
    # Si no hubo cambios y hay más de una palabra, tomar solo la primera palabra
    # Esto ayuda con casos como "BOGOTA CUNDINAMARCA" -> "BOGOTA"
    if ciudad == ciudad_original and len(palabras) > 1:
        ciudad = palabras[0]
    
    return ciudad.strip()

# Función para eliminar duplicados en la base de datos
def limpiar_base_datos():
    logger.info("Iniciando limpieza de base de datos")
    try:
        # Conectar a la base de datos
        conn = sqlite3.connect('cotizaciones.db')
        cursor = conn.cursor()
        
        # Obtener todos los registros
        cursor.execute("SELECT * FROM cotizaciones")
        registros = cursor.fetchall()
        
        # Obtener nombres de columnas
        cursor.execute("PRAGMA table_info(cotizaciones)")
        columnas = [col[1] for col in cursor.fetchall()]
        
        # Crear DataFrame con los datos
        df = pd.DataFrame(registros, columns=columnas)
        
        # Guardar copia de seguridad antes de modificar
        backup_path = f"backup_cotizaciones_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        df.to_excel(backup_path, index=False)
        logger.info(f"Copia de seguridad creada: {backup_path}")
        
        # Número de registros antes de la limpieza
        registros_antes = len(df)
        logger.info(f"Registros antes de la limpieza: {registros_antes}")
        
        # Guardar los valores originales para comparar después
        df_original = df.copy()
        
        # Limpiar nombres de ciudades
        df['origen'] = df['origen'].apply(limpiar_ciudad)
        df['destino'] = df['destino'].apply(limpiar_ciudad)
        
        # Encontrar registros donde se cambiaron los nombres de ciudades
        cambios_origen = []
        cambios_destino = []
        for i, row in df.iterrows():
            if df_original.loc[i, 'origen'] != row['origen']:
                cambios_origen.append(f"{df_original.loc[i, 'origen']} → {row['origen']}")
            if df_original.loc[i, 'destino'] != row['destino']:
                cambios_destino.append(f"{df_original.loc[i, 'destino']} → {row['destino']}")
        
        # Eliminar duplicados considerando también el tipo de servicio, transporte y precio para todas las empresas
        df_sin_duplicados = df.copy()
        # Aplicar regla especial para Servientrega
        servientrega_mask = df_sin_duplicados['empresa'] == 'Servientrega'
        if servientrega_mask.any():
            # Mantener solo un registro por combinación de parámetros incluyendo servicio, transporte y precio
            df_sin_duplicados.loc[servientrega_mask] = df_sin_duplicados[servientrega_mask].drop_duplicates(
                subset=['empresa', 'origen', 'destino', 'peso', 'valor_declarado', 'servicio', 'transporte', 'precio']
            )
        # Para otras empresas, aplicar la misma lógica incluyendo el servicio
        otras_empresas_mask = ~servientrega_mask
        if otras_empresas_mask.any():
            df_sin_duplicados.loc[otras_empresas_mask] = df_sin_duplicados[otras_empresas_mask].drop_duplicates(
                subset=['empresa', 'origen', 'destino', 'peso', 'valor_declarado', 'servicio', 'transporte', 'precio']
            )
        # Eliminar filas que se convirtieron en NaN durante el proceso
        df_sin_duplicados = df_sin_duplicados.dropna(subset=['empresa'])
        
        # Número de registros después de la limpieza
        registros_despues = len(df_sin_duplicados)
        duplicados_eliminados = registros_antes - registros_despues
        logger.info(f"Registros después de la limpieza: {registros_despues}")
        logger.info(f"Duplicados eliminados: {duplicados_eliminados}")
        
        # Registrar cambios de nombres de ciudades
        cambios_origen_unicos = list(set(cambios_origen))
        cambios_destino_unicos = list(set(cambios_destino))
        logger.info(f"Cambios en nombres de origen: {len(cambios_origen_unicos)}")
        logger.info(f"Cambios en nombres de destino: {len(cambios_destino_unicos)}")
        
        for cambio in cambios_origen_unicos[:20]:  # Limitar a 20 ejemplos en el log
            logger.info(f"Cambio origen: {cambio}")
        
        for cambio in cambios_destino_unicos[:20]:  # Limitar a 20 ejemplos en el log
            logger.info(f"Cambio destino: {cambio}")
        
        # Recrear la tabla con los datos limpios
        cursor.execute("DROP TABLE IF EXISTS cotizaciones_temp")
        
        # Crear tabla temporal
        cursor.execute('''
            CREATE TABLE cotizaciones_temp (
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
        
        # Insertar datos limpios en la tabla temporal
        for _, row in df_sin_duplicados.iterrows():
            cursor.execute('''
                INSERT INTO cotizaciones_temp 
                (empresa, origen, destino, peso, valor_declarado, precio, fecha, 
                servicio, tiempo_entrega, transporte, fecha_consulta)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (
                row['empresa'], row['origen'], row['destino'], row['peso'],
                row['valor_declarado'], row['precio'], row['fecha'],
                row['servicio'], row['tiempo_entrega'], row['transporte'],
                row['fecha_consulta']
            ))
        
        # Reemplazar la tabla original con la temporal
        cursor.execute("DROP TABLE IF EXISTS cotizaciones_backup")
        cursor.execute("ALTER TABLE cotizaciones RENAME TO cotizaciones_backup")
        cursor.execute("ALTER TABLE cotizaciones_temp RENAME TO cotizaciones")
        
        # Crear índices para mejorar rendimiento
        cursor.execute('''CREATE INDEX IF NOT EXISTS idx_params ON cotizaciones 
                        (empresa, origen, destino, peso, valor_declarado, servicio, transporte)''')
        
        conn.commit()
        
        # Actualizar el archivo Excel
        if os.path.exists('cotizaciones.xlsx'):
            df_sin_duplicados.to_excel('cotizaciones.xlsx', index=False)
            logger.info("Archivo Excel actualizado con datos limpios")
        
        # Preparar mensaje de resumen
        mensaje_resumen = f"Limpieza completada con éxito:\n"
        mensaje_resumen += f"- Registros antes: {registros_antes}\n"
        mensaje_resumen += f"- Registros después: {registros_despues}\n"
        mensaje_resumen += f"- Duplicados eliminados: {duplicados_eliminados}\n"
        mensaje_resumen += f"- Nombres de origen normalizados: {len(cambios_origen_unicos)}\n"
        mensaje_resumen += f"- Nombres de destino normalizados: {len(cambios_destino_unicos)}\n"
        
        # Agregar ejemplos de cambios si hay alguno
        if cambios_origen_unicos:
            mensaje_resumen += f"\nEjemplos de cambios en origen:\n"
            for cambio in cambios_origen_unicos[:5]:  # Mostrar solo 5 ejemplos
                mensaje_resumen += f"  * {cambio}\n"
        
        if cambios_destino_unicos:
            mensaje_resumen += f"\nEjemplos de cambios en destino:\n"
            for cambio in cambios_destino_unicos[:5]:  # Mostrar solo 5 ejemplos
                mensaje_resumen += f"  * {cambio}\n"
        
        logger.info("Limpieza de base de datos completada con éxito")
        return True, mensaje_resumen
        
    except Exception as e:
        logger.error(f"Error durante la limpieza de la base de datos: {str(e)}")
        import traceback
        logger.error(traceback.format_exc())
        return False, f"Error durante la limpieza: {str(e)}"
    
    finally:
        if 'conn' in locals():
            conn.close()

# Función para verificar si un registro ya existe en la base de datos
def verificar_registro_existente(conn, empresa, origen, destino, peso, valor_declarado, precio=None, transporte=None):
    cursor = conn.cursor()
    
    # Normalizar los valores de origen y destino antes de la comparación
    origen_normalizado = limpiar_ciudad(origen)
    destino_normalizado = limpiar_ciudad(destino)
    
    # Consulta base para todas las empresas
    consulta_base = """
        SELECT COUNT(*) FROM cotizaciones 
        WHERE empresa = ? 
        AND origen = ? 
        AND destino = ? 
        AND ABS(peso - ?) < 0.01 
        AND ABS(valor_declarado - ?) < 0.01
    """
    
    parametros = [empresa, origen_normalizado, destino_normalizado, peso, valor_declarado]
    
    # Si es Servientrega y se proporcionan precio y transporte, incluirlos en la verificación
    if empresa == 'Servientrega' and precio is not None and transporte is not None:
        consulta_base = consulta_base.replace('WHERE', 'WHERE transporte = ? AND ABS(precio - ?) < 0.01 AND')
        parametros = [transporte, precio] + parametros
    
    # Ejecutar la consulta
    cursor.execute(consulta_base, tuple(parametros))
    
    resultado = cursor.fetchone()[0]
    return resultado > 0

# Función para importar datos desde Excel y limpiarlos
def importar_y_limpiar_excel(ruta_excel, comparar_con_bd=False):
    logger.info(f"Importando datos desde Excel: {ruta_excel}")
    try:
        # Verificar si el archivo existe
        if not os.path.exists(ruta_excel):
            return False, "El archivo Excel no existe"
        
        # Leer el archivo Excel
        df = pd.read_excel(ruta_excel)
        
        # Verificar columnas mínimas necesarias
        columnas_requeridas = ['empresa', 'origen', 'destino', 'peso', 'valor_declarado']
        columnas_faltantes = [col for col in columnas_requeridas if col not in df.columns]
        
        if columnas_faltantes:
            return False, f"Faltan columnas en el Excel: {', '.join(columnas_faltantes)}"
        
        # Guardar los valores originales para comparar después
        df_original = df.copy()
        
        # Limpiar nombres de ciudades
        df['origen'] = df['origen'].apply(limpiar_ciudad)
        df['destino'] = df['destino'].apply(limpiar_ciudad)
        
        # Encontrar registros donde se cambiaron los nombres de ciudades
        cambios_origen = []
        cambios_destino = []
        for i, row in df.iterrows():
            if str(df_original.loc[i, 'origen']) != str(row['origen']):
                cambios_origen.append(f"{df_original.loc[i, 'origen']} → {row['origen']}")
            if str(df_original.loc[i, 'destino']) != str(row['destino']):
                cambios_destino.append(f"{df_original.loc[i, 'destino']} → {row['destino']}")
        
        # Eliminar duplicados en el Excel considerando también el tipo de servicio
        registros_antes = len(df)
        df_sin_duplicados = df.drop_duplicates(subset=['empresa', 'origen', 'destino', 'peso', 'valor_declarado', 'servicio', 'precio', 'transporte', 'tipo_transporte'])
        registros_despues = len(df_sin_duplicados)
        duplicados_eliminados_excel = registros_antes - registros_despues
        
        # Si se solicita comparar con la base de datos
        registros_duplicados_bd = 0
        if comparar_con_bd:
            logger.info("Comparando registros con la base de datos")
            conn = sqlite3.connect('cotizaciones.db')
            
            # Filtrar registros que ya existen en la base de datos
            registros_unicos = []
            for _, row in df_sin_duplicados.iterrows():
                if not verificar_registro_existente(
                    conn, 
                    row['empresa'], 
                    row['origen'], 
                    row['destino'], 
                    row['peso'], 
                    row['valor_declarado'],
                    row['transporte'],
                    row['precio']
                ):
                    registros_unicos.append(row)
            
            # Contar cuántos registros estaban duplicados en la BD
            registros_duplicados_bd = len(df_sin_duplicados) - len(registros_unicos)
            logger.info(f"Se encontraron {registros_duplicados_bd} registros que ya existen en la base de datos")
            
            # Actualizar el DataFrame sin duplicados
            if registros_unicos:
                df_sin_duplicados = pd.DataFrame(registros_unicos)
            else:
                df_sin_duplicados = pd.DataFrame(columns=df.columns)
            
            conn.close()
        
        # Registrar cambios de nombres de ciudades
        cambios_origen_unicos = list(set(cambios_origen))
        cambios_destino_unicos = list(set(cambios_destino))
        logger.info(f"Cambios en nombres de origen en Excel: {len(cambios_origen_unicos)}")
        logger.info(f"Cambios en nombres de destino en Excel: {len(cambios_destino_unicos)}")
        
        for cambio in cambios_origen_unicos[:20]:  # Limitar a 20 ejemplos en el log
            logger.info(f"Cambio origen Excel: {cambio}")
        
        for cambio in cambios_destino_unicos[:20]:  # Limitar a 20 ejemplos en el log
            logger.info(f"Cambio destino Excel: {cambio}")
        
        # Guardar Excel limpio
        ruta_limpia = ruta_excel.replace('.xlsx', '_limpio.xlsx')
        df_sin_duplicados.to_excel(ruta_limpia, index=False)
        
        logger.info(f"Excel limpiado. Se eliminaron {duplicados_eliminados_excel} registros duplicados del Excel")
        if comparar_con_bd:
            logger.info(f"Se encontraron {registros_duplicados_bd} registros que ya existen en la base de datos")
        
        # Preparar mensaje de resumen
        mensaje_resumen = f"Excel limpiado con éxito:\n"
        mensaje_resumen += f"- Registros originales: {registros_antes}\n"
        mensaje_resumen += f"- Duplicados eliminados en Excel: {duplicados_eliminados_excel}\n"
        
        if comparar_con_bd:
            mensaje_resumen += f"- Registros que ya existen en la base de datos: {registros_duplicados_bd}\n"
            mensaje_resumen += f"- Registros únicos para importar: {len(df_sin_duplicados)}\n"
        else:
            mensaje_resumen += f"- Registros después de limpieza: {registros_despues}\n"
            
        mensaje_resumen += f"- Nombres de origen normalizados: {len(cambios_origen_unicos)}\n"
        mensaje_resumen += f"- Nombres de destino normalizados: {len(cambios_destino_unicos)}\n"
        mensaje_resumen += f"- Archivo guardado como: {ruta_limpia}\n"
        
        # Agregar ejemplos de cambios si hay alguno
        if cambios_origen_unicos:
            mensaje_resumen += f"\nEjemplos de cambios en origen:\n"
            for cambio in cambios_origen_unicos[:5]:  # Mostrar solo 5 ejemplos
                mensaje_resumen += f"  * {cambio}\n"
        
        if cambios_destino_unicos:
            mensaje_resumen += f"\nEjemplos de cambios en destino:\n"
            for cambio in cambios_destino_unicos[:5]:  # Mostrar solo 5 ejemplos
                mensaje_resumen += f"  * {cambio}\n"
        
        return True, mensaje_resumen, df_sin_duplicados if len(df_sin_duplicados) > 0 else None
        
    except Exception as e:
        logger.error(f"Error durante la limpieza del Excel: {str(e)}")
        import traceback
        logger.error(traceback.format_exc())
        return False, f"Error durante la limpieza del Excel: {str(e)}", None

# Función para importar datos del DataFrame a la base de datos
def importar_df_a_bd(df):
    logger.info(f"Importando {len(df)} registros a la base de datos")
    try:
        conn = sqlite3.connect('cotizaciones.db')
        cursor = conn.cursor()
        
        # Contador de registros importados
        registros_importados = 0
        
        # Insertar cada registro en la base de datos
        for _, row in df.iterrows():
            # Verificar si el registro ya existe (doble verificación)
            precio = row['precio'] if 'precio' in row and pd.notna(row['precio']) else None
            transporte = row['transporte'] if 'transporte' in row and pd.notna(row['transporte']) else None
            
            if not verificar_registro_existente(
                conn, 
                row['empresa'], 
                row['origen'], 
                row['destino'], 
                row['peso'], 
                row['valor_declarado'],
                precio=precio,
                transporte=transporte
            ):
                # Preparar los valores para la inserción
                valores = (
                    row['empresa'], row['origen'], row['destino'], row['peso'],
                    row['valor_declarado']
                )
                
                # Verificar si existen las columnas opcionales
                columnas_opcionales = ['precio', 'fecha', 'servicio', 'tiempo_entrega', 'transporte', 'fecha_consulta']
                for col in columnas_opcionales:
                    if col in row and pd.notna(row[col]):
                        valores += (row[col],)
                    else:
                        valores += (None,)
                
                # Insertar en la base de datos
                cursor.execute('''
                    INSERT INTO cotizaciones 
                    (empresa, origen, destino, peso, valor_declarado, precio, fecha, 
                    servicio, tiempo_entrega, transporte, fecha_consulta)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ''', valores)
                
                registros_importados += 1
        
        conn.commit()
        logger.info(f"Se importaron {registros_importados} registros a la base de datos")
        return True, f"Se importaron {registros_importados} registros a la base de datos"
    
    except Exception as e:
        logger.error(f"Error durante la importación a la base de datos: {str(e)}")
        import traceback
        logger.error(traceback.format_exc())
        return False, f"Error durante la importación: {str(e)}"
    
    finally:
        if 'conn' in locals():
            conn.close()

# Función principal que puede ser llamada desde app.py
def ejecutar_limpieza_completa(ruta_excel=None, importar_excel=False):
    resultados = []
    
    # Primero limpiar la base de datos
    exito_db, mensaje_db = limpiar_base_datos()
    resultados.append("=== LIMPIEZA DE BASE DE DATOS ===")
    resultados.append(mensaje_db)
    
    # Si se proporcionó un Excel, limpiarlo también
    if ruta_excel:
        resultados.append("\n=== LIMPIEZA DE ARCHIVO EXCEL ===")
        # Comparar con la base de datos para evitar duplicados
        exito_excel, mensaje_excel, df_limpio = importar_y_limpiar_excel(ruta_excel, comparar_con_bd=True)
        resultados.append(mensaje_excel)
        
        # Si el Excel se limpió correctamente y se solicita importar
        if exito_excel and importar_excel and df_limpio is not None and len(df_limpio) > 0:
            resultados.append("\n=== IMPORTACIÓN A BASE DE DATOS ===")
            exito_import, mensaje_import = importar_df_a_bd(df_limpio)
            resultados.append(mensaje_import)
        elif exito_excel and df_limpio is not None and len(df_limpio) > 0:
            resultados.append("\nNota: El archivo Excel ha sido limpiado y se han identificado registros únicos.")
            resultados.append(f"Si desea importar estos {len(df_limpio)} registros a la base de datos,")
            resultados.append("utilice la función de 'Importar Excel' en la sección de consulta masiva o ejecute")
            resultados.append("esta función con el parámetro importar_excel=True.")
        elif exito_excel and (df_limpio is None or len(df_limpio) == 0):
            resultados.append("\nNota: No se encontraron registros únicos para importar a la base de datos.")
            resultados.append("Todos los registros del Excel ya existen en la base de datos.")
    
    # Formatear el mensaje final con mejor presentación
    mensaje_final = "\n".join(resultados)
    
    # Determinar si todo el proceso fue exitoso
    exito_total = exito_db and (not ruta_excel or exito_excel)
    
    return exito_total, mensaje_final

# Si se ejecuta directamente este script
if __name__ == "__main__":
    exito, mensaje = limpiar_base_datos()
    print(mensaje)