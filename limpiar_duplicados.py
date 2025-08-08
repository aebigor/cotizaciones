import sqlite3
import os
import logging

# Configurar logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

def limpiar_duplicados():
    try:
        # Conectar a la base de datos
        conn = sqlite3.connect('cotizaciones.db')
        cursor = conn.cursor()
        
        # Obtener el número de registros antes de la limpieza
        cursor.execute("SELECT COUNT(*) FROM cotizaciones")
        registros_antes = cursor.fetchone()[0]
        print(f"Registros antes de la limpieza: {registros_antes}")
        
        # Eliminar duplicados considerando todos los campos relevantes
        cursor.execute("""
            DELETE FROM cotizaciones
            WHERE id NOT IN (
                SELECT MAX(id) FROM cotizaciones
                GROUP BY empresa, origen, destino, peso, valor_declarado, servicio, transporte
            )
        """)
        
        # Obtener cuántos registros se eliminaron
        registros_eliminados = cursor.rowcount
        conn.commit()
        
        # Obtener el número de registros después de la limpieza
        cursor.execute("SELECT COUNT(*) FROM cotizaciones")
        registros_despues = cursor.fetchone()[0]
        
        # Mostrar estadísticas por empresa
        cursor.execute("SELECT empresa, COUNT(*) as total FROM cotizaciones GROUP BY empresa")
        estadisticas = cursor.fetchall()
        
        print(f"\nRegistros eliminados: {registros_eliminados}")
        print(f"Registros después de la limpieza: {registros_despues}")
        
        print("\nEstadísticas por empresa:")
        for empresa, total in estadisticas:
            print(f"  - {empresa}: {total} registros")
        
        # Actualizar el índice para incluir servicio y transporte
        cursor.execute("""
            CREATE INDEX IF NOT EXISTS idx_params ON cotizaciones 
            (empresa, origen, destino, peso, valor_declarado, servicio, transporte)
        """)
        conn.commit()
        
        print("\nLimpieza completada con éxito")
        
    except Exception as e:
        print(f"Error durante la limpieza: {str(e)}")
        import traceback
        traceback.print_exc()
    finally:
        if 'conn' in locals():
            conn.close()

if __name__ == "__main__":
    limpiar_duplicados()