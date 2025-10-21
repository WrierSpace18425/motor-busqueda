from flask import Flask, render_template, request, jsonify, send_file
import pandas as pd
import numpy as np
from datetime import datetime
import os
import json
import pika
import threading
import uuid
from werkzeug.utils import secure_filename
import re

# Verificar que las librerías de Excel estén instaladas
try:
    import openpyxl
    print("✓ openpyxl instalado correctamente")
except ImportError:
    print("⚠ WARNING: openpyxl no está instalado. Archivos .xlsx no funcionarán.")
    print("   Instala con: pip install openpyxl")

try:
    import xlrd
    print("✓ xlrd instalado correctamente")
except ImportError:
    print("⚠ WARNING: xlrd no está instalado. Archivos .xls antiguos no funcionarán.")
    print("   Instala con: pip install xlrd")

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024  # 100MB max
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['ALLOWED_EXTENSIONS'] = {'csv', 'xlsx', 'xls'}  # Permitir CSV y Excel
app.config['SECRET_KEY'] = 'tu_clave_secreta_aqui'

# Asegurar que existan las carpetas necesarias
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

# Variables globales para almacenar datos
data_store = {
    'df': None,
    'filename': None,
    'search_index': {}
}

# Configuración de RabbitMQ
RABBITMQ_HOST = 'localhost'
RABBITMQ_QUEUE = 'search_queue'
search_results_cache = {}


class RabbitMQConnection:
    """Manejo de conexión a RabbitMQ"""
    def __init__(self):
        self.connection = None
        self.channel = None
        
    def connect(self):
        try:
            self.connection = pika.BlockingConnection(
                pika.ConnectionParameters(host=RABBITMQ_HOST)
            )
            self.channel = self.connection.channel()
            self.channel.queue_declare(queue=RABBITMQ_QUEUE, durable=True)
            return True
        except Exception as e:
            print(f"Error conectando a RabbitMQ: {e}")
            return False
    
    def close(self):
        if self.connection and not self.connection.is_closed:
            self.connection.close()


def build_search_index(df):
    """
    Construye un índice invertido para búsquedas rápidas
    Optimizado para millones de registros
    """
    search_index = {}
    
    if 'Nombre completo' not in df.columns:
        return search_index
    
    for idx, row in df.iterrows():
        nombre_completo = str(row['Nombre completo']).strip()
        
        # Normalizar el nombre (minúsculas, sin acentos adicionales)
        nombre_normalizado = nombre_completo.lower()
        
        # Indexar nombre completo
        if nombre_normalizado not in search_index:
            search_index[nombre_normalizado] = []
        search_index[nombre_normalizado].append(idx)
        
        # Indexar palabras individuales
        palabras = nombre_normalizado.split()
        for palabra in palabras:
            if len(palabra) > 0:
                if palabra not in search_index:
                    search_index[palabra] = []
                search_index[palabra].append(idx)
    
    return search_index


def normalize_text(text):
    """Normaliza texto para búsqueda"""
    return str(text).lower().strip()


def allowed_file(filename):
    """Verifica si el archivo tiene una extensión permitida"""
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in app.config['ALLOWED_EXTENSIONS']


def read_file(filepath):
    """
    Lee un archivo CSV o Excel y retorna un DataFrame
    Maneja múltiples formatos y encodings automáticamente
    """
    file_extension = filepath.rsplit('.', 1)[1].lower()
    
    print(f"Intentando leer archivo con extensión: .{file_extension}")
    
    try:
        if file_extension == 'csv':
            # Intentar diferentes encodings para CSV
            encodings = ['utf-8', 'latin-1', 'iso-8859-1', 'cp1252']
            
            for encoding in encodings:
                try:
                    df = pd.read_csv(filepath, encoding=encoding)
                    print(f"✓ Archivo CSV leído con encoding: {encoding}")
                    return df
                except UnicodeDecodeError:
                    continue
                except Exception as e:
                    if encoding == encodings[-1]:
                        raise Exception(f"Error leyendo CSV: {str(e)}")
                    continue
            
            raise Exception("No se pudo leer el archivo CSV con ningún encoding")
        
        elif file_extension == 'xlsx':
            # Leer archivo Excel moderno (.xlsx)
            print("Leyendo archivo .xlsx con openpyxl...")
            df = pd.read_excel(filepath, engine='openpyxl')
            print(f"✓ Archivo Excel .xlsx leído correctamente")
            print(f"  Filas: {len(df)}, Columnas: {len(df.columns)}")
            return df
            
        elif file_extension == 'xls':
            # Leer archivo Excel antiguo (.xls)
            print("Leyendo archivo .xls con xlrd...")
            df = pd.read_excel(filepath, engine='xlrd')
            print(f"✓ Archivo Excel .xls leído correctamente")
            print(f"  Filas: {len(df)}, Columnas: {len(df.columns)}")
            return df
        else:
            raise Exception(f"Formato de archivo no soportado: .{file_extension}")
    
    except ImportError as e:
        if 'openpyxl' in str(e):
            raise Exception("La librería 'openpyxl' no está instalada. Ejecuta: pip install openpyxl")
        elif 'xlrd' in str(e):
            raise Exception("La librería 'xlrd' no está instalada. Ejecuta: pip install xlrd")
        else:
            raise Exception(f"Error de importación: {str(e)}")
    except Exception as e:
        raise Exception(f"Error al leer el archivo .{file_extension}: {str(e)}")


def search_in_dataframe(query, df, search_index):
    """
    Búsqueda optimizada usando el índice
    """
    if df is None or df.empty:
        return pd.DataFrame()
    
    query_normalized = normalize_text(query)
    
    # Búsqueda exacta primero
    if query_normalized in search_index:
        indices = search_index[query_normalized]
        results = df.iloc[indices].copy()
        results['match_type'] = 'exact'
        return results
    
    # Búsqueda parcial por palabras
    palabras = query_normalized.split()
    matching_indices = set()
    
    for palabra in palabras:
        if palabra in search_index:
            matching_indices.update(search_index[palabra])
    
    if matching_indices:
        results = df.iloc[list(matching_indices)].copy()
        results['match_type'] = 'partial'
        return results
    
    # Búsqueda fallback (más lenta, para casos especiales)
    mask = df['Nombre completo'].str.lower().str.contains(query_normalized, na=False, regex=False)
    results = df[mask].copy()
    results['match_type'] = 'fallback'
    
    return results


def process_duplicates(df):
    """
    Procesa duplicados y retorna información consolidada
    """
    if 'Nombre completo' not in df.columns:
        return []
    
    # Contar duplicados
    name_counts = df['Nombre completo'].value_counts()
    
    # Obtener información detallada de cada nombre
    duplicate_info = []
    
    for nombre in df['Nombre completo'].unique():
        count = name_counts[nombre]
        registros = df[df['Nombre completo'] == nombre]
        
        duplicate_info.append({
            'nombre': nombre,
            'cantidad': int(count),
            'registros': registros.to_dict('records')
        })
    
    # Ordenar por cantidad de duplicados (descendente)
    duplicate_info.sort(key=lambda x: x['cantidad'], reverse=True)
    
    return duplicate_info


def process_search_task(task_id, query):
    """
    Procesa búsqueda de forma asíncrona
    """
    try:
        df = data_store['df']
        search_index = data_store['search_index']
        
        if df is None:
            search_results_cache[task_id] = {
                'status': 'error',
                'message': 'No hay datos cargados'
            }
            return
        
        # Realizar búsqueda
        results = search_in_dataframe(query, df, search_index)
        
        # Procesar duplicados en resultados
        duplicate_info = process_duplicates(results)
        
        # Almacenar resultados
        search_results_cache[task_id] = {
            'status': 'completed',
            'total_results': len(results),
            'duplicates': duplicate_info,
            'query': query,
            'timestamp': datetime.now().isoformat()
        }
        
    except Exception as e:
        search_results_cache[task_id] = {
            'status': 'error',
            'message': str(e)
        }


@app.route('/')
def index():
    """Página principal"""
    return render_template('index.html')


@app.route('/upload', methods=['POST'])
def upload_file():
    """Carga y procesa el archivo CSV o Excel"""
    print("\n" + "="*60)
    print("NUEVA PETICIÓN DE CARGA RECIBIDA")
    print("="*60)
    
    try:
        print("1. Verificando archivo en request...")
        if 'file' not in request.files:
            print("✗ No se encontró 'file' en request.files")
            return jsonify({'error': 'No se encontró archivo'}), 400
        
        file = request.files['file']
        print(f"✓ Archivo encontrado: {file.filename}")
        
        if file.filename == '':
            print("✗ Nombre de archivo vacío")
            return jsonify({'error': 'No se seleccionó archivo'}), 400
        
        if not allowed_file(file.filename):
            print(f"✗ Extensión no permitida: {file.filename}")
            return jsonify({'error': 'Solo se permiten archivos CSV, XLSX o XLS'}), 400
        
        # Guardar archivo
        print("2. Guardando archivo...")
        filename = secure_filename(file.filename)
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)
        print(f"✓ Archivo guardado en: {filepath}")
        
        file_size = os.path.getsize(filepath) / 1024 / 1024  # MB
        print(f"✓ Tamaño del archivo: {file_size:.2f} MB")
        
        print(f"\n{'='*60}")
        print(f"Procesando archivo: {filename}")
        print(f"{'='*60}")
        
        # Leer archivo (CSV o Excel)
        print("3. Leyendo archivo...")
        df = read_file(filepath)
        print(f"✓ Archivo leído correctamente")
        
        # Limpiar nombres de columnas (quitar espacios extra)
        df.columns = df.columns.str.strip()
        
        print(f"\n4. Analizando estructura:")
        print(f"   Columnas encontradas ({len(df.columns)}): {list(df.columns)}")
        print(f"   Filas totales: {len(df):,}")
        
        # Verificar que tenga la columna "Nombre completo" (flexible)
        nombre_col = None
        for col in df.columns:
            if 'nombre' in col.lower() and 'completo' in col.lower():
                nombre_col = col
                break
        
        if nombre_col is None:
            # Si no se encuentra, buscar solo "nombre"
            for col in df.columns:
                if col.lower() == 'nombre' or 'nombre' in col.lower():
                    nombre_col = col
                    print(f"⚠ Usando columna '{col}' como nombre completo")
                    break
        
        if nombre_col is None:
            print("✗ No se encontró columna de nombres")
            return jsonify({
                'error': 'No se encontró ninguna columna de nombre',
                'columnas_encontradas': list(df.columns),
                'sugerencia': 'El archivo debe tener una columna con nombres (ej: "Nombre completo", "Nombre", etc.)'
            }), 400
        
        print(f"✓ Columna de nombres encontrada: '{nombre_col}'")
        
        # Si la columna no se llama exactamente "Nombre completo", renombrarla
        if nombre_col != 'Nombre completo':
            df.rename(columns={nombre_col: 'Nombre completo'}, inplace=True)
            print(f"✓ Columna '{nombre_col}' renombrada a 'Nombre completo'")
        
        # Limpiar datos NaN en nombres
        registros_antes = len(df)
        df = df[df['Nombre completo'].notna()]
        df = df[df['Nombre completo'].astype(str).str.strip() != '']
        registros_despues = len(df)
        
        if registros_antes > registros_despues:
            print(f"⚠ Se eliminaron {registros_antes - registros_despues} registros sin nombre")
        
        print(f"✓ Registros válidos: {registros_despues:,}")
        
        # Construir índice de búsqueda
        print("\n5. Construyendo índice de búsqueda...")
        search_index = build_search_index(df)
        print(f"✓ Índice construido con {len(search_index):,} entradas únicas")
        
        # Almacenar en memoria
        print("\n6. Almacenando en memoria...")
        data_store['df'] = df
        data_store['filename'] = filename
        data_store['search_index'] = search_index
        
        print(f"\n{'='*60}")
        print("✓ CARGA COMPLETADA EXITOSAMENTE")
        print(f"{'='*60}\n")
        
        return jsonify({
            'success': True,
            'filename': filename,
            'total_records': len(df),
            'columns': list(df.columns),
            'message': f'✓ Archivo cargado exitosamente. {len(df):,} registros procesados.'
        })
        
    except Exception as e:
        print(f"\n{'='*60}")
        print(f"✗ ERROR EN CARGA")
        print(f"{'='*60}")
        print(f"Tipo de error: {type(e).__name__}")
        print(f"Mensaje: {str(e)}")
        import traceback
        print(f"Traceback completo:")
        traceback.print_exc()
        print(f"{'='*60}\n")
        return jsonify({'error': f'Error procesando archivo: {str(e)}'}), 500


@app.route('/search', methods=['POST'])
def search():
    """Realiza búsqueda en los datos"""
    try:
        query = request.json.get('query', '').strip()
        
        if not query:
            return jsonify({'error': 'Debe proporcionar un término de búsqueda'}), 400
        
        if data_store['df'] is None:
            return jsonify({'error': 'No hay datos cargados. Por favor cargue un archivo CSV primero.'}), 400
        
        # Crear ID único para esta búsqueda
        task_id = str(uuid.uuid4())
        
        # Procesar búsqueda en thread separado (simulando RabbitMQ)
        thread = threading.Thread(
            target=process_search_task,
            args=(task_id, query)
        )
        thread.start()
        
        return jsonify({
            'task_id': task_id,
            'message': 'Búsqueda iniciada'
        })
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/search/status/<task_id>', methods=['GET'])
def search_status(task_id):
    """Obtiene el estado de una búsqueda"""
    if task_id not in search_results_cache:
        return jsonify({'status': 'processing'})
    
    result = search_results_cache[task_id]
    
    # Limitar cantidad de registros enviados al cliente
    if result.get('status') == 'completed':
        duplicates = result.get('duplicates', [])
        
        # Solo enviar primeros 100 nombres con sus detalles
        limited_duplicates = []
        for dup in duplicates[:100]:
            limited_dup = dup.copy()
            # Limitar registros individuales
            limited_dup['registros'] = dup['registros'][:50]
            limited_duplicates.append(limited_dup)
        
        result_copy = result.copy()
        result_copy['duplicates'] = limited_duplicates
        result_copy['total_unique_names'] = len(duplicates)
        
        return jsonify(result_copy)
    
    return jsonify(result)


@app.route('/update', methods=['POST'])
def update_record():
    """Actualiza un registro específico"""
    print("\n" + "="*60)
    print("PETICIÓN DE ACTUALIZACIÓN RECIBIDA")
    print("="*60)
    
    try:
        data = request.json
        nombre_original = data.get('nombre_original')
        registro_index = data.get('registro_index', 0)
        updates = data.get('updates', {})
        
        print(f"Nombre: {nombre_original}")
        print(f"Índice: {registro_index}")
        print(f"Actualizaciones: {updates}")
        
        if data_store['df'] is None:
            print("✗ No hay datos cargados")
            return jsonify({'error': 'No hay datos cargados'}), 400
        
        df = data_store['df']
        
        # Encontrar el registro específico
        mask = df['Nombre completo'] == nombre_original
        indices = df[mask].index.tolist()
        
        print(f"Registros encontrados con ese nombre: {len(indices)}")
        
        if registro_index >= len(indices):
            print(f"✗ Índice inválido: {registro_index} >= {len(indices)}")
            return jsonify({'error': 'Índice de registro inválido'}), 400
        
        idx = indices[registro_index]
        print(f"Actualizando índice del DataFrame: {idx}")
        
        # Actualizar campos
        for campo, valor in updates.items():
            if campo in df.columns:
                df.at[idx, campo] = valor
                print(f"  ✓ {campo}: {valor}")
            else:
                print(f"  ⚠ Campo '{campo}' no existe en el DataFrame")
        
        # Reconstruir índice si se modificó el nombre
        if 'Nombre completo' in updates:
            print("Reconstruyendo índice de búsqueda...")
            data_store['search_index'] = build_search_index(df)
            print("✓ Índice reconstruido")
        
        # Guardar cambios en el archivo (opcional pero recomendado)
        if data_store['filename']:
            try:
                filepath = os.path.join(app.config['UPLOAD_FOLDER'], data_store['filename'])
                
                # Determinar formato del archivo
                if filepath.endswith('.csv'):
                    df.to_csv(filepath, index=False, encoding='utf-8-sig')
                    print(f"✓ Cambios guardados en CSV: {filepath}")
                elif filepath.endswith('.xlsx'):
                    df.to_excel(filepath, index=False, engine='openpyxl')
                    print(f"✓ Cambios guardados en Excel: {filepath}")
                else:
                    print("⚠ Formato de archivo no soportado para guardar")
            except Exception as e:
                print(f"⚠ No se pudo guardar en archivo: {str(e)}")
                # No es crítico, continuamos
        
        print("="*60)
        print("✓ ACTUALIZACIÓN COMPLETADA")
        print("="*60 + "\n")
        
        return jsonify({
            'success': True,
            'message': 'Registro actualizado exitosamente'
        })
        
    except Exception as e:
        print(f"\n{'='*60}")
        print(f"✗ ERROR EN ACTUALIZACIÓN")
        print(f"{'='*60}")
        print(f"Error: {str(e)}")
        import traceback
        traceback.print_exc()
        print(f"{'='*60}\n")
        return jsonify({'error': str(e)}), 500


@app.route('/stats', methods=['GET'])
def get_stats():
    """Obtiene estadísticas de los datos"""
    try:
        if data_store['df'] is None:
            return jsonify({'error': 'No hay datos cargados'}), 400
        
        df = data_store['df']
        
        stats = {
            'total_records': len(df),
            'columns': list(df.columns),
            'duplicate_names': len(df[df.duplicated(subset=['Nombre completo'], keep=False)]),
            'unique_names': df['Nombre completo'].nunique(),
            'filename': data_store['filename']
        }
        
        return jsonify(stats)
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/export', methods=['POST'])
def export_results():
    """Exporta resultados de búsqueda a CSV"""
    try:
        task_id = request.json.get('task_id')
        
        if task_id not in search_results_cache:
            return jsonify({'error': 'No se encontraron resultados para exportar'}), 404
        
        result = search_results_cache[task_id]
        
        if result.get('status') != 'completed':
            return jsonify({'error': 'La búsqueda no ha finalizado'}), 400
        
        # Crear DataFrame con resultados
        duplicates = result.get('duplicates', [])
        
        export_data = []
        for dup in duplicates:
            for registro in dup['registros']:
                registro_copy = registro.copy()
                registro_copy['Cantidad_Duplicados'] = dup['cantidad']
                export_data.append(registro_copy)
        
        df_export = pd.DataFrame(export_data)
        
        # Guardar como CSV
        export_filename = f"resultados_{task_id[:8]}.csv"
        export_path = os.path.join(app.config['UPLOAD_FOLDER'], export_filename)
        df_export.to_csv(export_path, index=False, encoding='utf-8-sig')
        
        return send_file(
            export_path,
            mimetype='text/csv',
            as_attachment=True,
            download_name=export_filename
        )
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500


if __name__ == '__main__':
    print("=" * 60)
    print("Motor de Búsqueda Avanzado - Sistema de Inscripciones")
    print("=" * 60)
    print("\nIniciando servidor Flask...")
    print("Accede a: http://localhost:5000")
    print("\nPresiona Ctrl+C para detener el servidor\n")
    
    app.run(debug=True, host='0.0.0.0', port=5000)