from flask import Flask, render_template, request, redirect, url_for, flash, send_file, session, jsonify
from functools import wraps
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import func
import pandas as pd
from datetime import datetime, timedelta
import os
from io import BytesIO

app = Flask(__name__)

# --- Configuración de la Base de Datos ---
BASE_DIR = os.path.abspath(os.path.dirname(__file__))
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///' + os.path.join(BASE_DIR, 'data', 'impresiones.db')
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
db = SQLAlchemy(app)

# --- Configuración de la clave secreta para flash messages ---
app.secret_key = 'una_clave_secreta_muy_segura_y_larga_para_flask_app' # ¡CAMBIA ESTO POR UNA CLAVE REAL Y ÚNICA!

# --- Contraseña del panel de administración ---
ADMIN_PASSWORD = 'admin123'  # ← CAMBIA ESTO por tu contraseña deseada

# Decorador para proteger rutas de admin
def login_requerido(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if not session.get('admin_logueado'):
            flash('Debes iniciar sesión para acceder al panel de administración.', 'error')
            return redirect(url_for('admin_login'))
        return f(*args, **kwargs)
    return decorated_function

# --- Modelo de Base de Datos (Tabla de Registros) ---
class RegistroImpresion(db.Model):
    id = db.Column(db.Integer, primary_key=True) # ID único para cada registro
    usuario = db.Column(db.String(80), nullable=False)
    cantidad = db.Column(db.Integer, nullable=False)
    servicio = db.Column(db.String(50), nullable=False)
    tipo_hoja = db.Column(db.String(50), nullable=False)
    fecha = db.Column(db.String(10), nullable=False) # Guarda la fecha como string 'DD-MM-YY'

    def __repr__(self):
        return f'<RegistroImpresion {self.usuario} - {self.fecha}>'

# --- Modelo de Base de Datos (Tabla de Usuarios) ---
class Usuario(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    nombre = db.Column(db.String(200), nullable=False, unique=True)

    def __repr__(self):
        return f'<Usuario {self.nombre}>'

# Ruta al archivo Excel original (para la migración inicial)
DATA_EXCEL_FILE = os.path.join(BASE_DIR, 'impresiones.xlsx')
USUARIOS_EXCEL_FILE = os.path.join(BASE_DIR, 'usuarios.xlsx') # Ruta absoluta al archivo de usuarios

# Función para obtener usuarios desde la BD (con fallback al Excel)
def obtener_usuarios():
    usuarios_db = Usuario.query.order_by(Usuario.nombre).all()
    if usuarios_db:
        return [u.nombre for u in usuarios_db]
    # Fallback: leer desde Excel si la tabla está vacía
    if os.path.exists(USUARIOS_EXCEL_FILE):
        try:
            df = pd.read_excel(USUARIOS_EXCEL_FILE)
            if "Nombres" in df.columns:
                return df["Nombres"].tolist()
            else:
                print(f"Advertencia: El archivo '{USUARIOS_EXCEL_FILE}' no tiene columna 'Nombres'.")
                return []
        except Exception as e:
            print(f"Error al leer '{USUARIOS_EXCEL_FILE}': {e}")
            return []
    return []

# Función para migrar usuarios desde usuarios.xlsx a la BD
def migrar_usuarios_a_db():
    if not os.path.exists(USUARIOS_EXCEL_FILE):
        print(f"El archivo '{USUARIOS_EXCEL_FILE}' no existe. Saltando migración de usuarios.")
        return
    try:
        df = pd.read_excel(USUARIOS_EXCEL_FILE)
        if "Nombres" not in df.columns:
            print(f"Advertencia: El archivo no tiene columna 'Nombres'. No se migraron usuarios.")
            return
        # Limpiar tabla antes de importar
        db.session.query(Usuario).delete()
        db.session.commit()
        count = 0
        for nombre in df["Nombres"].dropna().unique():
            nombre = str(nombre).strip()
            if nombre:
                db.session.add(Usuario(nombre=nombre))
                count += 1
        db.session.commit()
        print(f"Migración de usuarios completada. Se importaron {count} usuarios.")
    except Exception as e:
        db.session.rollback()
        print(f"Error al migrar usuarios: {e}")

# --- Función para migrar datos de Excel a la DB (EJECUTAR SOLO UNA VEZ) ---
# Esta función es robusta para manejar varios formatos de fecha del Excel
def migrar_excel_a_db():
    if os.path.exists(DATA_EXCEL_FILE):
        print(f"Intentando migrar datos de Excel '{DATA_EXCEL_FILE}' a la base de datos...")
        try:
            df = pd.read_excel(DATA_EXCEL_FILE)
            registros_migrados = 0

            # Borrar todos los registros existentes en la DB antes de migrar (para evitar duplicados al re-ejecutar)
            # COMENTA ESTA LÍNEA SI NO QUIERES BORRAR DATOS EXISTENTES EN LA DB CADA VEZ QUE MIGRES
            db.session.query(RegistroImpresion).delete()
            db.session.commit()
            print("Base de datos de impresiones limpiada antes de la migración.")

            for index, row in df.iterrows():
                fecha_excel = row.get('Fecha') # Usar .get para evitar KeyError si la columna no existe

                if pd.isna(fecha_excel): # Manejar valores nulos si los hay
                    print(f"Advertencia: Fecha nula encontrada en la fila {index}. Saltando registro.")
                    continue
                
                fecha_str = ""
                if isinstance(fecha_excel, datetime):
                    # Si ya es un objeto datetime (con o sin hora), formateamos a DD-MM-YY
                    fecha_str = fecha_excel.strftime('%d-%m-%y')
                else: # Si es un string, intentamos parsear.
                    try:
                        # Intentar parsear con formato completo (con hora)
                        dt_obj = datetime.strptime(str(fecha_excel), '%d-%m-%y %H:%M:%S')
                        fecha_str = dt_obj.strftime('%d-%m-%y')
                    except ValueError:
                        try:
                            # Intentar parsear con formato sin hora (solo fecha)
                            dt_obj = datetime.strptime(str(fecha_excel), '%d-%m-%y')
                            fecha_str = dt_obj.strftime('%d-%m-%y')
                        except ValueError:
                            # Si no coincide, intentar con un formato más común de Excel: DD/MM/YYYY
                            try:
                                dt_obj = datetime.strptime(str(fecha_excel).split(' ')[0], '%d/%m/%Y')
                                fecha_str = dt_obj.strftime('%d-%m-%y')
                            except ValueError:
                                # Último intento: YYYY-MM-DD (formato ISO)
                                try:
                                    dt_obj = datetime.strptime(str(fecha_excel).split(' ')[0], '%Y-%m-%d')
                                    fecha_str = dt_obj.strftime('%d-%m-%y')
                                except ValueError:
                                    print(f"Advertencia: No se pudo parsear la fecha '{fecha_excel}' en la fila {index}. Saltando registro.")
                                    continue # Saltamos este registro si la fecha no se puede parsear

                nuevo_registro = RegistroImpresion(
                    usuario=row['Usuario'],
                    cantidad=row['Cantidad'],
                    servicio=row['Servicio'],
                    tipo_hoja=row['Tipo de Hoja'],
                    fecha=fecha_str # Aquí ya está en 'DD-MM-YY'
                )
                db.session.add(nuevo_registro)
                registros_migrados += 1
            db.session.commit()
            print(f"Migración completada. Se migraron {registros_migrados} registros.")
            # Opcional: Renombrar o mover el archivo Excel para evitar futuras migraciones accidentales
            # os.rename(DATA_EXCEL_FILE, DATA_EXCEL_FILE + ".migrated")
        except Exception as e:
            print(f"Error general durante la migración de Excel a DB: {e}")
            db.session.rollback() # Deshacer si hay un error
    else:
        print(f"El archivo '{DATA_EXCEL_FILE}' no existe para migrar. Saltando migración.")


@app.route('/')
def index():
    # Obtener parámetros de filtro de la URL
    filtro_usuario = request.args.get('searchUsuario', '')
    filtro_fecha_inicio_str = request.args.get('searchFechaInicio', '')
    filtro_fecha_fin_str = request.args.get('searchFechaFin', '')
    filtro_servicio = request.args.get('filterServicio', '')

    # Construir la consulta base
    query = RegistroImpresion.query

    # Aplicar filtros de usuario y servicio directamente en la DB
    if filtro_usuario:
        query = query.filter(RegistroImpresion.usuario.ilike(f'%{filtro_usuario}%'))
    if filtro_servicio:
        query = query.filter_by(servicio=filtro_servicio)

    # Obtener todos los registros que coinciden con los filtros de usuario y servicio
    # Esto traerá *todos* los registros que cumplan esos criterios para luego filtrar por fecha en Pandas
    registros_filtrados_db = query.order_by(RegistroImpresion.id.desc()).all()

    # Convertir a DataFrame para facilitar el filtrado por rango de fechas y preparación de gráficos/KPIs
    df_filtrado = pd.DataFrame([{
        'id': r.id, # Incluir el ID para la acción de eliminar
        'Usuario': r.usuario,
        'Cantidad': r.cantidad,
        'Servicio': r.servicio,
        'Tipo de Hoja': r.tipo_hoja,
        'Fecha_str': r.fecha, # La fecha original en string 'DD-MM-YY'
        'Fecha_dt': datetime.strptime(r.fecha, '%d-%m-%y') # Convertir a datetime para poder comparar y ordenar
    } for r in registros_filtrados_db])

    # Aplicar filtro de rango de fechas en el DataFrame de Pandas
    fecha_inicio_dt = None
    if filtro_fecha_inicio_str:
        try:
            fecha_inicio_dt = datetime.strptime(filtro_fecha_inicio_str, '%Y-%m-%d')
        except ValueError:
            print(f"Advertencia: Fecha de inicio inválida: {filtro_fecha_inicio_str}")
            fecha_inicio_dt = None

    fecha_fin_dt = None
    if filtro_fecha_fin_str:
        try:
            fecha_fin_dt = datetime.strptime(filtro_fecha_fin_str, '%Y-%m-%d')
        except ValueError:
            print(f"Advertencia: Fecha de fin inválida: {filtro_fecha_fin_str}")
            fecha_fin_dt = None

    if fecha_inicio_dt:
        df_filtrado = df_filtrado[df_filtrado['Fecha_dt'] >= fecha_inicio_dt]
    if fecha_fin_dt:
        # Añadimos un día a la fecha fin para incluir todo el día final
        df_filtrado = df_filtrado[df_filtrado['Fecha_dt'] < fecha_fin_dt + timedelta(days=1)]


    # --- Preparación de datos para el gráfico ---
    chart_data = {}
    if not df_filtrado.empty:
        df_filtrado['Fecha_Formato_Grafico'] = df_filtrado['Fecha_dt'].dt.strftime('%d/%m/%Y')

        for index, row in df_filtrado.iterrows():
            fecha = row['Fecha_Formato_Grafico']
            servicio = row['Servicio']
            cantidad = row['Cantidad']
            if fecha not in chart_data:
                chart_data[fecha] = {"Impresión": 0, "Fotocopia": 0, "Escáner": 0, "Resmas": 0}
            chart_data[fecha][servicio] += cantidad

    fechas_grafico = sorted(chart_data.keys(), key=lambda d: datetime.strptime(d, '%d/%m/%Y'))
    datos_impresion = [chart_data[fecha]["Impresión"] for fecha in fechas_grafico] if chart_data else []
    datos_fotocopia = [chart_data[fecha]["Fotocopia"] for fecha in fechas_grafico] if chart_data else []
    datos_escaner = [chart_data[fecha]["Escáner"] for fecha in fechas_grafico] if chart_data else []
    datos_resmas = [chart_data[fecha]["Resmas"] for fecha in fechas_grafico] if chart_data else []

    # --- Preparación de datos para la tabla (últimos 10 registros del resultado filtrado) ---
    # Ordenar por fecha_dt descendente para mostrar los más recientes en la tabla
    if not df_filtrado.empty:
        df_filtrado_para_tabla = df_filtrado.sort_values(by='Fecha_dt', ascending=False)
        registros_tabla = df_filtrado_para_tabla.head(10).to_dict(orient='records')
        # Ajustamos la columna 'Fecha' para que sea el string original de nuevo (Fecha_str)
        for record in registros_tabla:
            record['Fecha'] = record['Fecha_str']
    else:
        registros_tabla = []


    # --- Cálculo de KPIs y Estadísticas (basado en df_filtrado) ---
    total_filtrado = df_filtrado['Cantidad'].sum() if not df_filtrado.empty else 0
    
    cantidades_por_servicio = df_filtrado.groupby('Servicio')['Cantidad'].sum().to_dict() \
                                if not df_filtrado.empty else {"Impresión": 0, "Fotocopia": 0, "Escáner": 0, "Resmas": 0}
    
    servicio_mas_usado = max(cantidades_por_servicio, key=cantidades_por_servicio.get) \
                            if any(v > 0 for v in cantidades_por_servicio.values()) else "N/A"

    # --- Cálculo del total de impresiones hoy (basado en TODOS los datos, no filtrados) ---
    todos_los_registros_sin_filtro = RegistroImpresion.query.all()
    total_hoy = 0
    hoy_formato_dd_mm_yy = datetime.now().strftime('%d-%m-%y')
    for r in todos_los_registros_sin_filtro:
        if r.fecha == hoy_formato_dd_mm_yy:
            total_hoy += r.cantidad

    usuarios = obtener_usuarios()
    return render_template(
        "index.html",
        registros=registros_tabla,
        usuarios=usuarios,
        fechas_grafico=fechas_grafico,
        datos_impresion=datos_impresion,
        datos_fotocopia=datos_fotocopia,
        datos_escaner=datos_escaner,
        datos_resmas=datos_resmas,
        total_impresiones_hoy=total_hoy,
        # Variables para mantener el estado de los filtros en la UI
        filtro_usuario=filtro_usuario,
        filtro_fecha_inicio=filtro_fecha_inicio_str,
        filtro_fecha_fin=filtro_fecha_fin_str,
        filtro_servicio=filtro_servicio,
        # Variables para KPIs
        total_filtrado=total_filtrado,
        cantidades_por_servicio=cantidades_por_servicio,
        servicio_mas_usado=servicio_mas_usado
    )

@app.route('/api/usuario_total/<nombre>')
def get_usuario_total(nombre):
    total = db.session.query(func.sum(RegistroImpresion.cantidad)).filter(RegistroImpresion.usuario == nombre).scalar() or 0
    return jsonify({'total': total})

@app.route('/guardar', methods=['POST'])
def guardar():
    usuario = request.form['usuario']
    cantidad = int(request.form['cantidad'])
    servicio = request.form['servicio']
    tipo_hoja = request.form['tipo_hoja']

    fecha = datetime.now().strftime('%d-%m-%y')

    try:
        # Calcular total previo para la alerta en el backend si fuera necesario
        total_previo = db.session.query(func.sum(RegistroImpresion.cantidad)).filter(RegistroImpresion.usuario == usuario).scalar() or 0
        nuevo_total = total_previo + cantidad

        nuevo_registro = RegistroImpresion(
            usuario=usuario,
            cantidad=cantidad,
            servicio=servicio,
            tipo_hoja=tipo_hoja,
            fecha=fecha
        )
        db.session.add(nuevo_registro)
        db.session.commit()
        
        if nuevo_total > 10000:
            flash(f'¡ATENCIÓN! {usuario} ha superado las 10,000 impresiones (Total: {nuevo_total}).', 'warning')
        else:
            flash('Registro guardado exitosamente!', 'success')
            
    except Exception as e:
        db.session.rollback()
        flash(f'Error al guardar el registro: {e}', 'error')

    return redirect(url_for('index'))

@app.route('/exportar_datos')
def exportar_datos():
    filtro_usuario = request.args.get('searchUsuario', '')
    filtro_fecha_inicio_str = request.args.get('searchFechaInicio', '')
    filtro_fecha_fin_str = request.args.get('searchFechaFin', '')
    filtro_servicio = request.args.get('filterServicio', '')

    query = RegistroImpresion.query

    if filtro_usuario:
        query = query.filter(RegistroImpresion.usuario.ilike(f'%{filtro_usuario}%'))
    if filtro_servicio:
        query = query.filter_by(servicio=filtro_servicio)

    registros_filtrados_db = query.order_by(RegistroImpresion.id.desc()).all()

    df_export = pd.DataFrame([{
        'Usuario': r.usuario,
        'Cantidad': r.cantidad,
        'Servicio': r.servicio,
        'Tipo de Hoja': r.tipo_hoja,
        'Fecha': r.fecha, # Fecha en string para el export
        'Fecha_dt': datetime.strptime(r.fecha, '%d-%m-%y') # Auxiliar para filtrar por rango
    } for r in registros_filtrados_db])

    fecha_inicio_dt = None
    if filtro_fecha_inicio_str:
        try:
            fecha_inicio_dt = datetime.strptime(filtro_fecha_inicio_str, '%Y-%m-%d')
        except ValueError:
            pass
    
    fecha_fin_dt = None
    if filtro_fecha_fin_str:
        try:
            fecha_fin_dt = datetime.strptime(filtro_fecha_fin_str, '%Y-%m-%d')
        except ValueError:
            pass

    if fecha_inicio_dt:
        df_export = df_export[df_export['Fecha_dt'] >= fecha_inicio_dt]
    if fecha_fin_dt:
        df_export = df_export[df_export['Fecha_dt'] < fecha_fin_dt + timedelta(days=1)]

    # Eliminar la columna auxiliar 'Fecha_dt' antes de exportar
    df_export = df_export.drop(columns=['Fecha_dt'])

    output = BytesIO()
    df_export.to_excel(output, index=False, engine='openpyxl')
    output.seek(0)

    filename = f"registros_impresiones_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return send_file(output, as_attachment=True, download_name=filename, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

# --- RUTA PARA EDITAR CANTIDAD DE UN REGISTRO ---
@app.route('/editar/<int:registro_id>', methods=['POST'])
def editar_registro(registro_id):
    registro = RegistroImpresion.query.get_or_404(registro_id)
    nueva_cantidad = request.form.get('cantidad', type=int)
    if nueva_cantidad is None or nueva_cantidad < 1:
        flash('La cantidad debe ser un número mayor a 0.', 'error')
        return redirect(url_for('index'))
    try:
        registro.cantidad = nueva_cantidad
        db.session.commit()
        flash(f'Registro ID {registro_id} actualizado correctamente.', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'Error al editar el registro: {e}', 'error')
    return redirect(url_for('index'))

# --- NUEVA RUTA PARA ELIMINAR REGISTROS ---
@app.route('/eliminar/<int:registro_id>', methods=['POST'])
def eliminar_registro(registro_id):
    registro_a_eliminar = RegistroImpresion.query.get_or_404(registro_id)
    try:
        db.session.delete(registro_a_eliminar)
        db.session.commit()
        flash(f'Registro ID {registro_id} eliminado exitosamente.', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'Error al eliminar el registro ID {registro_id}: {e}', 'error')
    
    return redirect(url_for('index'))

def editar_registro(registro_id):
    registro_a_editar = RegistroImpresion.query.get_or_404(registro_id)
    try:
        db.session.update(registro_a_editar)
        db.session.commit()
        flash(f'Registro ID {registro_id} editado exitosamente.', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'Error al editar el registro ID {registro_id}: {e}', 'error')
    
    return redirect(url_for('index'))


# --- RUTAS DE ADMINISTRACIÓN DE USUARIOS ---

@app.route('/admin/login', methods=['GET', 'POST'])
def admin_login():
    if session.get('admin_logueado'):
        return redirect(url_for('admin_usuarios'))
    if request.method == 'POST':
        contrasena = request.form.get('contrasena', '')
        if contrasena == ADMIN_PASSWORD:
            session['admin_logueado'] = True
            flash('Sesión iniciada correctamente.', 'success')
            return redirect(url_for('admin_usuarios'))
        else:
            flash('Contraseña incorrecta. Intenta nuevamente.', 'error')
    return render_template('admin_login.html')

@app.route('/admin/logout')
def admin_logout():
    session.pop('admin_logueado', None)
    flash('Sesión cerrada.', 'success')
    return redirect(url_for('index'))

@app.route('/admin/usuarios')
@login_requerido
def admin_usuarios():
    usuarios = Usuario.query.order_by(Usuario.nombre).all()
    editar_id = request.args.get('editar', type=int)
    # Calcular total de impresiones por usuario
    totales_raw = db.session.query(
        RegistroImpresion.usuario,
        func.sum(RegistroImpresion.cantidad)
    ).group_by(RegistroImpresion.usuario).all()
    totales = {nombre: total for nombre, total in totales_raw}
    return render_template('admin_usuarios.html', usuarios=usuarios, editar_id=editar_id, totales=totales)

@app.route('/admin/usuarios/agregar', methods=['POST'])
@login_requerido
def agregar_usuario():
    nombre = request.form.get('nombre', '').strip()
    if not nombre:
        flash('El nombre no puede estar vacío.', 'error')
        return redirect(url_for('admin_usuarios'))
    if Usuario.query.filter_by(nombre=nombre).first():
        flash(f'El usuario "{nombre}" ya existe.', 'error')
        return redirect(url_for('admin_usuarios'))
    try:
        db.session.add(Usuario(nombre=nombre))
        db.session.commit()
        flash(f'Usuario "{nombre}" agregado correctamente.', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'Error al agregar usuario: {e}', 'error')
    return redirect(url_for('admin_usuarios'))

@app.route('/admin/usuarios/editar/<int:usuario_id>', methods=['POST'])
@login_requerido
def editar_usuario(usuario_id):
    usuario = Usuario.query.get_or_404(usuario_id)
    nuevo_nombre = request.form.get('nombre', '').strip()
    if not nuevo_nombre:
        flash('El nombre no puede estar vacío.', 'error')
        return redirect(url_for('admin_usuarios'))
    if Usuario.query.filter(Usuario.nombre == nuevo_nombre, Usuario.id != usuario_id).first():
        flash(f'El usuario "{nuevo_nombre}" ya existe.', 'error')
        return redirect(url_for('admin_usuarios'))
    try:
        usuario.nombre = nuevo_nombre
        db.session.commit()
        flash(f'Usuario actualizado correctamente a "{nuevo_nombre}".', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'Error al editar usuario: {e}', 'error')
    return redirect(url_for('admin_usuarios'))

@app.route('/admin/usuarios/eliminar/<int:usuario_id>', methods=['POST'])
@login_requerido
def eliminar_usuario(usuario_id):
    usuario = Usuario.query.get_or_404(usuario_id)
    try:
        db.session.delete(usuario)
        db.session.commit()
        flash(f'Usuario "{usuario.nombre}" eliminado.', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'Error al eliminar usuario: {e}', 'error')
    return redirect(url_for('admin_usuarios'))


if __name__ == '__main__':
    # Asegúrate de que la carpeta 'data' existe
    if not os.path.exists(os.path.join(BASE_DIR, 'data')):
        os.makedirs(os.path.join(BASE_DIR, 'data'))

    with app.app_context():
        db.create_all() # Crea las tablas definidas en el modelo si no existen
        # migrar_excel_a_db()       # Descomentar solo si necesitas re-migrar datos de impresiones
        # migrar_usuarios_a_db()    # Descomentar solo si necesitas re-migrar usuarios desde Excel

    app.run(host='0.0.0.0', port=45, debug=True)