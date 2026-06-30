# Importar librerías de Flask y OpenPyXL
import os
import io
import openpyxl
from flask import Flask, render_template, request, flash, redirect, url_for, jsonify, send_file
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

app = Flask(__name__)

# Clave para las sesiones y mensajes flash
app.secret_key = 'super_secret_key_for_flashing_messages'

# Documento de Excel (Base de Datos)
EXCEL_FILE = 'contactos.xlsx'

def inicializar_excel():
    """Crea el archivo Excel con sus encabezados si no existe."""
    if not os.path.exists(EXCEL_FILE):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Contactos"
        headers = ["Nombre", "Apellido", "Teléfono", "Correo", "Dirección", "Categoría", "Favorito"]
        ws.append(headers)
        wb.save(EXCEL_FILE)

def obtener_contactos():
    """Lee el archivo Excel y devuelve una lista de diccionarios con un ID dinámico (número de fila)."""
    inicializar_excel()
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active
    
    lista_contactos = []
    # Recorremos desde la fila 2 para ignorar los encabezados
    for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not row[0] and not row[2]:  # Saltar filas completamente vacías
            continue
            
        lista_contactos.append({
            "id": row_idx,  # Usamos el número de fila física como ID único
            "nombre": row[0] if row[0] else "",
            "apellido": row[1] if row[1] else "",
            "telefono": row[2] if row[2] else "",
            "correo": row[3] if row[3] else "",
            "ubicacion": row[4] if row[4] else "",     
            "ocupacion": row[5] if row[5] else "Otro",  
            "descripcion": "",                           
            "favorito": True if str(row[6]).strip().lower() in ["sí", "si", "true"] else False
        })
    wb.close()
    return lista_contactos

# Inicializamos el archivo de inmediato al arrancar el servidor
inicializar_excel()

# Login: maneja el formulario y valida credenciales
@app.route('/', methods=['GET', 'POST'])
@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')

        if username == 'admin' and password == '1234':
            flash('¡Inicio de sesión exitoso!', 'success')
            return redirect(url_for('dashboard'))
        else:
            flash('Nombre de usuario o contraseña incorrectos.', 'danger')

    return render_template('login.html')

# Dashboard: muestra todos los contactos
@app.route('/dashboard')
def dashboard():
    contactos_actuales = obtener_contactos()
    return render_template('dashboard.html', contactos=contactos_actuales, vista_actual='todos')

# Favoritos: lista los contactos marcados como favoritos en el Excel
@app.route('/favoritos')
def favoritos():
    contactos_actuales = obtener_contactos()
    contactos_favoritos = [c for c in contactos_actuales if c['favorito'] == True]
    return render_template('dashboard.html', contactos=contactos_favoritos, vista_actual='favoritos')

# Toggle favorito: alterna el estado de la estrella en el archivo Excel
@app.route('/toggle-favorito/<int:contacto_id>')
def toggle_favorito(contacto_id):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active
    
    # La columna 7 es la de "Favorito" (G)
    celda_favorito = ws.cell(row=contacto_id, column=7)
    estado_actual = str(celda_favorito.value).strip().lower()
    
    if estado_actual in ["sí", "si", "true"]:
        celda_favorito.value = "No"
    else:
        celda_favorito.value = "Sí"
        
    wb.save(EXCEL_FILE)
    wb.close()
            
    origen = request.args.get('vista', 'todos')
    if origen == 'favoritos':
        return redirect(url_for('favoritos'))
    
    return redirect(url_for('dashboard'))

# Logout: cierra sesión y regresa al login
@app.route('/logout')
def logout():
    flash('Sesión cerrada correctamente.', 'success')
    return redirect(url_for('login'))

# Agregar contacto: guarda nuevo contacto en el Excel real
@app.route('/agregar', methods=['GET', 'POST'])
def agregar_contacto():
    if request.method == 'POST':
        nombre = request.form.get('nombre')
        apellido = request.form.get('apellido')
        telefono = request.form.get('telefono')
        correo = request.form.get('correo')
        direccion = request.form.get('ubicacion') 
        categoria = request.form.get('ocupacion')

        # Validar campos obligatorios vacíos
        if not nombre or not telefono or not correo:
            flash('Los campos Nombre, Teléfono y Correo son obligatorios.', 'danger')
            return redirect(url_for('agregar_contacto'))
            
        # Validar que el teléfono contenga exactamente 8 dígitos
        telefono_limpio = telefono.replace('-', '').replace(' ', '')
        if len(telefono_limpio) != 8:
            flash('El número de teléfono debe tener exactamente 8 dígitos.', 'danger')
            return redirect(url_for('agregar_contacto'))
            
        # Validar estructura básica del correo electrónico
        if '@' not in correo or '.' not in correo:
            flash('Por favor ingrese un correo electrónico válido.', 'danger')
            return redirect(url_for('agregar_contacto'))

        # Guardamos en el archivo Excel de forma física
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb.active
        
        nueva_fila = [nombre, apellido, telefono, correo, direccion, categoria, "No"]
        ws.append(nueva_fila)
        
        wb.save(EXCEL_FILE)
        wb.close()
        
        flash('exito', 'contacto_agregado')
        return redirect(url_for('agregar_contacto'))

    return render_template('agregar_contacto.html')

# Detalle de contacto: muestra la información basándose en la fila del Excel
@app.route('/detalle/<int:contacto_id>')
def detalle_contacto(contacto_id):
    contactos_actuales = obtener_contactos()
    contacto = next((c for c in contactos_actuales if c['id'] == contacto_id), None)
    
    if contacto is None:
        flash('Contacto no encontrado.', 'danger')
        return redirect(url_for('dashboard'))
        
    return render_template('detalle.html', contacto=contacto)

# Solicitar eliminación: levanta el modal de confirmación pasándole el ID
@app.route('/solicitar-eliminar/<int:contacto_id>')
def solicitar_eliminar(contacto_id):
    flash(str(contacto_id), 'pregunta_eliminar')
    return redirect(url_for('detalle_contacto', contacto_id=contacto_id))

# Eliminar confirmado: borra la fila física del Excel real
@app.route('/eliminar-confirmado/<int:contacto_id>')
def eliminar_confirmado(contacto_id):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active

    ws.delete_rows(contacto_id, amount=1)
    
    wb.save(EXCEL_FILE)
    wb.close()
    
    flash('eliminado_ok', 'exito_eliminar')
    return redirect(url_for('dashboard'))

# Editar contacto: modifica los datos de la fila del contacto en el Excel
@app.route('/editar/<int:contacto_id>', methods=['GET', 'POST'])
def editar_contacto(contacto_id):
    contactos_actuales = obtener_contactos()
    contacto = next((c for c in contactos_actuales if c['id'] == contacto_id), None)
    
    if contacto is None:
        flash('Contacto no encontrado.', 'danger')
        return redirect(url_for('dashboard'))

    if request.method == 'POST':
        nombre = request.form.get('nombre')
        apellido = request.form.get('apellido')
        telefono = request.form.get('telefono')
        correo = request.form.get('correo')
        direccion = request.form.get('ubicacion')
        categoria = request.form.get('ocupacion') 

        if not nombre or not telefono or not correo:
            flash('Los campos Nombre, Teléfono y Correo son obligatorios.', 'danger')
            return redirect(url_for('editar_contacto', contacto_id=contacto_id))
            
        telefono_limpio = telefono.replace('-', '').replace(' ', '')
        if len(telefono_limpio) != 8:
            flash('El número de teléfono debe tener exactamente 8 dígitos.', 'danger')
            return redirect(url_for('editar_contacto', contacto_id=contacto_id))
            
        if '@' not in correo or '.' not in correo:
            flash('Por favor ingrese un correo electrónico válido.', 'danger')
            return redirect(url_for('editar_contacto', contacto_id=contacto_id))

        # Modificamos la fila en tiempo real
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb.active
        
        ws.cell(row=contacto_id, column=1, value=nombre)
        ws.cell(row=contacto_id, column=2, value=apellido)
        ws.cell(row=contacto_id, column=3, value=telefono)
        ws.cell(row=contacto_id, column=4, value=correo)
        ws.cell(row=contacto_id, column=5, value=direccion)
        ws.cell(row=contacto_id, column=6, value=categoria)
        
        wb.save(EXCEL_FILE)
        wb.close()
        
        flash('exito_modal', 'perfil_editado')
        return redirect(url_for('editar_contacto', contacto_id=contacto_id))

    return render_template('editar.html', contacto=contacto)

# Solicitar reporte: activa el modal para confirmar la descarga
@app.route('/solicitar-reporte')
def solicitar_reporte():
    flash('mostrar_pregunta_excel', 'pregunta_reporte')
    return redirect(url_for('dashboard'))

# Exportar a Excel: Genera el archivo descargable leyendo los datos del Excel persistente
@app.route('/exportar-excel-ejecutar')
def exportar_excel_ejecutar():
    contactos_actuales = obtener_contactos() # CORREGIDO: Busca los datos actualizados de la base de datos real
    
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Contactos Diamond"
    ws.views.sheetView[0].showGridLines = True

    GOLD_HEADER_FILL = PatternFill(start_color="1A160D", end_color="1A160D", fill_type="solid")
    ZEBRA_FILL = PatternFill(start_color="FAF8F5", end_color="FAF8F5", fill_type="solid")
    WHITE_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    FONT_TITLE = Font(name="Arial", size=15, bold=True, color="BCA136")
    FONT_HEADER = Font(name="Arial", size=11, bold=True, color="E5CC7D")
    FONT_BODY = Font(name="Arial", size=10, color="000000")
    FONT_FAV = Font(name="Arial", size=10, bold=True, color="836B28")

    ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
    ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
    BORDER_GRAY = Border(
        left=Side(style='thin', color='D3D3D3'), right=Side(style='thin', color='D3D3D3'),
        top=Side(style='thin', color='D3D3D3'), bottom=Side(style='thin', color='D3D3D3')
    )

    ws['A1'] = "AGENDA DIAMOND - REPORTE DE CONTACTOS"
    ws['A1'].font = FONT_TITLE
    ws.row_dimensions[1].height = 35
    ws['A1'].alignment = ALIGN_LEFT

    headers = ["ID", "Nombre Completo", "Teléfono", "Correo Electrónico", "Ubicación", "Ocupación", "Favorito", "Descripción"]
    ws.row_dimensions[3].height = 26
    
    for col_idx, text in enumerate(headers, 1):
        cell = ws.cell(row=3, column=col_idx, value=text)
        cell.font = FONT_HEADER
        cell.fill = GOLD_HEADER_FILL
        cell.alignment = ALIGN_CENTER if text in ["ID", "Teléfono", "Ubicación", "Favorito"] else ALIGN_LEFT
        cell.border = BORDER_GRAY

    start_row = 4
    for idx, contacto in enumerate(contactos_actuales):
        current_row = start_row + idx
        ws.row_dimensions[current_row].height = 22
        
        valores = [
            contacto.get('id', idx+1),
            f"{contacto.get('nombre', '')} {contacto.get('apellido', '')}".strip(),
            contacto.get('telefono', ''),
            contacto.get('correo', ''),
            contacto.get('ubicacion', ''),
            contacto.get('ocupacion', ''),
            "Sí" if contacto.get('favorito') else "No",
            contacto.get('descripcion', '')
        ]
        
        fill_actual = ZEBRA_FILL if idx % 2 == 1 else WHITE_FILL
        
        for col_idx, val in enumerate(valores, 1):
            cell = ws.cell(row=current_row, column=col_idx, value=val)
            cell.font = FONT_BODY
            cell.fill = fill_actual
            cell.border = BORDER_GRAY
            
            if col_idx in [1, 3, 5, 7]:
                cell.alignment = ALIGN_CENTER
                if col_idx == 7 and val == "Sí":
                    cell.font = FONT_FAV
            else:
                cell.alignment = ALIGN_LEFT

    # Ajuste automático de ancho básico para las columnas
    for col in ws.columns:
        max_len = 0
        for cell in col:
            if cell.row == 1: continue
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

    file_stream = io.BytesIO()
    wb.save(file_stream)
    file_stream.seek(0)
    
    flash('mostrar_exito_excel', 'exito_reporte')
    return send_file(
        file_stream,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name='Reporte_Contactos_Diamond.xlsx'
    )

# API de búsqueda interactiva
@app.route('/api/buscar')
def api_buscar():
    query = request.args.get('q', '').lower()
    contactos_actuales = obtener_contactos()
    
    if not query:
        return jsonify(contactos_actuales)
        
    resultados = [
        c for c in contactos_actuales 
        if query in c['nombre'].lower() or query in c['apellido'].lower()
    ]
    return jsonify(resultados)

@app.route('/buscar-vista')
def buscar_vista():
    return render_template('buscar.html')

# Ordenar contactos alfabéticamente
@app.route('/dashboard/ordenar')
def dashboard_ordenar():
    contactos_actuales = obtener_contactos()
    contactos_ordenados = sorted(contactos_actuales, key=lambda x: x['nombre'].lower())
    return render_template('dashboard.html', contactos=contactos_ordenados, vista_actual='todos')

if __name__ == '__main__':
    app.run(debug=True)