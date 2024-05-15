from io import BytesIO
import tempfile
import os
from docx.shared import Inches
from docx import Document
from flask import Flask, flash, render_template, request, redirect, url_for, session, jsonify, send_file
from flask_sqlalchemy import SQLAlchemy
from openpyxl import Workbook
from flask import request
import pandas as pd
from datetime import datetime
from flask_socketio import SocketIO, emit
import threading
import time

app = Flask(__name__)
app.secret_key = 'tu_clave_secreta'
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///User.db'  
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

db = SQLAlchemy(app)
socketio = SocketIO(app)
mensajes = []

class Usuario(db.Model):
    __tablename__ = 'usuario' 
    usuario = db.Column(db.String(50), primary_key=True) 
    contrasena = db.Column(db.String(100), nullable=False)
    perfil = db.Column(db.String(50), nullable=False)

class PacientesAdultos(db.Model):
    __tablename__ = 'PacientesAdultos'
    historia_clinica = db.Column(db.TEXT, primary_key=True)
    fecha = db.Column(db.String(50), nullable=False)
    edad = db.Column(db.INTEGER, nullable=False)
    genero = db.Column(db.String(50), nullable=False)
    nombre = db.Column(db.String(50), nullable=False)
    apellido = db.Column(db.String(50), nullable=False)
    fecha_nacimiento = db.Column(db.String(50), nullable=False)
    dni = db.Column(db.INTEGER, nullable=False)
    telefono = db.Column(db.INTEGER, nullable=False)

class PacientesNiños(db.Model):
    __tablename__ = 'PacientesNiños'
    historia_clinica = db.Column(db.String(100), primary_key=True, nullable=False)
    medico = db.Column(db.String(100), nullable=False)
    especialidad = db.Column(db.String(100), nullable=False)
    fecha_atencion = db.Column(db.String(100), nullable=False)
    hora_atencion = db.Column(db.String(100), nullable=False)
    paciente = db.Column(db.String(100), nullable=False)
    dni = db.Column(db.Integer, nullable=False)
    genero = db.Column(db.String(50), nullable=False)
    edad = db.Column(db.Integer, nullable=False)
    fecha_nacimiento = db.Column(db.String(100), nullable=False)
    grupo_sanguineo = db.Column(db.String(100), nullable=False)
    rh = db.Column(db.String(100), nullable=False)
    direccion = db.Column(db.String(100), nullable=False)
    ocupacion = db.Column(db.String(100), nullable=False)
    nombre_padre = db.Column(db.String(100), nullable=True)
    dni_padre = db.Column(db.Integer, nullable=True)
    telefono_padre = db.Column(db.Integer, nullable=True)
    nombre_madre = db.Column(db.String(100), nullable=True)
    dni_madre = db.Column(db.Integer, nullable=True)
    telefono_madre = db.Column(db.Integer, nullable=True)
    datos_apoderado = db.Column(db.String(100), nullable=True)
    dni_apoderado = db.Column(db.Integer, nullable=True)
    telefono_apoderado = db.Column(db.Integer, nullable=True)
    vinculo = db.Column(db.String(100), nullable=True)
    esquema_vacunas = db.Column(db.String(100), nullable=False)
    otros_vacunas = db.Column(db.String(100), nullable=False)
    antecedentes_personales = db.Column(db.String(100), nullable=False)
    antecedentes_familiares = db.Column(db.String(100), nullable=False)
    ram_alergias = db.Column(db.String(100), nullable=False)
    motivo_consulta = db.Column(db.String(100), nullable=False)
    forma_inicio = db.Column(db.String(100), nullable=False)
    tiempo_enfermedad = db.Column(db.String(100), nullable=False)
    signos_sintomas = db.Column(db.String(100), nullable=False)
    frecuencia_cardiaca = db.Column(db.String(100), nullable=False)
    frecuencia_respiratoria = db.Column(db.String(100), nullable=False)
    presion_arterial = db.Column(db.String(100), nullable=False)
    temperatura = db.Column(db.String(100), nullable=False)
    peso = db.Column(db.String(100), nullable=False)
    talla = db.Column(db.String(100), nullable=False)
    
class DiagnosticoMedico(db.Model):
    __tablename__ = 'diagnosticomedico'
    ficha = db.Column(db.String(100), primary_key=True)
    historia = db.Column(db.String(100))
    medico = db.Column(db.String(100))
    paciente = db.Column(db.String(100))
    edad = db.Column(db.Integer)
    genero = db.Column(db.String(50))
    direccion = db.Column(db.String(200))
    distrito = db.Column(db.String(100))
    responsable = db.Column(db.String(100))
    modo_ingreso = db.Column(db.String(100))
    dni = db.Column(db.String(20))
    tipo_seg = db.Column(db.String(50))
    telefono = db.Column(db.String(20))
    fecha = db.Column(db.String(20))
    hora = db.Column(db.String(20))
    especialidad = db.Column(db.String(100))
    prioridad_dano = db.Column(db.String(100))
    tipo_accidente = db.Column(db.String(100))
    tiempo_enfermedad = db.Column(db.String(100))
    motivo_consulta = db.Column(db.String(200))
    antecedentes_personales = db.Column(db.String(200))
    examen_clinico = db.Column(db.String(200))
    presion_arterial = db.Column(db.String(100))
    frecuencia_cardiaca = db.Column(db.String(50))
    frecuencia_respiratoria = db.Column(db.String(50))
    temperatura = db.Column(db.String(100))
    so = db.Column(db.String(50))
    peso = db.Column(db.String(50),)
    talla = db.Column(db.String(50),)
    examen_preferencial = db.Column(db.String(200))
    diagnostico = db.Column(db.String(200))
    cod_cie_10 = db.Column(db.String(50))
    plan_tratamiento = db.Column(db.String(200))
    hidratacion = db.Column(db.String(50))
    examenes_auxiliares = db.Column(db.String(200))
    tratamiento = db.Column(db.String(200))
    procedimientos = db.Column(db.String(200))
    indicaciones = db.Column(db.String(200))
    observaciones = db.Column(db.String(200))
    destino = db.Column(db.String(200))
    firma_medico = db.Column(db.String(255), nullable=False)

class Mensaje(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    sender = db.Column(db.String(100))
    message = db.Column(db.String(500))
    timestamp = db.Column(db.DateTime, default=datetime.utcnow)
    
@app.route('/', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        usuario = request.form['usuario']
        contrasena = request.form['contrasena']
        perfil = request.form['perfil']
        user = Usuario.query.filter_by(usuario=usuario, perfil=perfil).first()
        if user and user.contrasena == contrasena:
            session['nombre_usuario'] = user.usuario
            if perfil == 'Medico':
                return redirect(url_for('pagina_medico'))
            elif perfil == 'Administracion':
                return redirect(url_for('administracion'))
        else:
            return redirect(url_for('login'))
    return render_template('login.html', nombre_usuario=session.get('nombre_usuario'))
@app.route('/crear_cuenta', methods=['POST'])
def crear_cuenta():
    nuevo_usuario = request.form['nuevo_usuario']
    nueva_contrasena = request.form['nueva_contrasena'] 
    nuevo_perfil = request.form['nuevo_perfil']
    nuevo_usuario = Usuario(usuario=nuevo_usuario, contrasena=nueva_contrasena, perfil=nuevo_perfil)
    with app.app_context(): 
        db.session.add(nuevo_usuario)
        db.session.commit()
    return redirect(url_for('login'))
@app.route('/cerrar_sesion')
def cerrar_sesion():
    session.clear()
    return redirect(url_for('login')) 
def eliminar_mensajes_antiguos():
    while True:
        time.sleep(43200)  
        print("Mensajes antiguos eliminados")
thread = threading.Thread(target=eliminar_mensajes_antiguos)
thread.daemon = True
thread.start()
@socketio.on('enviar_mensaje')
def handle_message(data):
    nuevo_mensaje = Mensaje(sender=data['sender'], message=data['message'])
    db.session.add(nuevo_mensaje)
    db.session.commit()
    emit('mensaje_recibido', data, broadcast=True)
@app.route('/administracion', methods=['GET', 'POST'])
def administracion():
    pacientes = PacientesAdultos.query.all()
    pacientes_sorted = sorted(pacientes, key=lambda x: datetime.strptime(x.fecha, '%d-%m-%Y'), reverse=True)
    if request.method == 'POST':
        if 'submit_button' in request.form:
            action = request.form['submit_button']
            if action == 'Guardar':
                guardar_paciente(request.form)
    mensajes = Mensaje.query.all()
    return render_template('Administracion.html', nombre_usuario=session.get('nombre_usuario'), pacientes=pacientes_sorted, mensajes=mensajes)
@app.route('/obtener_paciente', methods=['POST'])
def obtener_paciente():
    try:
        historia_clinica = request.form['historia_clinica']
        paciente = PacientesAdultos.query.filter_by(historia_clinica=historia_clinica).first()
        if paciente:
            return jsonify({'success': True, 'paciente': {
                'historia_clinica': paciente.historia_clinica,
                'fecha': paciente.fecha,
                'edad': paciente.edad,
                'genero': paciente.genero,
                'nombre': paciente.nombre,
                'apellido': paciente.apellido,
                'fecha_nacimiento': paciente.fecha_nacimiento,
                'dni': paciente.dni,
                'telefono': paciente.telefono
            }})
        else:
            return jsonify({'success': False, 'message': 'El paciente no se encontró en la base de datos.'})
    except Exception as e:
        return jsonify({'success': False, 'message': 'Error al obtener el paciente: ' + str(e)})
@app.route('/guardar_paciente', methods=['POST'])
def guardar_paciente(form_data):
    try:
        historia_clinica = form_data['historia_clinica']
        fecha = form_data['fecha']
        paciente_existente = PacientesAdultos.query.filter_by(historia_clinica=historia_clinica, fecha=fecha).first()
        if paciente_existente:
            paciente_existente.edad = form_data['edad']
            paciente_existente.genero = form_data['genero']
            paciente_existente.nombre = form_data['nombre']
            paciente_existente.apellido = form_data['apellido']
            paciente_existente.fecha_nacimiento = form_data['fecha_nacimiento']
            paciente_existente.dni = form_data['dni']
            paciente_existente.telefono = form_data['telefono']
            db.session.commit()
        else:
            paciente_nuevo = PacientesAdultos(
                historia_clinica=form_data['historia_clinica'],
                fecha=form_data['fecha'],
                edad=int(form_data['edad']),
                genero=form_data['genero'],
                nombre=form_data['nombre'],
                apellido=form_data['apellido'],
                fecha_nacimiento=form_data['fecha_nacimiento'],
                dni=int(form_data['dni']),
                telefono=int(form_data['telefono'])
            )
            db.session.add(paciente_nuevo)
            db.session.commit()
        return redirect(url_for('administracion'))
    except Exception as e:
        flash("Error al guardar el paciente: " + str(e))
        print("Error al guardar el paciente:", e)
        return redirect(url_for('administracion'))
@app.route('/eliminar_paciente', methods=['POST'])
def eliminar_paciente():
    try:
        historia_clinica = request.form['historia_clinica']
        paciente = PacientesAdultos.query.filter_by(historia_clinica=historia_clinica).first()
        if paciente:
            db.session.delete(paciente)
            db.session.commit()
            return jsonify({'success': True})
        else:
            return jsonify({'success': False, 'message': 'El paciente no se encontró en la base de datos.'})
    except Exception as e:
        return jsonify({'success': False, 'message': 'Error al eliminar el paciente: ' + str(e)})
@app.route('/exportar_excel', methods=['POST'])
def exportar_excel():
    pacientes = PacientesAdultos.query.all()
    wb = Workbook()
    ws = wb.active
    ws.append(["Historia Clínica", "Fecha", "Edad", "Género", "Nombre", "Apellido", "Fecha de Nacimiento", "DNI", "Teléfono"])
    for paciente in pacientes:
        ws.append([paciente.historia_clinica, paciente.fecha, paciente.edad, paciente.genero, paciente.nombre, paciente.apellido, paciente.fecha_nacimiento, paciente.dni, paciente.telefono])
    excel_file_path = "database_export.xlsx"
    wb.save(excel_file_path)
    return send_file(excel_file_path, as_attachment=True)
@app.route('/importar_excel', methods=['POST'])
def importar_excel():
    try:
        archivo = request.files['archivo']
        df = pd.read_excel(archivo)
        for index, fila in df.iterrows():
            nuevo_paciente = PacientesAdultos(
                historia_clinica=fila['Historia Clínica'],
                fecha=fila['Fecha'],
                edad=fila['Edad'],
                genero=fila['Género'],
                nombre=fila['Nombre'],
                apellido=fila['Apellido'],
                fecha_nacimiento=fila['Fecha de Nacimiento'],
                dni=fila['DNI'],
                telefono=fila['Teléfono']
            )
            db.session.add(nuevo_paciente)
        db.session.commit()
        return redirect(url_for('administracion'))
    except Exception as e:
        flash("Error al importar datos desde el archivo Excel: " + str(e))
        print("Error al importar datos desde el archivo Excel:", e)
        return redirect(url_for('administracion'))
@app.route('/administracion2', methods=['GET', 'POST'])
def administracion_ninos():
    pacientes = PacientesNiños.query.all()
    pacientes_sorted = sorted(pacientes, key=lambda x: datetime.strptime(x.fecha_atencion if x.fecha_atencion else '01-01-1900', '%d-%m-%Y'), reverse=True)
    if request.method == 'POST':
        guardar_pacienteN(request.form)
        return redirect(url_for('administracion_ninos'))
    mensajes = Mensaje.query.all()  
    return render_template('Administracion2.html', nombre_usuario=session.get('nombre_usuario'), pacientes=pacientes_sorted, mensajes=mensajes)
def guardar_pacienteN(form_data):
    try:
        vacunas_seleccionadas = []
        for key in form_data:
            if key.startswith('esquema_vacunas_'):
                vacunas_seleccionadas.append(form_data[key])
        esquema_vacunas = ",".join(vacunas_seleccionadas)
        paciente_existente = PacientesNiños.query.filter_by(
            historia_clinica=form_data.get('historia_clinica', ''),
            fecha_atencion=form_data.get('fecha_atencion', ''),
            hora_atencion=form_data.get('hora_atencion', ''),
            paciente=form_data.get('paciente', ''),
            dni=form_data.get('dni', '')
        ).first()
        if paciente_existente:
            paciente_existente.medico = form_data.get('medico', 'N/A')
            paciente_existente.especialidad = form_data.get('especialidad', 'N/A')
            paciente_existente.genero = form_data.get('genero', 'N/A')
            paciente_existente.edad = form_data.get('edad', 'N/A')
            paciente_existente.fecha_nacimiento = form_data.get('fecha_nacimiento', 'N/A')
            paciente_existente.grupo_sanguineo = form_data.get('grupo_sanguineo', 'N/A')
            paciente_existente.rh = form_data.get('rh', 'N/A')
            paciente_existente.direccion = form_data.get('direccion', 'N/A')
            paciente_existente.ocupacion = form_data.get('ocupacion', 'N/A')
            paciente_existente.nombre_padre = form_data.get('nombre_padre', 'N/A')
            paciente_existente.dni_padre = form_data.get('dni_padre', 'N/A')
            paciente_existente.telefono_padre = form_data.get('telefono_padre', 'N/A')
            paciente_existente.nombre_madre = form_data.get('nombre_madre', 'N/A')
            paciente_existente.dni_madre = form_data.get('dni_madre', 'N/A')
            paciente_existente.telefono_madre = form_data.get('telefono_madre', 'N/A')
            paciente_existente.datos_apoderado = form_data.get('datos_apoderado', 'N/A')
            paciente_existente.dni_apoderado = form_data.get('dni_apoderado', 'N/A')
            paciente_existente.telefono_apoderado = form_data.get('telefono_apoderado', 'N/A')
            paciente_existente.vinculo = form_data.get('vinculo', 'N/A')
            paciente_existente.esquema_vacunas = esquema_vacunas
            paciente_existente.otros_vacunas = form_data.get('otros_vacunas', 'N/A')
            paciente_existente.antecedentes_personales = form_data.get('antecedentes_personales', 'N/A')
            paciente_existente.antecedentes_familiares = form_data.get('antecedentes_familiares', 'N/A')
            paciente_existente.ram_alergias = form_data.get('ram_alergias', 'N/A')
            paciente_existente.motivo_consulta = form_data.get('motivo_consulta', 'N/A')
            paciente_existente.forma_inicio = form_data.get('forma_inicio', 'N/A')
            paciente_existente.tiempo_enfermedad = form_data.get('tiempo_enfermedad', 'N/A')
            paciente_existente.signos_sintomas = form_data.get('signos_sintomas', 'N/A')
            paciente_existente.frecuencia_cardiaca = form_data.get('frecuencia_cardiaca', 'N/A')
            paciente_existente.frecuencia_respiratoria = form_data.get('frecuencia_respiratoria', 'N/A')
            paciente_existente.presion_arterial = form_data.get('presion_arterial', 'N/A')
            paciente_existente.temperatura = form_data.get('temperatura', 'N/A')
            paciente_existente.peso = form_data.get('peso', 'N/A')
            paciente_existente.talla = form_data.get('talla', 'N/A')
            db.session.commit()
        else:
            paciente = PacientesNiños(
                historia_clinica=form_data.get('historia_clinica', ''),
                medico=form_data.get('medico', 'N/A'),
                especialidad=form_data.get('especialidad', 'N/A'),
                fecha_atencion=form_data.get('fecha_atencion', ''),
                hora_atencion=form_data.get('hora_atencion', ''),
                paciente=form_data.get('paciente', 'N/A'),
                dni=form_data.get('dni', 'N/A'),
                genero=form_data.get('genero', 'N/A'),
                edad=form_data.get('edad', 'N/A'),
                fecha_nacimiento=form_data.get('fecha_nacimiento', 'N/A'),
                grupo_sanguineo=form_data.get('grupo_sanguineo', 'N/A'),
                rh=form_data.get('rh', 'N/A'),
                direccion=form_data.get('direccion', 'N/A'),
                ocupacion=form_data.get('ocupacion', 'N/A'),
                nombre_padre=form_data.get('nombre_padre', 'N/A'),
                dni_padre=form_data.get('dni_padre', 'N/A'),
                telefono_padre=form_data.get('telefono_padre', 'N/A'),
                nombre_madre=form_data.get('nombre_madre', 'N/A'),
                dni_madre=form_data.get('dni_madre', 'N/A'),
                telefono_madre=form_data.get('telefono_madre', 'N/A'),
                datos_apoderado=form_data.get('datos_apoderado', 'N/A'),
                dni_apoderado=form_data.get('dni_apoderado', 'N/A'),
                telefono_apoderado=form_data.get('telefono_apoderado', 'N/A'),
                vinculo=form_data.get('vinculo', 'N/A'),
                esquema_vacunas=esquema_vacunas,
                otros_vacunas=form_data.get('otros_vacunas', 'N/A'),
                antecedentes_personales=form_data.get('antecedentes_personales', 'N/A'),
                antecedentes_familiares=form_data.get('antecedentes_familiares', 'N/A'),
                ram_alergias=form_data.get('ram_alergias', 'N/A'),
                motivo_consulta=form_data.get('motivo_consulta', 'N/A'),
                forma_inicio=form_data.get('forma_inicio', 'N/A'),
                tiempo_enfermedad=form_data.get('tiempo_enfermedad', 'N/A'),
                signos_sintomas=form_data.get('signos_sintomas', 'N/A'),
                frecuencia_cardiaca=form_data.get('frecuencia_cardiaca', 'N/A'),
                frecuencia_respiratoria=form_data.get('frecuencia_respiratoria', 'N/A'),
                presion_arterial=form_data.get('presion_arterial', 'N/A'),
                temperatura=form_data.get('temperatura', 'N/A'),
                peso=form_data.get('peso', 'N/A'),
                talla=form_data.get('talla', 'N/A')
            )
            db.session.add(paciente)
            db.session.commit()
    except Exception as e:
        flash("Error al guardar el paciente: " + str(e), 'error')
    return redirect(url_for('administracion_ninos'))
@app.route('/eliminar_paciente_ninos', methods=['POST'])
def eliminar_paciente_ninos():
    try:
        historia_clinica = request.form['historia_clinica']
        paciente = PacientesNiños.query.filter_by(historia_clinica=historia_clinica).first()
        if paciente:
            db.session.delete(paciente)
            db.session.commit()
            return jsonify({'success': True})
        else:
            return jsonify({'success': False, 'message': 'El paciente no se encontró en la base de datos.'})
    except Exception as e:
        return jsonify({'success': False, 'message': 'Error al eliminar el paciente: ' + str(e)})
@app.route('/exportar_datos_ninos', methods=['POST'])
def exportar_a_excel_niños():
    pacientes_niños = PacientesNiños.query.all()
    wb = Workbook()
    ws = wb.active
    ws.append(["Historia Clínica", "Médico", "Especialidad", "Fecha Atención", "Hora Atención", "Paciente", "DNI", "Género", "Edad", "Fecha de Nacimiento", "Grupo Sanguíneo", "RH", "Dirección", "Ocupación", "Nombre Padre", "DNI Padre", "Teléfono Padre", "Nombre Madre", "DNI Madre", "Teléfono Madre", "Datos Apoderado", "DNI Apoderado", "Teléfono Apoderado", "Vínculo", "Esquema Vacunas", "Otros Vacunas", "Antecedentes Personales", "Antecedentes Familiares", "RAM Alergias", "Motivo Consulta", "Forma Inicio", "Tiempo Enfermedad", "Signos Síntomas", "Frecuencia Cardíaca", "Frecuencia Respiratoria", "Presión Arterial", "Temperatura", "Peso", "Talla"])
    for paciente in pacientes_niños:
        ws.append([paciente.historia_clinica, paciente.medico, paciente.especialidad, paciente.fecha_atencion, paciente.hora_atencion, paciente.paciente, paciente.dni, paciente.genero, paciente.edad, paciente.fecha_nacimiento, paciente.grupo_sanguineo, paciente.rh, paciente.direccion, paciente.ocupacion, paciente.nombre_padre, paciente.dni_padre, paciente.telefono_padre, paciente.nombre_madre, paciente.dni_madre, paciente.telefono_madre, paciente.datos_apoderado, paciente.dni_apoderado, paciente.telefono_apoderado, paciente.vinculo, paciente.esquema_vacunas, paciente.otros_vacunas, paciente.antecedentes_personales, paciente.antecedentes_familiares, paciente.ram_alergias, paciente.motivo_consulta, paciente.forma_inicio, paciente.tiempo_enfermedad, paciente.signos_sintomas, paciente.frecuencia_cardiaca, paciente.frecuencia_respiratoria, paciente.presion_arterial, paciente.temperatura, paciente.peso, paciente.talla])
    excel_file_path = "pacientes_niños_exportados.xlsx"
    wb.save(excel_file_path)
    return send_file(excel_file_path, as_attachment=True)
@app.route('/importar_datos_ninos', methods=['POST'])
def importar_datos_ninos():
    if 'file' not in request.files:
        return "No se ha seleccionado ningún archivo"
    file = request.files['file']
    if file.filename == '':
        return "No se ha seleccionado ningún archivo"
    if not file.filename.endswith('.xlsx'):
        return "El archivo debe tener la extensión .xlsx"
    try:
        df = pd.read_excel(file)
    except Exception as e:
        return f"Error al leer el archivo: {str(e)}"
    try:
        for _, row in df.iterrows():
            paciente_existente = PacientesNiños.query.filter_by(historia_clinica=row['Historia Clínica']).first()
            if paciente_existente is None:
                paciente = PacientesNiños(
                    historia_clinica=row['Historia Clínica'],
                    medico=row['Médico'],
                    especialidad=row['Especialidad'],
                    fecha_atencion=row['Fecha Atención'],
                    hora_atencion=row['Hora Atención'],
                    paciente=row['Paciente'],
                    dni=row['DNI'],
                    genero=row['Género'],
                    edad=row['Edad'],
                    fecha_nacimiento=row['Fecha de Nacimiento'],
                    grupo_sanguineo=row['Grupo Sanguíneo'],
                    rh=row['RH'],
                    direccion=row['Dirección'],
                    ocupacion=row['Ocupación'],
                    nombre_padre=row['Nombre Padre'],
                    dni_padre=row['DNI Padre'],
                    telefono_padre=row['Teléfono Padre'],
                    nombre_madre=row['Nombre Madre'],
                    dni_madre=row['DNI Madre'],
                    telefono_madre=row['Teléfono Madre'],
                    datos_apoderado=row['Datos Apoderado'],
                    dni_apoderado=row['DNI Apoderado'],
                    telefono_apoderado=row['Teléfono Apoderado'],
                    vinculo=row['Vínculo'],
                    esquema_vacunas=row['Esquema Vacunas'],
                    otros_vacunas=row['Otros Vacunas'],
                    antecedentes_personales=row['Antecedentes Personales'],
                    antecedentes_familiares=row['Antecedentes Familiares'],
                    ram_alergias=row['RAM Alergias'],
                    motivo_consulta=row['Motivo Consulta'],
                    forma_inicio=row['Forma Inicio'],
                    tiempo_enfermedad=row['Tiempo Enfermedad'],
                    signos_sintomas=row['Signos Síntomas'],
                    frecuencia_cardiaca=row['Frecuencia Cardíaca'],
                    frecuencia_respiratoria=row['Frecuencia Respiratoria'],
                    presion_arterial=row['Presión Arterial'],
                    temperatura=row['Temperatura'],
                    peso=row['Peso'],
                    talla=row['Talla']
                )
                db.session.add(paciente)
        db.session.commit()
        return redirect(url_for('administracion_ninos'))
    except Exception as e:
        db.session.rollback()
        return f"Error al importar los datos: {str(e)}"
@app.route('/medico', defaults={'tipo': 'adultos'})
@app.route('/medico/<tipo>')
def pagina_medico(tipo):
    if tipo == 'adultos':
        pacientes = PacientesAdultos.query.all()
        mensajes = Mensaje.query.all() 
        return render_template('Medico.html', pacientes=pacientes, tipo='adultos', nombre_usuario=session.get('nombre_usuario'), mensajes=mensajes)
    elif tipo == 'ninos':
        pacientes = PacientesNiños.query.all()
        mensajes = Mensaje.query.all()  
        return render_template('Medico.html', pacientes=pacientes, tipo='ninos', nombre_usuario=session.get('nombre_usuario'), mensajes=mensajes)
    else:
        print("Tipo de paciente no válido.")
        return redirect(url_for('pagina_medico'))
@app.route('/formulario', methods=['GET', 'POST'])
def show_formulario():
    if request.method == 'GET':
        data = session.get('data', {})
        nombre_usuario = session.get('nombre_usuario', None)
        if nombre_usuario:
            especialidad = request.args.get('especialidad', data.get('especialidad', 'default_especialidad'))
            opciones_especialidad = {'medicina', 'pediatria', 'cirugia', 'gineco_obs'}
            especialidad_estandar = especialidad if especialidad in opciones_especialidad else 'otros'
            data['especialidad'] = especialidad
            data['especialidad_estandar'] = especialidad_estandar
            return render_template('formulario.html', data=data, nombre_usuario=nombre_usuario)
        else:
            return redirect(url_for('pagina_medico'))
    else:
        data_formulario = request.form
        session['data_formulario'] = data_formulario
        return redirect(url_for('guardar_diagnostico'))
@app.route('/guardar_diagnostico', methods=['POST'])
def guardar_diagnostico():
    data_formulario = request.form
    firma_medico_nombre = request.files['firma_medico'].filename
    nuevo_diagnostico = DiagnosticoMedico(
        ficha=data_formulario.get('ficha'),
        historia=data_formulario.get('historia'),
        medico=data_formulario.get('medico'),
        paciente=data_formulario.get('paciente'),
        edad=int(data_formulario.get('edad')),
        genero=data_formulario.get('genero'),
        direccion=data_formulario.get('direccion'),
        distrito=data_formulario.get('distrito'),
        responsable=data_formulario.get('responsable'),
        modo_ingreso=data_formulario.get('modo_ingreso'),
        dni=data_formulario.get('dni'),
        tipo_seg=data_formulario.get('tipo_seg'),
        telefono=data_formulario.get('telefono'),
        fecha=data_formulario.get('fecha'),
        hora=data_formulario.get('hora'),
        especialidad=data_formulario.get('especialidad'),
        prioridad_dano=data_formulario.get('prioridad_dano'),
        tipo_accidente=data_formulario.get('tipo_accidente'),
        tiempo_enfermedad=data_formulario.get('tiempo_enfermedad'),
        motivo_consulta=data_formulario.get('motivo_consulta'),
        antecedentes_personales=data_formulario.get('antecedentes_personales'),
        examen_clinico=data_formulario.get('examen_clinico'),
        presion_arterial=data_formulario.get('presion_arterial'),
        frecuencia_cardiaca=data_formulario.get('frecuencia_cardiaca'),
        frecuencia_respiratoria=data_formulario.get('frecuencia_respiratoria'),
        temperatura=data_formulario.get('temperatura'),
        so=data_formulario.get('so'),
        peso=data_formulario.get('peso'),
        talla=data_formulario.get('talla'),
        examen_preferencial=data_formulario.get('examen_preferencial'),
        diagnostico=data_formulario.get('diagnostico'),
        cod_cie_10=data_formulario.get('cod_cie_10'),
        plan_tratamiento=data_formulario.get('plan_tratamiento'),
        hidratacion=data_formulario.get('hidratacion'),
        examenes_auxiliares=data_formulario.get('examenes_auxiliares'),
        tratamiento=data_formulario.get('tratamiento'),
        procedimientos=data_formulario.get('procedimientos'),
        indicaciones=data_formulario.get('indicaciones'),
        observaciones=data_formulario.get('observaciones'),
        destino=data_formulario.get('destino'),
        firma_medico=firma_medico_nombre
    )
    db.session.add(nuevo_diagnostico)
    db.session.commit()
    return redirect(url_for('show_formulario'))
@app.route('/enviar_datos', methods=['POST'])
def enviar_datos():
    data = request.get_json()
    session['data'] = data
    return jsonify({"success": True})
@app.route('/diagnostico_medico')
def diagnostico_medico():
    if 'nombre_usuario' not in session:
        return redirect(url_for('login'))
    Diagnosticos = DiagnosticoMedico.query.all()
    return render_template('DiagnosticoMedico.html', Diagnosticos=Diagnosticos, nombre_usuario=session['nombre_usuario'])
@app.route('/generar_doc_word', methods=['POST'])
def generar_doc_word():
    datos = request.form.to_dict()
    archivos = request.files.getlist('examenes_adicionales[]')
    doc = Document()
    doc.add_heading('Diagnóstico Médico', level=1)
    for clave, valor in datos.items():
        print(f"{clave.capitalize()}: {valor}")
        doc.add_paragraph(f"{clave.capitalize()}: {valor}")
    if 'firma_medico' in request.files:
        firma_medico = request.files['firma_medico']
        if firma_medico.filename != '':
            doc.add_paragraph('Firma del médico responsable:')
            imagen_firma = BytesIO()
            firma_medico.save(imagen_firma)
            imagen_firma.seek(0)
            doc.add_picture(imagen_firma, width=Inches(2))
    for archivo in archivos:
        if archivo.filename != '':
            datos['examen_adicional'] = archivo.filename  
            doc.add_paragraph(f"Examen adicional: {archivo.filename}")
            imagen = BytesIO()
            archivo.save(imagen)
            imagen.seek(0)
            doc.add_picture(imagen, width=Inches(2))
    temp_dir = tempfile.mkdtemp()
    file_path = os.path.join(temp_dir, 'diagnostico_medico.docx')
    doc.save(file_path)
    return send_file(file_path, as_attachment=True)
if __name__ == '__main__':
    with app.app_context():  
        db.create_all()
    app.run(debug=True,host='0.0.0.0', port=5030)