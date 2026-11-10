from flask import Flask, render_template_string, request, redirect, url_for, send_file
from flask_sqlalchemy import SQLAlchemy
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill
import sqlite3
import os

app = Flask(__name__)
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///inventario_movilnet.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
db = SQLAlchemy(app)

class Sede(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    location = db.Column(db.String(200), nullable=True)
    region = db.Column(db.String(100), nullable=True)
    color = db.Column(db.String(50), nullable=True)
    notes = db.Column(db.Text, nullable=True)
    equipos = db.relationship('Equipo', backref='sede', lazy=True, cascade='all, delete-orphan')

class Equipo(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    sede_id = db.Column(db.Integer, db.ForeignKey('sede.id'), nullable=False)
    category = db.Column(db.String(50), nullable=False)
    brand = db.Column(db.String(50), nullable=False)
    model = db.Column(db.String(100), nullable=False)
    serial_number = db.Column(db.String(100), unique=True, nullable=False)
    bien_nacional = db.Column(db.String(50), nullable=True)
    ip_address = db.Column(db.String(50), nullable=True)
    status = db.Column(db.String(20), nullable=False)
    
    # Periféricos
    monitor_brand = db.Column(db.String(50), nullable=True)
    monitor_model = db.Column(db.String(100), nullable=True)
    monitor_serial = db.Column(db.String(100), nullable=True)
    monitor_bien = db.Column(db.String(50), nullable=True)

    teclado_brand = db.Column(db.String(50), nullable=True)
    teclado_model = db.Column(db.String(100), nullable=True)
    teclado_serial = db.Column(db.String(100), nullable=True)
    teclado_bien = db.Column(db.String(50), nullable=True)

    mouse_brand = db.Column(db.String(50), nullable=True)
    mouse_model = db.Column(db.String(100), nullable=True)
    mouse_serial = db.Column(db.String(100), nullable=True)
    mouse_bien = db.Column(db.String(50), nullable=True)

    corneta_brand = db.Column(db.String(50), nullable=True)
    corneta_model = db.Column(db.String(100), nullable=True)
    corneta_serial = db.Column(db.String(100), nullable=True)
    corneta_bien = db.Column(db.String(50), nullable=True)

    notes = db.Column(db.Text, nullable=True)
    historial = db.relationship('HistorialEquipo', backref='equipo', lazy=True, cascade='all, delete-orphan')

class HistorialEquipo(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    equipo_id = db.Column(db.Integer, db.ForeignKey('equipo.id'), nullable=False)
    fecha = db.Column(db.String(30), nullable=False)
    descripcion = db.Column(db.Text, nullable=False)
    tecnico = db.Column(db.String(100), nullable=True)

with app.app_context():
    db.create_all()
    try:
        db_path = os.path.join(app.instance_path, 'inventario_movilnet.db')
        target_db = db_path if os.path.exists(db_path) else 'inventario_movilnet.db'
        conn = sqlite3.connect(target_db)
        cursor = conn.cursor()
        
        cursor.execute("PRAGMA table_info(sede);")
        sede_cols = [col[1] for col in cursor.fetchall()]
        if 'region' not in sede_cols: cursor.execute("ALTER TABLE sede ADD COLUMN region VARCHAR(100);")
        if 'color' not in sede_cols: cursor.execute("ALTER TABLE sede ADD COLUMN color VARCHAR(50);")
        if 'notes' not in sede_cols: cursor.execute("ALTER TABLE sede ADD COLUMN notes TEXT;")

        cursor.execute("PRAGMA table_info(equipo);")
        eq_cols = [col[1] for col in cursor.fetchall()]
        nuevas_columnas = [
            ('bien_nacional', 'VARCHAR(50)'),
            ('monitor_brand', 'VARCHAR(50)'), ('monitor_model', 'VARCHAR(100)'), ('monitor_serial', 'VARCHAR(100)'), ('monitor_bien', 'VARCHAR(50)'),
            ('teclado_brand', 'VARCHAR(50)'), ('teclado_model', 'VARCHAR(100)'), ('teclado_serial', 'VARCHAR(100)'), ('teclado_bien', 'VARCHAR(50)'),
            ('mouse_brand', 'VARCHAR(50)'), ('mouse_model', 'VARCHAR(100)'), ('mouse_serial', 'VARCHAR(100)'), ('mouse_bien', 'VARCHAR(50)'),
            ('corneta_brand', 'VARCHAR(50)'), ('corneta_model', 'VARCHAR(100)'), ('corneta_serial', 'VARCHAR(100)'), ('corneta_bien', 'VARCHAR(50)')
        ]
        for col_name, col_type in nuevas_columnas:
            if col_name not in eq_cols:
                cursor.execute(f"ALTER TABLE equipo ADD COLUMN {col_name} {col_type};")
                
        conn.commit()
        conn.close()
    except Exception as e:
        print("Aviso de migración:", e)

def generar_excel_movilnet_automatico():
    try:
        wb = openpyxl.Workbook()
        font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        
        ws_dash = wb.active
        ws_dash.title = "Dashboard"
        ws_dash['A1'] = "SISTEMA DE GESTIÓN DE INVENTARIO IT - MOVILNET"
        ws_dash['A1'].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
        ws_dash['A1'].fill = PatternFill(start_color="8B1E3F", end_color="8B1E3F", fill_type="solid")
        ws_dash.merge_cells('A1:P1')
        
        ws_ops = wb.create_sheet(title="Operativos")
        op_headers = ['ID', 'Sede', 'Región', 'Categoría', 'Marca CPU', 'Modelo CPU', 'Serial CPU', 'Bien Nacional CPU', 'IP', 'Estado', 'Notas']
        ws_ops.append(op_headers)
        for cell in ws_ops[1]:
            cell.font = font_header
            cell.fill = PatternFill(start_color="8B1E3F", end_color="8B1E3F", fill_type="solid")
            
        for eq in Equipo.query.filter_by(status='Operativo').all():
            ws_ops.append([eq.id, eq.sede.name, eq.sede.region, eq.category, eq.brand, eq.model, eq.serial_number, eq.bien_nacional, eq.ip_address, eq.status, eq.notes])

        ws_inop = wb.create_sheet(title="Inoperativo")
        inop_headers = ['ID', 'Sede', 'Región', 'Categoría', 'Marca CPU', 'Modelo CPU', 'Serial CPU', 'Bien Nacional CPU', 'IP', 'Estado', 'Motivo / Falla']
        ws_inop.append(inop_headers)
        for cell in ws_inop[1]:
            cell.font = font_header
            cell.fill = PatternFill(start_color="374151", end_color="374151", fill_type="solid")
            
        for eq in Equipo.query.filter(Equipo.status.in_(['Inoperativo', 'En falla'])).all():
            ws_inop.append([eq.id, eq.sede.name, eq.sede.region, eq.category, eq.brand, eq.model, eq.serial_number, eq.bien_nacional, eq.ip_address, eq.status, eq.notes])

        ws_sedes = wb.create_sheet(title="Sedes")
        sedes_headers = ['ID Sede', 'Nombre', 'Región', 'Ubicación', 'Total Equipos', 'Operativos', 'Inoperativos', 'Observaciones']
        ws_sedes.append(sedes_headers)
        for cell in ws_sedes[1]:
            cell.font = font_header
            cell.fill = PatternFill(start_color="1D4ED8", end_color="1D4ED8", fill_type="solid")
            
        for s in Sede.query.all():
            total_eq = len(s.equipos)
            ops = sum(1 for e in s.equipos if e.status == 'Operativo')
            inops = total_eq - ops
            ws_sedes.append([s.id, s.name, s.region, s.location, total_eq, ops, inops, s.notes or ''])

        wb.save("inventario_movilnet.xlsx")
    except Exception as e:
        print("Error al actualizar Excel automático de Movilnet:", e)

@app.route('/logo_banner')
def logo_banner():
    img_name = 'banner movilnet.jpg'
    if os.path.exists(img_name):
        return send_file(img_name)
    return "", 404

def render_layout(content_html):
    layout = f"""
    <!DOCTYPE html>
    <html lang="es">
    <head>
        <meta charset="UTF-8">
        <title>Inventario IT - Movilnet</title>
        <script src="https://cdn.tailwindcss.com"></script>
        <script src="https://unpkg.com/html5-qrcode" type="text/javascript"></script>
        <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    </head>
    <body class="bg-gray-100 min-h-screen">
        <div class="w-full bg-[#ff3344] shadow-md flex justify-center items-center">
            <img src="/logo_banner" alt="Movilnet Banner" class="w-full max-h-28 object-contain block">
        </div>
        
        <nav class="bg-[#374151] text-white shadow-lg border-b-4 border-[#8B1E3F]">
            <div class="max-w-7xl mx-auto px-4 py-3 flex justify-between items-center">
                <div class="flex items-center space-x-2">
                    <span class="text-lg font-bold tracking-wide text-white">SISTEMA | <span class="text-yellow-300 font-extrabold">Gestión IT</span></span>
                </div>
                <div class="space-x-1 font-semibold flex items-center">
                    <a href="/" class="text-white bg-white/10 hover:bg-white/20 px-3 py-1.5 rounded-md transition shadow text-sm">Dashboard</a>
                    <a href="/equipos" class="text-white bg-white/10 hover:bg-white/20 px-3 py-1.5 rounded-md transition shadow text-sm">Equipos</a>
                    <a href="/inoperativos" class="text-yellow-300 bg-black/40 hover:bg-black/60 px-3 py-1.5 rounded-md transition shadow font-bold text-sm">Inoperativos</a>
                    <a href="/sedes" class="text-white bg-white/10 hover:bg-white/20 px-3 py-1.5 rounded-md transition shadow text-sm">Sedes</a>
                    <a href="/buscar" class="bg-indigo-600 hover:bg-indigo-700 text-white px-3 py-1.5 rounded-md transition shadow text-sm font-bold flex items-center gap-1">🔍 Buscar Serial</a>
                    <a href="/reportes" class="text-white bg-white/10 hover:bg-white/20 px-3 py-1.5 rounded-md transition shadow text-sm">Reportes</a>
                    <a href="/export/excel" class="bg-yellow-400 text-gray-900 hover:bg-yellow-300 px-3 py-1.5 rounded-md font-bold shadow transition text-sm">Excel</a>
                </div>
            </div>
        </nav>
        
        <main class="max-w-7xl mx-auto px-4 py-8">
            {content_html}
        </main>
    </body>
    </html>
    """
    return render_template_string(layout)

# DASHBOARD CON GRÁFICOS ESTADÍSTICOS
@app.route('/')
def index():
    total_equipos = Equipo.query.count()
    total_operativos = Equipo.query.filter_by(status='Operativo').count()
    total_inoperativos = Equipo.query.filter(Equipo.status.in_(['Inoperativo', 'En falla'])).count()
    total_sedes = Sede.query.count()
    
    categorias = db.session.query(Equipo.category, db.func.count(Equipo.id)).group_by(Equipo.category).all()
    cat_labels = [c[0] for c in categorias]
    cat_data = [c[1] for c in categorias]

    content = f"""
    <h1 class="text-3xl font-bold text-[#374151] mb-6">Dashboard General - Movilnet</h1>
    <div class="grid grid-cols-1 md:grid-cols-4 gap-6 mb-8">
        <div class="bg-white p-6 rounded-lg shadow border-l-4 border-[#1D4ED8]">
            <p class="text-sm text-gray-500 font-medium">Total Sedes</p>
            <p class="text-3xl font-bold text-gray-800">{total_sedes}</p>
        </div>
        <div class="bg-white p-6 rounded-lg shadow border-l-4 border-[#8B1E3F]">
            <p class="text-sm text-gray-500 font-medium">Total Equipos</p>
            <p class="text-3xl font-bold text-gray-800">{total_equipos}</p>
        </div>
        <div class="bg-white p-6 rounded-lg shadow border-l-4 border-green-600">
            <p class="text-sm text-gray-500 font-medium">Operativos</p>
            <p class="text-3xl font-bold text-green-700">{total_operativos}</p>
        </div>
        <div class="bg-white p-6 rounded-lg shadow border-l-4 border-[#374151]">
            <p class="text-sm text-gray-500 font-medium">Inoperativos / En Falla</p>
            <p class="text-3xl font-bold text-red-600">{total_inoperativos}</p>
        </div>
    </div>

    <div class="grid grid-cols-1 md:grid-cols-2 gap-6 mb-8">
        <div class="bg-white p-6 rounded-lg shadow flex flex-col items-center">
            <h3 class="text-lg font-bold text-gray-700 mb-4">Estado General de Equipos</h3>
            <div style="width: 280px; height: 280px;">
                <canvas id="statusChart"></canvas>
            </div>
        </div>
        <div class="bg-white p-6 rounded-lg shadow flex flex-col items-center">
            <h3 class="text-lg font-bold text-gray-700 mb-4">Equipos por Categoría</h3>
            <div style="width: 100%; max-width: 450px; height: 280px;">
                <canvas id="categoryChart"></canvas>
            </div>
        </div>
    </div>

    <script>
        const ctxStatus = document.getElementById('statusChart').getContext('2d');
        new Chart(ctxStatus, {{
            type: 'doughnut',
            data: {{
                labels: ['Operativos', 'Inoperativos / En Falla'],
                datasets: [{{
                    data: [{total_operativos}, {total_inoperativos}],
                    backgroundColor: ['#16a34a', '#dc2626'],
                    borderWidth: 1
                }}]
            }},
            options: {{ responsive: true, maintainAspectRatio: false }}
        }});

        const ctxCat = document.getElementById('categoryChart').getContext('2d');
        new Chart(ctxCat, {{
            type: 'bar',
            data: {{
                labels: {cat_labels},
                datasets: [{{
                    label: 'Cantidad de Equipos',
                    data: {cat_data},
                    backgroundColor: '#8B1E3F',
                    borderWidth: 1
                }}]
            }},
            options: {{
                responsive: true,
                maintainAspectRatio: false,
                scales: {{ y: {{ beginAtZero: true, ticks: {{ stepSize: 1 }} }} }}
            }}
        }});
    </script>
    """
    return render_layout(content)

# 🔍 BUSCADOR GLOBAL INSTANTÁNEO
@app.route('/buscar', methods=['GET', 'POST'])
def buscar():
    resultado = None
    query = ""
    if request.method == 'POST' or 'q' in request.args:
        query = request.form.get('q') or request.args.get('q', '')
        query = query.strip()
        if query:
            resultado = Equipo.query.filter(
                (Equipo.serial_number.ilike(f"%{query}%")) | 
                (Equipo.bien_nacional.ilike(f"%{query}%")) |
                (Equipo.brand.ilike(f"%{query}%")) |
                (Equipo.model.ilike(f"%{query}%"))
            ).all()

    cards = ""
    if resultado is not None:
        if resultado:
            for eq in resultado:
                badge_color = eq.sede.color if eq.sede and eq.sede.color else "#1D4ED8"
                status_bg = "bg-green-100 text-green-800" if eq.status == "Operativo" else "bg-red-100 text-red-800"
                cards += f"""
                <div class="bg-white p-6 rounded-lg shadow border-l-4 border-indigo-600 mb-4">
                    <div class="flex justify-between items-start">
                        <div>
                            <span class="inline-block w-3 h-3 rounded-full mr-1" style="background-color: {badge_color};"></span>
                            <span class="text-sm font-bold text-gray-600">Sede: {eq.sede.name} ({eq.sede.region or 'Sin Región'})</span>
                            <h3 class="text-xl font-bold text-[#8B1E3F] mt-1">{eq.category} - {eq.brand} {eq.model}</h3>
                        </div>
                        <span class="px-3 py-1 text-xs font-bold rounded-full {status_bg}">{eq.status}</span>
                    </div>
                    <div class="grid grid-cols-1 md:grid-cols-3 gap-4 mt-4 text-sm bg-gray-50 p-4 rounded">
                        <div><b>Serial Principal:</b> <span class="font-mono text-indigo-700">{eq.serial_number}</span></div>
                        <div><b>Bien Nacional:</b> {eq.bien_nacional or 'N/A'}</div>
                        <div><b>IP de Gestión:</b> {eq.ip_address or 'N/A'}</div>
                    </div>
                    <div class="mt-4 flex space-x-3">
                        <a href="/equipos/editar/{eq.id}" class="bg-blue-600 text-white px-4 py-1.5 rounded text-sm font-semibold hover:bg-blue-700">Editar / Ver Periféricos</a>
                        <a href="/equipos/etiqueta/{eq.id}" target="_blank" class="bg-amber-600 text-white px-4 py-1.5 rounded text-sm font-semibold hover:bg-amber-700">🖨️ Imprimir Etiqueta</a>
                        <a href="/equipos/historial/{eq.id}" class="bg-gray-700 text-white px-4 py-1.5 rounded text-sm font-semibold hover:bg-gray-800">📝 Historial de Mantenimiento</a>
                    </div>
                </div>
                """
        else:
            cards = '<div class="bg-white p-6 rounded-lg shadow text-center text-gray-500">No se encontró ningún equipo con ese serial, bien nacional o marca.</div>'

    content = f"""
    <h1 class="text-2xl font-bold text-[#374151] mb-6">🔍 Buscador Global de Equipos y Seriales</h1>
    <form method="POST" class="bg-white p-6 rounded-lg shadow mb-8 flex gap-4">
        <input type="text" name="q" value="{query}" required placeholder="Escribe el Serial, Bien Nacional o Marca a buscar..." class="flex-1 border rounded-lg p-3 text-lg bg-gray-50">
        <button type="submit" class="bg-indigo-600 hover:bg-indigo-700 text-white font-bold px-8 py-3 rounded-lg shadow text-lg">Buscar</button>
    </form>
    <div>
        {cards if resultado is not None else '<p class="text-gray-500 italic">Ingresa un término arriba para realizar la consulta instantánea en la base de datos.</p>'}
    </div>
    """
    return render_layout(content)

# 🖨️ GENERADOR DE ETIQUETAS INSTITUCIONALES
@app.route('/equipos/etiqueta/<int:id>')
def etiqueta_equipo(id):
    eq = Equipo.query.get_or_404(id)
    html = f"""
    <!DOCTYPE html>
    <html lang="es">
    <head>
        <meta charset="UTF-8">
        <title>Etiqueta - {eq.serial_number}</title>
        <style>
            body {{ font-family: Arial, sans-serif; margin: 0; padding: 20px; display: flex; justify-content: center; }}
            .label-card {{ width: 380px; border: 3px solid #8B1E3F; border-radius: 8px; padding: 15px; background: #fff; box-shadow: 0 4px 6px rgba(0,0,0,0.1); }}
            .header {{ background: #ff3344; color: white; text-align: center; font-weight: bold; padding: 6px; font-size: 14px; border-radius: 4px; margin-bottom: 10px; }}
            .row {{ font-size: 13px; margin-bottom: 6px; }}
            .barcode {{ text-align: center; font-family: 'Courier New', monospace; font-size: 22px; font-weight: bold; letter-spacing: 3px; margin-top: 15px; border-top: 2px dashed #ccc; padding-top: 10px; }}
            @media print {{ body {{ padding: 0; }} .no-print {{ display: none; }} }}
        </style>
    </head>
    <body>
        <div>
            <div class="label-card">
                <div class="header">MOVILNET - SOPORTE TÉCNICO IT</div>
                <div class="row"><b>Sede:</b> {eq.sede.name}</div>
                <div class="row"><b>Región:</b> {eq.sede.region or 'N/A'}</div>
                <div class="row"><b>Equipo:</b> {eq.category} | {eq.brand} {eq.model}</div>
                <div class="row"><b>Bien Nacional:</b> <span style="font-size:15px; font-weight:bold;">{eq.bien_nacional or 'SIN ASIGNAR'}</span></div>
                <div class="row"><b>Serial:</b> {eq.serial_number}</div>
                <div class="barcode">||| | |||| || | ||||| <br><span style="font-size:11px;">{eq.serial_number}</span></div>
            </div>
            <div class="no-print" style="text-align: center; margin-top: 15px;">
                <button onclick="window.print()" style="background: #8B1E3F; color: white; border: none; padding: 10px 20px; font-size: 14px; font-weight: bold; border-radius: 5px; cursor: pointer;">🖨️ Imprimir Etiqueta</button>
            </div>
        </div>
    </body>
    </html>
    """
    return html

# 📝 HISTORIAL DE MANTENIMIENTO O FALLAS POR EQUIPO
@app.route('/equipos/historial/<int:id>', methods=['GET', 'POST'])
def historial_equipo(id):
    eq = Equipo.query.get_or_404(id)
    if request.method == 'POST':
        descripcion = request.form.get('descripcion')
        tecnico = request.form.get('tecnico')
        if descripcion:
            nuevo_h = HistorialEquipo(
                equipo_id=eq.id,
                fecha=datetime.now().strftime("%Y-%m-%d %H:%M"),
                descripcion=descripcion,
                tecnico=tecnico or "Soporte Técnico Movilnet"
            )
            db.session.add(nuevo_h)
            db.session.commit()
        return redirect(url_for('historial_equipo', id=eq.id))

    rows = ""
    for h in eq.historial:
        rows += f"""
        <tr class="hover:bg-gray-50">
            <td class="px-6 py-3 text-sm font-mono text-gray-600">{h.fecha}</td>
            <td class="px-6 py-3 text-sm text-gray-800">{h.descripcion}</td>
            <td class="px-6 py-3 text-sm font-semibold text-indigo-700">{h.tecnico}</td>
        </tr>
        """
    if not eq.historial:
        rows = '<tr><td colspan="3" class="px-6 py-3 text-center text-gray-500">No hay intervenciones o mantenimientos registrados en el historial de este equipo.</td></tr>'

    content = f"""
    <div class="flex justify-between items-center mb-6">
        <div>
            <h1 class="text-2xl font-bold text-[#374151]">Historial Técnico y Bitácora</h1>
            <p class="text-sm text-gray-600">Equipo: <b>{eq.category} {eq.brand} {eq.model}</b> | Serial: <b>{eq.serial_number}</b> | Sede: <b>{eq.sede.name}</b></p>
        </div>
        <a href="/equipos" class="bg-gray-500 hover:bg-gray-600 text-white text-sm font-semibold px-4 py-2 rounded shadow">← Volver a Equipos</a>
    </div>

    <form method="POST" class="bg-white p-6 rounded-lg shadow mb-8 grid grid-cols-1 md:grid-cols-3 gap-4 border-l-4 border-indigo-600">
        <div class="md:col-span-2">
            <label class="block text-sm font-medium text-gray-700 mb-1">Descripción de la Intervención / Mantenimiento / Falla</label>
            <input type="text" name="descripcion" required placeholder="Ej: Sustitución de fuente de poder y mantenimiento preventivo..." class="w-full border rounded p-2">
        </div>
        <div>
            <label class="block text-sm font-medium text-gray-700 mb-1">Técnico Responsable</label>
            <input type="text" name="tecnico" placeholder="Nombre del técnico" class="w-full border rounded p-2">
        </div>
        <div class="md:col-span-3 flex justify-end">
            <button type="submit" class="bg-indigo-600 hover:bg-indigo-700 text-white font-semibold px-6 py-2 rounded shadow">Registrar en Bitácora</button>
        </div>
    </form>

    <div class="bg-white shadow rounded-lg overflow-hidden border">
        <table class="min-w-full divide-y divide-gray-200">
            <thead class="bg-[#374151] text-white">
                <tr>
                    <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Fecha y Hora</th>
                    <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Intervención / Bitácora</th>
                    <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Técnico</th>
                </tr>
            </thead>
            <tbody class="divide-y divide-gray-200 bg-white">
                {rows}
            </tbody>
        </table>
    </div>
    """
    return render_layout(content)

# GESTIÓN DE EQUIPOS Y ESCÁNER
@app.route('/equipos', methods=['GET', 'POST'])
def equipos():
    if request.method == 'POST':
        db.session.add(Equipo(
            sede_id=request.form.get('sede_id'),
            category=request.form.get('category'),
            brand=request.form.get('brand'),
            model=request.form.get('model'),
            serial_number=request.form.get('serial_number'),
            bien_nacional=request.form.get('bien_nacional'),
            ip_address=request.form.get('ip_address'),
            status=request.form.get('status'),
            
            monitor_brand=request.form.get('monitor_brand'),
            monitor_model=request.form.get('monitor_model'),
            monitor_serial=request.form.get('monitor_serial'),
            monitor_bien=request.form.get('monitor_bien'),

            teclado_brand=request.form.get('teclado_brand'),
            teclado_model=request.form.get('teclado_model'),
            teclado_serial=request.form.get('teclado_serial'),
            teclado_bien=request.form.get('teclado_bien'),

            mouse_brand=request.form.get('mouse_brand'),
            mouse_model=request.form.get('mouse_model'),
            mouse_serial=request.form.get('mouse_serial'),
            mouse_bien=request.form.get('mouse_bien'),

            corneta_brand=request.form.get('corneta_brand'),
            corneta_model=request.form.get('corneta_model'),
            corneta_serial=request.form.get('corneta_serial'),
            corneta_bien=request.form.get('corneta_bien'),

            notes=request.form.get('notes')
        ))
        db.session.commit()
        generar_excel_movilnet_automatico()
        return redirect(url_for('equipos'))
    
    all_equipos = Equipo.query.all()
    all_sedes = Sede.query.all()
    sede_options = "".join([f'<option value="{s.id}">{s.name} ({s.region or "Sin Región"})</option>' for s in all_sedes])
    
    rows = ""
    for eq in all_equipos:
        badge_color = eq.sede.color if eq.sede and eq.sede.color else "#1D4ED8"
        rows += f'''
        <tr>
            <td class="px-6 py-4 text-sm font-medium">
                <span class="inline-block w-3 h-3 rounded-full mr-1" style="background-color: {badge_color};"></span>
                {eq.sede.name} <br><span class="text-xs text-gray-500">{eq.sede.region or ''}</span>
            </td>
            <td class="px-6 py-4 text-sm">{eq.category} - {eq.brand} {eq.model}<br><span class="text-xs text-gray-500">SN: <b class="text-gray-800">{eq.serial_number}</b> | Bien: {eq.bien_nacional or 'N/A'}</span></td>
            <td class="px-6 py-4 text-xs text-gray-600">
                <b>Mon:</b> {eq.monitor_brand or '-'} | <b>Tec:</b> {eq.teclado_brand or '-'} | <b>Mou:</b> {eq.mouse_brand or '-'}
            </td>
            <td class="px-6 py-4 text-sm">{eq.status}</td>
            <td class="px-6 py-4 text-sm space-x-2">
                <a href="/equipos/editar/{eq.id}" class="text-blue-600 hover:underline font-medium">Editar</a>
                <a href="/equipos/etiqueta/{eq.id}" target="_blank" class="text-amber-600 hover:underline font-medium">Etiqueta</a>
                <a href="/equipos/historial/{eq.id}" class="text-indigo-600 hover:underline font-medium">Historial</a>
                <a href="/equipos/eliminar/{eq.id}" onclick="return confirm('¿Estás seguro de eliminar este equipo?');" class="text-red-600 hover:underline font-medium">Eliminar</a>
            </td>
        </tr>
        '''
    if not all_equipos:
        rows = '<tr><td colspan="5" class="px-6 py-4 text-center text-gray-500">No hay equipos registrados.</td></tr>'

    content = f"""
    <h1 class="text-2xl font-bold text-[#374151] mb-6">Gestión de Equipos y Escáner Móvil</h1>
    
    <div class="bg-white p-6 rounded-lg shadow mb-8 border-l-4 border-indigo-600">
        <h2 class="text-lg font-bold text-gray-800 mb-2">📱 Escáner de Códigos y Seriales por Cámara</h2>
        <p class="text-xs text-gray-500 mb-4">Usa la cámara de tu teléfono o laptop para escanear el código de barras y rellenar el serial automáticamente.</p>
        <button type="button" onclick="toggleScanner()" class="bg-indigo-600 hover:bg-indigo-700 text-white font-semibold px-4 py-2 rounded shadow text-sm">📷 Activar / Desactivar Cámara</button>
        <div id="reader" style="width: 100%; max-width: 400px; display: none;" class="mt-4"></div>
    </div>

    <form method="POST" class="bg-white p-6 rounded-lg shadow mb-8 space-y-6">
        <div class="grid grid-cols-1 md:grid-cols-4 gap-4">
            <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Sede / Región</label>
                <select name="sede_id" required class="w-full border rounded p-2">{sede_options}</select>
            </div>
            <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Categoría</label>
                <input type="text" name="category" placeholder="PC, Switch..." required class="w-full border rounded p-2">
            </div>
            <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Marca</label>
                <input type="text" name="brand" required class="w-full border rounded p-2">
            </div>
            <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Modelo</label>
                <input type="text" name="model" required class="w-full border rounded p-2">
            </div>
            <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Número de Serie</label>
                <input type="text" id="serial_input" name="serial_number" required class="w-full border rounded p-2 font-bold bg-amber-50" placeholder="Escanea aquí...">
            </div>
            <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Nro. de Bien Nacional</label>
                <input type="text" name="bien_nacional" class="w-full border rounded p-2">
            </div>
            <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">IP de Gestión</label>
                <input type="text" name="ip_address" class="w-full border rounded p-2">
            </div>
            <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Estado</label>
                <select name="status" class="w-full border rounded p-2">
                    <option value="Operativo">Operativo</option>
                    <option value="Inoperativo">Inoperativo</option>
                    <option value="En falla">En falla</option>
                </select>
            </div>
        </div>

        <div class="border-t pt-4">
            <h3 class="text-lg font-bold text-[#8B1E3F] mb-3">Detalle de Periféricos (Opcional)</h3>
            <div class="grid grid-cols-1 md:grid-cols-4 gap-4 bg-gray-50 p-4 rounded-lg border">
                <div><input type="text" name="monitor_brand" placeholder="Marca Monitor" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="monitor_model" placeholder="Modelo Monitor" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="monitor_serial" placeholder="Serial Monitor" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="monitor_bien" placeholder="Bien Mon" class="w-full border rounded p-2 bg-white text-sm"></div>

                <div><input type="text" name="teclado_brand" placeholder="Marca Teclado" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="teclado_model" placeholder="Modelo Teclado" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="teclado_serial" placeholder="Serial Teclado" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="teclado_bien" placeholder="Bien Tec" class="w-full border rounded p-2 bg-white text-sm"></div>

                <div><input type="text" name="mouse_brand" placeholder="Marca Mouse" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="mouse_model" placeholder="Modelo Mouse" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="mouse_serial" placeholder="Serial Mouse" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="mouse_bien" placeholder="Bien Mouse" class="w-full border rounded p-2 bg-white text-sm"></div>

                <div><input type="text" name="corneta_brand" placeholder="Marca Corneta" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="corneta_model" placeholder="Modelo Corneta" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="corneta_serial" placeholder="Serial Corneta" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="corneta_bien" placeholder="Bien Corneta" class="w-full border rounded p-2 bg-white text-sm"></div>
            </div>
        </div>

        <div>
            <label class="block text-sm font-medium text-gray-700 mb-1">Notas / Observaciones del Equipo</label>
            <input type="text" name="notes" class="w-full border rounded p-2">
        </div>

        <div class="flex justify-end">
            <button type="submit" class="bg-[#8B1E3F] hover:bg-[#701832] text-white font-semibold px-6 py-2 rounded shadow">Registrar Equipo Completo</button>
        </div>
    </form>

    <div class="bg-white shadow rounded-lg overflow-hidden">
        <table class="min-w-full divide-y divide-gray-200">
            <thead class="bg-[#8B1E3F] text-white">
                <tr>
                    <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Sede y Región</th>
                    <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Equipo Principal</th>
                    <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Periféricos y Bienes</th>
                    <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Estado</th>
                    <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Acciones</th>
                </tr>
            </thead>
            <tbody class="divide-y divide-gray-200">{rows}</tbody>
        </table>
    </div>

    <script>
        let html5QrCode = null;
        function toggleScanner() {{
            const readerDiv = document.getElementById('reader');
            if (readerDiv.style.display === 'none' || readerDiv.style.display === '') {{
                readerDiv.style.display = 'block';
                if (!html5QrCode) {{ html5QrCode = new Html5Qrcode("reader"); }}
                html5QrCode.start(
                    {{ facingMode: "environment" }},
                    {{ fps: 10, qrbox: 250 }},
                    (decodedText, decodedResult) => {{
                        document.getElementById('serial_input').value = decodedText;
                        alert("¡Código escaneado con éxito: " + decodedText + "!");
                        html5QrCode.stop();
                        readerDiv.style.display = 'none';
                    }},
                    (errorMessage) => {{}}
                ).catch((err) => {{ alert("Error al iniciar la cámara: " + err); }});
            }} else {{
                readerDiv.style.display = 'none';
                if (html5QrCode) {{ html5QrCode.stop().catch(err => console.log(err)); }}
            }}
        }}
    </script>
    """
    return render_layout(content)

# 📤 EXPORTACIÓN INDIVIDUAL POR SEDE EN EXCEL
@app.route('/sedes/export/<int:id>')
def export_sede_excel(id):
    sede = Sede.query.get_or_404(id)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Sede {sede.name[:25]}"
    
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    
    ws['A1'] = f"REPORTE DE INVENTARIO - SEDE: {sede.name.upper()} ({sede.region or 'SIN REGIÓN'})"
    ws['A1'].font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    ws['A1'].fill = PatternFill(start_color="1D4ED8", end_color="1D4ED8", fill_type="solid")
    ws.merge_cells('A1:J1')
    
    headers = ['ID Equipo', 'Categoría', 'Marca', 'Modelo', 'Serial CPU', 'Bien Nacional', 'IP', 'Estado', 'Periféricos / Notas']
    ws.append([])
    ws.append(headers)
    
    for cell in ws[3]:
        cell.font = font_header
        cell.fill = PatternFill(start_color="1D4ED8", end_color="1D4ED8", fill_type="solid")
        
    for eq in sede.equipos:
        periféricos = f"Mon: {eq.monitor_brand or '-'} | Tec: {eq.teclado_brand or '-'} | Mou: {eq.mouse_brand or '-'}"
        ws.append([eq.id, eq.category, eq.brand, eq.model, eq.serial_number, eq.bien_nacional or 'N/A', eq.ip_address or 'N/A', eq.status, periféricos])
        
    filename = f"inventario_sede_{sede.name.replace(' ', '_')}.xlsx"
    wb.save(filename)
    return send_file(filename, as_attachment=True)

# GESTIÓN DE SEDES
@app.route('/sedes', methods=['GET', 'POST'])
def sedes():
    if request.method == 'POST':
        name = request.form.get('name')
        location = request.form.get('location')
        region = request.form.get('region').strip() if request.form.get('region') else "Sin Región"
        color = request.form.get('color')
        notes = request.form.get('notes')
        if name:
            db.session.add(Sede(name=name, location=location, region=region, color=color, notes=notes))
            db.session.commit()
            generar_excel_movilnet_automatico()
        return redirect(url_for('sedes'))
    
    all_sedes = Sede.query.order_by(Sede.region, Sede.name).all()
    sedes_por_region = {}
    for s in all_sedes:
        raw_reg = s.region.strip() if s.region else "Sin Región"
        key = raw_reg.lower()
        if key not in sedes_por_region:
            sedes_por_region[key] = {'nombre_visible': raw_reg, 'lista': []}
        sedes_por_region[key]['lista'].append(s)
        
    regiones_html = ""
    for key in sorted(sedes_por_region.keys()):
        grupo = sedes_por_region[key]
        region_nombre = grupo['nombre_visible']
        lista_sedes = grupo['lista']
        
        rows = ""
        for s in lista_sedes:
            badge_color = s.color if s.color else "#1D4ED8"
            total_eq = len(s.equipos)
            ops = sum(1 for e in s.equipos if e.status == 'Operativo')
            inops = total_eq - ops
            
            rows += f'''
            <tr>
                <td class="px-6 py-4 text-sm">{s.id}</td>
                <td class="px-6 py-4 text-sm font-medium flex items-center space-x-2">
                    <span class="w-4 h-4 rounded-full inline-block shadow-sm" style="background-color: {badge_color};"></span>
                    <span>{s.name}</span>
                </td>
                <td class="px-6 py-4 text-sm text-gray-600">{s.location or ""}</td>
                <td class="px-6 py-4 text-sm font-bold">
                    <span class="bg-blue-100 text-blue-800 px-2.5 py-1 rounded-full text-xs">Total: {total_eq}</span>
                    <span class="bg-green-100 text-green-800 px-2 py-1 rounded-full text-xs ml-1">Op: {ops}</span>
                    <span class="bg-red-100 text-red-800 px-2 py-1 rounded-full text-xs ml-1">Inop: {inops}</span>
                </td>
                <td class="px-6 py-4 text-sm text-gray-700">{s.notes or '<span class="text-gray-400 italic">Sin observaciones</span>'}</td>
                <td class="px-6 py-4 text-sm space-x-2">
                    <a href="/sedes/export/{s.id}" class="text-emerald-700 hover:underline font-bold text-xs bg-emerald-50 px-2 py-1 rounded border border-emerald-200">📥 Excel Sede</a>
                    <a href="/sedes/editar/{s.id}" class="text-blue-600 hover:underline font-medium text-xs">Editar</a>
                    <a href="/sedes/eliminar/{s.id}" onclick="return confirm('¿Estás seguro de eliminar esta sede?');" class="text-red-600 hover:underline font-medium text-xs">Eliminar</a>
                </td>
            </tr>
            '''
        
        regiones_html += f'''
        <div class="mb-8">
            <h2 class="text-xl font-bold text-white bg-[#1D4ED8] px-4 py-3 rounded-t-lg shadow flex justify-between items-center">
                <span>📍 Región: {region_nombre}</span>
                <span class="text-sm bg-white/20 px-2.5 py-1 rounded-full">{len(lista_sedes)} sedes</span>
            </h2>
            <div class="bg-white shadow rounded-b-lg overflow-hidden border border-gray-200">
                <table class="min-w-full divide-y divide-gray-200">
                    <thead class="bg-gray-50 text-gray-700">
                        <tr>
                            <th class="px-6 py-3 text-left text-xs font-semibold uppercase">ID</th>
                            <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Nombre</th>
                            <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Ubicación</th>
                            <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Equipos</th>
                            <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Observaciones</th>
                            <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Acciones / Descarga</th>
                        </tr>
                    </thead>
                    <tbody class="divide-y divide-gray-200">{rows}</tbody>
                </table>
            </div>
        </div>
        '''
    if not all_sedes: regiones_html = '<div class="bg-white p-6 rounded-lg shadow text-center text-gray-500">No hay sedes registradas.</div>'
    
    content = f"""
    <h1 class="text-2xl font-bold text-[#374151] mb-6">Gestión de Sedes y Reportes Individuales</h1>
    <form method="POST" class="bg-white p-6 rounded-lg shadow mb-8 grid grid-cols-1 md:grid-cols-4 gap-4">
        <div><label class="block text-sm font-medium text-gray-700 mb-1">Nombre Sede</label><input type="text" name="name" required class="w-full border rounded p-2"></div>
        <div><label class="block text-sm font-medium text-gray-700 mb-1">Región</label><input type="text" name="region" placeholder="Capital, etc." class="w-full border rounded p-2"></div>
        <div><label class="block text-sm font-medium text-gray-700 mb-1">Color</label><input type="color" name="color" value="#1D4ED8" class="w-full h-10 border rounded p-1 cursor-pointer"></div>
        <div><label class="block text-sm font-medium text-gray-700 mb-1">Ubicación</label><input type="text" name="location" class="w-full border rounded p-2"></div>
        <div class="md:col-span-4"><label class="block text-sm font-medium text-gray-700 mb-1">Observaciones</label><textarea name="notes" rows="2" class="w-full border rounded p-2"></textarea></div>
        <div class="md:col-span-4 flex justify-end"><button type="submit" class="bg-[#1D4ED8] hover:bg-blue-700 text-white font-semibold px-6 py-2 rounded shadow">Registrar Sede</button></div>
    </form>
    <div class="space-y-6">{regiones_html}</div>
    """
    return render_layout(content)

@app.route('/sedes/editar/<int:id>', methods=['GET', 'POST'])
def editar_sede(id):
    sede = Sede.query.get_or_404(id)
    if request.method == 'POST':
        sede.name = request.form.get('name')
        sede.location = request.form.get('location')
        sede.region = request.form.get('region')
        sede.color = request.form.get('color')
        sede.notes = request.form.get('notes')
        db.session.commit()
        generar_excel_movilnet_automatico()
        return redirect(url_for('sedes'))
    
    content = f"""
    <h1 class="text-2xl font-bold text-[#374151] mb-6">Editar Sede</h1>
    <form method="POST" class="bg-white p-6 rounded-lg shadow mb-8 grid grid-cols-1 md:grid-cols-2 gap-4">
        <div><label class="block text-sm font-medium text-gray-700 mb-1">Nombre</label><input type="text" name="name" value="{sede.name}" required class="w-full border rounded p-2"></div>
        <div><label class="block text-sm font-medium text-gray-700 mb-1">Región</label><input type="text" name="region" value="{sede.region or ''}" class="w-full border rounded p-2"></div>
        <div><label class="block text-sm font-medium text-gray-700 mb-1">Color</label><input type="color" name="color" value="{sede.color or '#1D4ED8'}" class="w-full h-10 border rounded p-1 cursor-pointer"></div>
        <div><label class="block text-sm font-medium text-gray-700 mb-1">Ubicación</label><input type="text" name="location" value="{sede.location or ''}" class="w-full border rounded p-2"></div>
        <div class="md:col-span-2"><label class="block text-sm font-medium text-gray-700 mb-1">Observaciones</label><textarea name="notes" rows="3" class="w-full border rounded p-2">{sede.notes or ''}</textarea></div>
        <div class="md:col-span-2 flex justify-end space-x-3">
            <a href="/sedes" class="bg-gray-500 text-white font-semibold px-6 py-2 rounded shadow">Cancelar</a>
            <button type="submit" class="bg-green-600 text-white font-semibold px-6 py-2 rounded shadow">Actualizar</button>
        </div>
    </form>
    """
    return render_layout(content)

@app.route('/sedes/eliminar/<int:id>')
def eliminar_sede(id):
    db.session.delete(Sede.query.get_or_404(id))
    db.session.commit()
    generar_excel_movilnet_automatico()
    return redirect(url_for('sedes'))

@app.route('/inoperativos')
def inoperativos():
    items = Equipo.query.filter(Equipo.status.in_(['Inoperativo', 'En falla'])).all()
    rows = ""
    for eq in items:
        badge_color = eq.sede.color if eq.sede and eq.sede.color else "#374151"
        rows += f"""
        <tr class="hover:bg-red-50 transition">
            <td class="px-6 py-4 text-sm font-medium text-gray-900">
                <span class="inline-block w-3 h-3 rounded-full mr-1" style="background-color: {badge_color};"></span>
                {eq.sede.name} <span class="text-xs text-gray-500">({eq.sede.region or 'Sin Región'})</span>
            </td>
            <td class="px-6 py-4 text-sm text-gray-700">{eq.category}</td>
            <td class="px-6 py-4 text-sm text-gray-700">{eq.brand} {eq.model}<br><span class="text-xs text-gray-500">SN: {eq.serial_number} | Bien: {eq.bien_nacional or 'N/A'}</span></td>
            <td class="px-6 py-4 text-sm"><span class="px-2 py-1 text-xs font-semibold rounded-full bg-red-100 text-red-800">{eq.status}</span></td>
            <td class="px-6 py-4 text-sm text-gray-600">{eq.notes or ''}</td>
        </tr>
        """
    if not items: rows = '<tr><td colspan="5" class="px-6 py-4 text-center text-gray-500">No hay equipos inoperativos registrados.</td></tr>'

    content = f"""
    <div class="flex justify-between items-center mb-6">
        <h1 class="text-2xl font-bold text-[#374151]">Equipos Inoperativos o en Falla</h1>
        <a href="/export/excel" class="bg-[#8B1E3F] text-white font-semibold px-4 py-2 rounded-lg shadow transition">Descargar Excel</a>
    </div>
    <div class="bg-white shadow-md rounded-lg overflow-hidden border border-gray-200">
        <table class="min-w-full divide-y divide-gray-200">
            <thead class="bg-[#374151] text-white">
                <tr>
                    <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Sede / Región</th>
                    <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Categoría</th>
                    <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Equipo / Serial / Bien</th>
                    <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Estado</th>
                    <th class="px-6 py-3 text-left text-xs font-semibold uppercase">Motivo / Falla</th>
                </tr>
            </thead>
            <tbody class="divide-y divide-gray-200 bg-white">{rows}</tbody>
        </table>
    </div>
    """
    return render_layout(content)

@app.route('/reportes')
def reportes():
    total_equipos = Equipo.query.count()
    total_operativos = Equipo.query.filter_by(status='Operativo').count()
    total_inoperativos = Equipo.query.filter(Equipo.status.in_(['Inoperativo', 'En falla'])).count()
    total_sedes = Sede.query.count()
    
    content = f"""
    <h1 class="text-2xl font-bold text-[#374151] mb-6">Módulo de Reportes Institucionales</h1>
    <div class="grid grid-cols-1 md:grid-cols-2 gap-6 mb-8">
        <div class="bg-white p-6 rounded-lg shadow border-l-4 border-[#8B1E3F]">
            <h2 class="text-lg font-bold text-gray-800 mb-2">📊 Descarga de Reporte General</h2>
            <p class="text-sm text-gray-600 mb-4">Exporta todo el inventario con hojas separadas por equipos operativos, inoperativos y sedes con formato corporativo.</p>
            <a href="/export/excel" class="bg-[#8B1E3F] text-white font-semibold px-4 py-2 rounded shadow inline-block">Descargar Excel Completo</a>
        </div>
        <div class="bg-white p-6 rounded-lg shadow border-l-4 border-[#1D4ED8]">
            <h2 class="text-lg font-bold text-gray-800 mb-2">📈 Resumen Ejecutivo</h2>
            <ul class="text-sm text-gray-600 space-y-2">
                <li>Total de Sedes Registradas: <b>{total_sedes}</b></li>
                <li>Total de Equipos en Inventario: <b>{total_equipos}</b></li>
                <li>Equipos Operativos: <b class="text-green-600">{total_operativos}</b></li>
                <li>Equipos Inoperativos / En Falla: <b class="text-red-600">{total_inoperativos}</b></li>
            </ul>
        </div>
    </div>
    """
    return render_layout(content)

@app.route('/equipos/editar/<int:id>', methods=['GET', 'POST'])
def editar_equipo(id):
    eq = Equipo.query.get_or_404(id)
    if request.method == 'POST':
        eq.sede_id = request.form.get('sede_id')
        eq.category = request.form.get('category')
        eq.brand = request.form.get('brand')
        eq.model = request.form.get('model')
        eq.serial_number = request.form.get('serial_number')
        eq.bien_nacional = request.form.get('bien_nacional')
        eq.ip_address = request.form.get('ip_address')
        eq.status = request.form.get('status')
        
        eq.monitor_brand = request.form.get('monitor_brand')
        eq.monitor_model = request.form.get('monitor_model')
        eq.monitor_serial = request.form.get('monitor_serial')
        eq.monitor_bien = request.form.get('monitor_bien')

        eq.teclado_brand = request.form.get('teclado_brand')
        eq.teclado_model = request.form.get('teclado_model')
        eq.teclado_serial = request.form.get('teclado_serial')
        eq.teclado_bien = request.form.get('teclado_bien')

        eq.mouse_brand = request.form.get('mouse_brand')
        eq.mouse_model = request.form.get('mouse_model')
        eq.mouse_serial = request.form.get('mouse_serial')
        eq.mouse_bien = request.form.get('mouse_bien')

        eq.corneta_brand = request.form.get('corneta_brand')
        eq.corneta_model = request.form.get('corneta_model')
        eq.corneta_serial = request.form.get('corneta_serial')
        eq.corneta_bien = request.form.get('corneta_bien')

        eq.notes = request.form.get('notes')
        db.session.commit()
        generar_excel_movilnet_automatico()
        return redirect(url_for('equipos'))
    
    all_sedes = Sede.query.all()
    sede_options = "".join([f'<option value="{s.id}" {"selected" if s.id == eq.sede_id else ""}>{s.name} ({s.region or "Sin Región"})</option>' for s in all_sedes])
    
    content = f"""
    <h1 class="text-2xl font-bold text-[#374151] mb-6">Editar Equipo y Periféricos</h1>
    <form method="POST" class="bg-white p-6 rounded-lg shadow mb-8 space-y-6">
        <div class="grid grid-cols-1 md:grid-cols-4 gap-4">
            <div><label class="block text-sm font-medium text-gray-700 mb-1">Sede</label><select name="sede_id" required class="w-full border rounded p-2">{sede_options}</select></div>
            <div><label class="block text-sm font-medium text-gray-700 mb-1">Categoría</label><input type="text" name="category" value="{eq.category}" required class="w-full border rounded p-2"></div>
            <div><label class="block text-sm font-medium text-gray-700 mb-1">Marca</label><input type="text" name="brand" value="{eq.brand}" required class="w-full border rounded p-2"></div>
            <div><label class="block text-sm font-medium text-gray-700 mb-1">Modelo</label><input type="text" name="model" value="{eq.model}" required class="w-full border rounded p-2"></div>
            <div><label class="block text-sm font-medium text-gray-700 mb-1">Serial</label><input type="text" name="serial_number" value="{eq.serial_number}" required class="w-full border rounded p-2"></div>
            <div><label class="block text-sm font-medium text-gray-700 mb-1">Bien Nacional</label><input type="text" name="bien_nacional" value="{eq.bien_nacional or ''}" class="w-full border rounded p-2"></div>
            <div><label class="block text-sm font-medium text-gray-700 mb-1">IP</label><input type="text" name="ip_address" value="{eq.ip_address or ''}" class="w-full border rounded p-2"></div>
            <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Estado</label>
                <select name="status" class="w-full border rounded p-2">
                    <option value="Operativo" {"selected" if eq.status == "Operativo" else ""}>Operativo</option>
                    <option value="Inoperativo" {"selected" if eq.status == "Inoperativo" else ""}>Inoperativo</option>
                    <option value="En falla" {"selected" if eq.status == "En falla" else ""}>En falla</option>
                </select>
            </div>
        </div>
        <div class="border-t pt-4">
            <h3 class="text-lg font-bold text-[#8B1E3F] mb-3">Detalle de Periféricos</h3>
            <div class="grid grid-cols-1 md:grid-cols-4 gap-4 bg-gray-50 p-4 rounded-lg border">
                <div><input type="text" name="monitor_brand" value="{eq.monitor_brand or ''}" placeholder="Marca Monitor" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="monitor_model" value="{eq.monitor_model or ''}" placeholder="Modelo Monitor" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="monitor_serial" value="{eq.monitor_serial or ''}" placeholder="Serial Monitor" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="monitor_bien" value="{eq.monitor_bien or ''}" placeholder="Bien Monitor" class="w-full border rounded p-2 bg-white text-sm"></div>

                <div><input type="text" name="teclado_brand" value="{eq.teclado_brand or ''}" placeholder="Marca Teclado" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="teclado_model" value="{eq.teclado_model or ''}" placeholder="Modelo Teclado" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="teclado_serial" value="{eq.teclado_serial or ''}" placeholder="Serial Teclado" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="teclado_bien" value="{eq.teclado_bien or ''}" placeholder="Bien Teclado" class="w-full border rounded p-2 bg-white text-sm"></div>

                <div><input type="text" name="mouse_brand" value="{eq.mouse_brand or ''}" placeholder="Marca Mouse" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="mouse_model" value="{eq.mouse_model or ''}" placeholder="Modelo Mouse" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="mouse_serial" value="{eq.mouse_serial or ''}" placeholder="Serial Mouse" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="mouse_bien" value="{eq.mouse_bien or ''}" placeholder="Bien Mouse" class="w-full border rounded p-2 bg-white text-sm"></div>

                <div><input type="text" name="corneta_brand" value="{eq.corneta_brand or ''}" placeholder="Marca Corneta" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="corneta_model" value="{eq.corneta_model or ''}" placeholder="Modelo Corneta" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="corneta_serial" value="{eq.corneta_serial or ''}" placeholder="Serial Corneta" class="w-full border rounded p-2 bg-white text-sm"></div>
                <div><input type="text" name="corneta_bien" value="{eq.corneta_bien or ''}" placeholder="Bien Corneta" class="w-full border rounded p-2 bg-white text-sm"></div>
            </div>
        </div>
        <div><label class="block text-sm font-medium text-gray-700 mb-1">Notas</label><input type="text" name="notes" value="{eq.notes or ''}" class="w-full border rounded p-2"></div>
        <div class="flex justify-end space-x-2">
            <a href="/equipos" class="bg-gray-500 text-white font-semibold px-6 py-2 rounded shadow">Cancelar</a>
            <button type="submit" class="bg-green-600 text-white font-semibold px-6 py-2 rounded shadow">Actualizar</button>
        </div>
    </form>
    """
    return render_layout(content)

@app.route('/equipos/eliminar/<int:id>')
def eliminar_equipo(id):
    db.session.delete(Equipo.query.get_or_404(id))
    db.session.commit()
    generar_excel_movilnet_automatico()
    return redirect(url_for('equipos'))

@app.route('/export/excel')
def export_excel():
    generar_excel_movilnet_automatico()
    return send_file("inventario_movilnet.xlsx", as_attachment=True)

if __name__ == '__main__':
    app.run(host='0.0.0.0', debug=True, port=5000)