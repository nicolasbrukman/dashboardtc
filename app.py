import os, json, sqlite3, uuid
from datetime import datetime
from flask import Flask, request, jsonify, render_template
import openpyxl

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = os.path.join(os.path.dirname(__file__), 'uploads')
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024

DB_PATH = os.path.join(os.path.dirname(__file__), 'data.db')


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
    with get_db() as conn:
        conn.execute('''
            CREATE TABLE IF NOT EXISTS uploads (
                id TEXT PRIMARY KEY,
                filename TEXT NOT NULL,
                uploaded_at TEXT NOT NULL,
                periodo_desde TEXT,
                periodo_hasta TEXT,
                total_usd REAL,
                avg_tc REAL,
                efecto_total REAL,
                n_operaciones INTEGER,
                tc_base REAL,
                moneda_local TEXT,
                data_json TEXT NOT NULL
            )
        ''')


def find_reporte_sheet(wb):
    """Busca la sheet con las columnas esperadas del reporte de tesorería."""
    expected = {'tipo operacion', 'monto moneda extranjera', 'tipo de cambio'}
    for name in wb.sheetnames:
        ws = wb[name]
        row1 = [str(c or '').lower().strip() for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True), [])]
        if expected.issubset(set(row1)):
            return ws
    return None


def parse_tesoreria(filepath, tc_base):
    wb = openpyxl.load_workbook(filepath, data_only=True)

    ws = find_reporte_sheet(wb)
    if ws is None:
        # Try to give a helpful message
        sheet_names = ', '.join(wb.sheetnames)
        raise ValueError(
            f'No se encontró una hoja con el formato de reporte de tesorería. '
            f'Hojas disponibles: {sheet_names}. '
            f'El archivo debe tener columnas: Tipo Operacion, Monto Moneda Extranjera, Tipo De Cambio.'
        )

    rows = list(ws.iter_rows(values_only=True))
    headers = [str(h or '').strip() for h in rows[0]]

    def col(*candidates):
        h = [x.lower() for x in headers]
        for c in candidates:
            for i, x in enumerate(h):
                if c.lower() in x:
                    return i
        return -1

    idx_fecha = col('Fecha')
    idx_tipo = col('Tipo Operacion')
    idx_usd = col('Monto Moneda Extranjera')
    idx_local = col('Monto Moneda Local')
    idx_tc = col('Tipo De Cambio')
    idx_concepto = col('Concepto')
    idx_razon = col('Razon Social')
    idx_moneda = col('Moneda')

    # Scan all tipos to give helpful error
    tipos_encontrados = set()
    for row in rows[1:]:
        if idx_tipo >= 0 and row[idx_tipo]:
            tipos_encontrados.add(str(row[idx_tipo]).strip())

    ops = []
    moneda_local_detectada = None
    for row in rows[1:]:
        if idx_tipo < 0 or not row[idx_tipo]:
            continue
        tipo = str(row[idx_tipo]).strip()
        if tipo != 'CAMBIO_DIVISAS':
            continue

        try:
            fecha = str(row[idx_fecha])[:10] if row[idx_fecha] else None
            usd = abs(float(row[idx_usd] or 0))
            local = abs(float(row[idx_local] or 0))
            tc = float(row[idx_tc] or 0)
            if not fecha or tc == 0 or usd == 0:
                continue

            if moneda_local_detectada is None and idx_moneda >= 0 and row[idx_moneda]:
                # Detectar moneda destino: "Origen: USD / Destino: UYU"
                m = str(row[idx_moneda])
                if 'Destino:' in m:
                    moneda_local_detectada = m.split('Destino:')[-1].strip()

            efecto = (local / tc_base) - usd

            ops.append({
                'fecha': fecha,
                'usd': round(usd, 2),
                'local': round(local, 2),
                'tc': round(tc, 4),
                'efecto': round(efecto, 2),
                'concepto': str(row[idx_concepto] or ''),
                'razon': str(row[idx_razon] or ''),
            })
        except (TypeError, ValueError):
            continue

    if not ops:
        tipos_str = ', '.join(sorted(tipos_encontrados)) or 'ninguno'
        raise ValueError(
            f'Este archivo no contiene operaciones de tipo CAMBIO_DIVISAS. '
            f'Tipos encontrados: {tipos_str}. '
            f'Verificá que estés subiendo el reporte de tesorería correcto (con cambios de divisas del período).'
        )

    ops.sort(key=lambda x: x['fecha'])

    acumulado = 0.0
    for op in ops:
        acumulado += op['efecto']
        op['acumulado'] = round(acumulado, 2)

    total_usd = sum(o['usd'] for o in ops)
    total_local = sum(o['local'] for o in ops)
    avg_tc = total_local / total_usd if total_usd > 0 else 0
    efecto_total = sum(o['efecto'] for o in ops)

    monthly = {}
    for op in ops:
        mes = op['fecha'][:7]
        if mes not in monthly:
            monthly[mes] = {'usd': 0, 'local': 0, 'n': 0, 'efecto': 0}
        monthly[mes]['usd'] += op['usd']
        monthly[mes]['local'] += op['local']
        monthly[mes]['n'] += 1
        monthly[mes]['efecto'] += op['efecto']

    for mes, d in monthly.items():
        d['tc_avg'] = round(d['local'] / d['usd'], 4) if d['usd'] > 0 else 0
        d['usd'] = round(d['usd'], 2)
        d['local'] = round(d['local'], 2)
        d['efecto'] = round(d['efecto'], 2)

    return {
        'ops': ops,
        'monthly': monthly,
        'total_usd': round(total_usd, 2),
        'total_local': round(total_local, 2),
        'avg_tc': round(avg_tc, 4),
        'efecto_total': round(efecto_total, 2),
        'n_operaciones': len(ops),
        'periodo_desde': ops[0]['fecha'],
        'periodo_hasta': ops[-1]['fecha'],
        'tc_base': tc_base,
        'moneda_local': moneda_local_detectada or 'Moneda local',
    }


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/api/upload', methods=['POST'])
def upload():
    if 'file' not in request.files:
        return jsonify({'error': 'No se envió ningún archivo'}), 400
    f = request.files['file']
    if not f.filename.lower().endswith('.xlsx'):
        return jsonify({'error': 'Solo se aceptan archivos .xlsx'}), 400

    try:
        tc_base = float(request.form.get('tc_base', 42))
        if tc_base <= 0:
            raise ValueError
    except (TypeError, ValueError):
        return jsonify({'error': 'TC base inválido'}), 400

    upload_id = str(uuid.uuid4())
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], f'{upload_id}.xlsx')
    f.save(filepath)

    try:
        data = parse_tesoreria(filepath, tc_base)
    except Exception as e:
        os.remove(filepath)
        return jsonify({'error': str(e)}), 422

    with get_db() as conn:
        conn.execute('''
            INSERT INTO uploads
            (id, filename, uploaded_at, periodo_desde, periodo_hasta,
             total_usd, avg_tc, efecto_total, n_operaciones, tc_base, moneda_local, data_json)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', (
            upload_id,
            f.filename,
            datetime.now().isoformat(timespec='seconds'),
            data['periodo_desde'],
            data['periodo_hasta'],
            data['total_usd'],
            data['avg_tc'],
            data['efecto_total'],
            data['n_operaciones'],
            data['tc_base'],
            data['moneda_local'],
            json.dumps(data),
        ))

    return jsonify({'id': upload_id, 'data': data})


@app.route('/api/history')
def history():
    with get_db() as conn:
        rows = conn.execute('''
            SELECT id, filename, uploaded_at, periodo_desde, periodo_hasta,
                   total_usd, avg_tc, efecto_total, n_operaciones, tc_base, moneda_local
            FROM uploads ORDER BY uploaded_at DESC
        ''').fetchall()
    return jsonify([dict(r) for r in rows])


@app.route('/api/upload/<upload_id>')
def get_upload(upload_id):
    with get_db() as conn:
        row = conn.execute('SELECT * FROM uploads WHERE id = ?', (upload_id,)).fetchone()
    if not row:
        return jsonify({'error': 'No encontrado'}), 404
    d = dict(row)
    d['data'] = json.loads(d['data_json'])
    del d['data_json']
    return jsonify(d)


@app.route('/api/upload/<upload_id>', methods=['DELETE'])
def delete_upload(upload_id):
    with get_db() as conn:
        row = conn.execute('SELECT id FROM uploads WHERE id = ?', (upload_id,)).fetchone()
        if not row:
            return jsonify({'error': 'No encontrado'}), 404
        conn.execute('DELETE FROM uploads WHERE id = ?', (upload_id,))

    filepath = os.path.join(app.config['UPLOAD_FOLDER'], f'{upload_id}.xlsx')
    if os.path.exists(filepath):
        os.remove(filepath)

    return jsonify({'ok': True})


if __name__ == '__main__':
    init_db()
    port = int(os.environ.get('PORT', 5050))
    print(f'Dashboard Tesorería corriendo en http://localhost:{port}')
    app.run(host='0.0.0.0', port=port, debug=False)
