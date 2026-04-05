"""
Flask application — pixel-perfect web replica of the HR Automated Docs desktop app.

Routes
------
GET  /                   → redirect to /attestation
GET  /attestation        → main page, attestation tab active
POST /attestation        → generate attestation (download)
GET  /ordre_mission      → main page, ordre de mission tab active
POST /ordre_mission      → generate ordre de mission (download)
GET  /historique         → main page, historique tab active

AJAX endpoints
--------------
POST /api/load_excel         → load Excel file/URL → return employee list
POST /api/save_company       → persist company data
POST /api/set_reference      → set year_prefix + counter
POST /api/reset_reference    → reset counter to 0
POST /api/clear_history      → clear document history
GET  /static/logo.png        → serve the company logo
GET  /references             → kept for backward compat (redirects to /)
POST /reset_references       → kept for backward compat
"""
import io
import json
import os
import sys
import tempfile
from datetime import datetime
from urllib.parse import quote, urlparse, parse_qs

from flask import (Flask, render_template, request, send_file,
                   redirect, url_for, jsonify)

# ---------------------------------------------------------------------------
# Path setup
# ---------------------------------------------------------------------------

_API_DIR = os.path.dirname(os.path.abspath(__file__))
_ROOT_DIR = os.path.dirname(_API_DIR)
if _API_DIR not in sys.path:
    sys.path.insert(0, _API_DIR)

from template_handler import TemplateHandler
from reference_manager import ReferenceManager
from excel_importer import ExcelImporter
from company_manager import CompanyManager
from document_history import DocumentHistory
from models import Employee, Company, DocumentConfig

# ---------------------------------------------------------------------------
# Flask app
# ---------------------------------------------------------------------------

app = Flask(
    __name__,
    template_folder=os.path.join(_API_DIR, 'templates'),
)
app.secret_key = os.environ.get('SECRET_KEY', 'hr_document_generator_web_secret_2024')
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024

_TMP = tempfile.gettempdir()
_UPLOAD_DIR = os.path.join(_TMP, 'hr_uploads')
os.makedirs(_UPLOAD_DIR, exist_ok=True)

# ---------------------------------------------------------------------------
# Singleton managers  (persist across warm invocations)
# ---------------------------------------------------------------------------

ref_mgr = ReferenceManager()
company_mgr = CompanyManager()
history_mgr = DocumentHistory()
template_handler = TemplateHandler()

# ---------------------------------------------------------------------------
# Cloud URL normalizer — exact copy of desktop normalize_cloud_excel_url()
# ---------------------------------------------------------------------------

def normalize_cloud_excel_url(url: str) -> str:
    u = url.strip()
    if not u:
        return u

    if 'docs.google.com/spreadsheets/d/' in u:
        file_id = u.split('/d/')[1].split('/')[0]
        return f'https://docs.google.com/spreadsheets/d/{file_id}/export?format=xlsx'

    if 'drive.google.com' in u:
        if '/file/d/' in u:
            file_id = u.split('/file/d/')[1].split('/')[0]
            return f'https://drive.google.com/uc?export=download&id={file_id}'
        if 'open?id=' in u:
            file_id = u.split('open?id=')[1].split('&')[0]
            return f'https://drive.google.com/uc?export=download&id={file_id}'
        if 'uc?id=' in u:
            if 'export=download' in u:
                return u
            sep = '&' if '?' in u else '?'
            return f'{u}{sep}export=download'

    if 'dropbox.com' in u:
        if 'dl=0' in u:
            return u.replace('dl=0', 'dl=1')
        if 'dl=1' not in u:
            sep = '&' if '?' in u else '?'
            return f'{u}{sep}dl=1'

    if '1drv.ms' in u or 'onedrive.live.com' in u:
        if 'download=1' not in u:
            return u + ('&' if '?' in u else '?') + 'download=1'
        return u

    if '-my.sharepoint.com' in u and ':x:/g/personal/' in u:
        base_url = u.split('?')[0]
        return base_url + '?download=1&isSPOFile=1&web=1'

    if 'sharepoint.com' in u:
        if 'download=1' not in u:
            u = u + ('&' if '?' in u else '?') + 'download=1'
        for pattern in [':x:/r/', ':u:/r/', ':w:/r/', ':p:/r/']:
            if pattern in u:
                base = u.split(pattern)[0]
                file_path = u.split(pattern)[1].split('?')[0]
                source_url = f"{base}/{file_path}"
                return f"{base}/_layouts/15/download.aspx?SourceUrl={quote(source_url, safe='')}"
        if '/Shared Documents/' in u and '/_layouts/15/download.aspx' not in u:
            base = u.split('/Shared Documents/')[0]
            filename = u.split('/Shared Documents/')[-1].split('?')[0]
            return f"{base}/_layouts/15/download.aspx?SourceUrl={quote(f'{base}/Shared Documents/{filename}', safe='')}"
        return u

    return u


def download_to_temp_excel(url: str) -> str:
    """Download Excel from cloud URL — exact copy of desktop download_to_temp_excel()."""
    import requests

    strategies = [
        {'url': url, 'headers': {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
            'Accept': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        }},
        {'url': url.split('?')[0] + '?download=1&isSPOFile=1', 'headers': {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)',
            'Accept': 'application/octet-stream',
            'Referer': 'https://office.com/',
        }},
        {'url': url, 'headers': {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)',
            'Accept': '*/*',
        }},
        {'url': url.split('?')[0] + '?download=1&web=1', 'headers': {
            'User-Agent': 'Microsoft Excel',
            'Accept': 'application/vnd.ms-excel',
        }},
    ]

    last_error = None
    for idx, strategy in enumerate(strategies):
        try:
            response = requests.get(strategy['url'], stream=True, timeout=30,
                                    headers=strategy['headers'], allow_redirects=True)
            response.raise_for_status()
            content_type = response.headers.get('content-type', '').lower()
            content_length = len(response.content) if response.content else 0

            if 'text/html' in content_type:
                last_error = f"Strategy {idx+1}: HTML response"
                continue

            if content_length > 100:
                with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False,
                                                 dir=_UPLOAD_DIR) as tf:
                    tf.write(response.content)
                    temp_path = tf.name

                with open(temp_path, 'rb') as f:
                    sig = f.read(4)
                if sig.startswith(b'PK'):
                    return temp_path
                else:
                    last_error = f"Strategy {idx+1}: Invalid file signature"
                    try:
                        os.unlink(temp_path)
                    except Exception:
                        pass
                    continue
            else:
                last_error = f"Strategy {idx+1}: Response too small ({content_length} bytes)"
        except Exception as e:
            last_error = f"Strategy {idx+1}: {e}"

    raise ValueError(
        "Impossible de télécharger le fichier Excel.\n"
        "Solutions: téléchargez le fichier localement, utilisez Google Drive (partage public) ou Dropbox.\n"
        f"Détail: {last_error}"
    )


# ---------------------------------------------------------------------------
# Template context helper
# ---------------------------------------------------------------------------

def _ctx(active_tab: str = 'attestation') -> dict:
    """Build the common Jinja2 context passed to main.html."""
    from datetime import timedelta
    company = company_mgr.get_company_data()
    docs = history_mgr.get_all_documents()
    docs_sorted = sorted(docs, key=lambda x: x.get('timestamp', ''), reverse=True)
    today = datetime.now()

    return {
        'active_tab': active_tab,
        'company': company,
        'ref_year': ref_mgr.get_year_prefix(),
        'ref_counter': ref_mgr.get_counter(),
        'ref_next': ref_mgr.get_next_reference(),
        'history': docs_sorted,
        'attestation_count': sum(1 for d in docs if d.get('doc_type') == 'attestation'),
        'mission_count': sum(1 for d in docs if d.get('doc_type') == 'ordre_mission'),
        'now_date': today.strftime('%Y-%m-%d'),
        'week_date': (today + timedelta(days=7)).strftime('%Y-%m-%d'),
    }


# ---------------------------------------------------------------------------
# Document generation helpers
# ---------------------------------------------------------------------------

def _parse_date(s: str, fallback=None):
    if not s:
        return fallback or datetime.now()
    for fmt in ('%Y-%m-%d', '%d/%m/%Y', '%d-%m-%Y'):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            pass
    return fallback or datetime.now()


def _send_docx(buf: io.BytesIO, filename: str):
    buf.seek(0)
    return send_file(
        buf,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    )


# ---------------------------------------------------------------------------
# Static assets
# ---------------------------------------------------------------------------

@app.route('/static/logo.png')
def serve_logo():
    path = os.path.join(_ROOT_DIR, 'templates', 'logo.png')
    if os.path.exists(path):
        return send_file(path, mimetype='image/png')
    return '', 404


# ---------------------------------------------------------------------------
# Main page routes
# ---------------------------------------------------------------------------

@app.route('/')
def index():
    return redirect(url_for('attestation'))


@app.route('/attestation', methods=['GET', 'POST'])
def attestation():
    if request.method == 'POST':
        try:
            # Company data from form
            company = Company(
                name=request.form.get('company_name', ''),
                legal_id=request.form.get('legal_id', ''),
                representative_name=request.form.get('representative', ''),
                address=request.form.get('address', ''),
                city=request.form.get('city', ''),
            )

            # Employee data — single full-name field (matching desktop)
            employee = Employee(
                name=request.form.get('employee_name', '').strip(),
                gender=request.form.get('gender', 'Monsieur'),
                cin=request.form.get('cin', ''),
                cin_place=request.form.get('cin_place', 'Tunis') or 'Tunis',
                cin_date=_parse_date(request.form.get('cin_date', ''), datetime(2020, 1, 1)),
                position=request.form.get('position', ''),
                start_date=_parse_date(request.form.get('start_date', ''), datetime.now()),
            )

            # Reference — user can override year/counter (desktop behaviour)
            year = int(request.form.get('ref_year', ref_mgr.get_year_prefix()))
            counter = int(request.form.get('ref_counter', ref_mgr.get_counter()))
            ref_mgr.set_year_prefix(year)
            ref_mgr.set_counter(counter)
            reference = ref_mgr.generate_reference()

            config = DocumentConfig(employee=employee, company=company,
                                    reference=reference, document_type='attestation')

            buf = template_handler.create_attestation_document(config)

            # Record in history
            safe_name = employee.name.replace(' ', '_').replace('/', '_')
            filename = f"Attestation_{safe_name}_{reference.replace('/', '-')}.docx"
            history_mgr.add_document(reference=reference, doc_type='attestation',
                                     employee_name=employee.name, file_path=filename)

            return _send_docx(buf, filename)

        except Exception as e:
            # Return error as JSON so the JS can show it without page reload
            return jsonify({'error': str(e)}), 400

    return render_template('main.html', **_ctx('attestation'))


@app.route('/ordre_mission', methods=['GET', 'POST'])
def ordre_mission():
    if request.method == 'POST':
        try:
            company = Company(
                name=company_mgr.get_field('name'),
                legal_id=company_mgr.get_field('legal_id'),
                representative_name=company_mgr.get_field('representative_name'),
                address=company_mgr.get_field('address'),
                city=company_mgr.get_field('city'),
            )

            birth_date = _parse_date(request.form.get('birth_date', ''), datetime(1990, 1, 1))
            mission_start = _parse_date(request.form.get('mission_start_date', ''), datetime.now())
            mission_end = _parse_date(request.form.get('mission_end_date', ''), mission_start)

            employee = Employee(
                name=request.form.get('employee_name', '').strip(),
                gender=request.form.get('gender', 'Monsieur'),
                cin=request.form.get('cin', ''),
                cin_place=request.form.get('birth_place', 'Tunis') or 'Tunis',
                cin_date=birth_date,
                position=request.form.get('position', ''),
                start_date=mission_start,
            )

            reference = ref_mgr.generate_reference()

            config = DocumentConfig(employee=employee, company=company,
                                    reference=reference, document_type='ordre_mission')

            buf = template_handler.create_ordre_mission_document(
                config,
                country=request.form.get('country', 'Allemagne'),
                nationality=request.form.get('nationality', ''),
                address=request.form.get('emp_address', ''),
                mission_end_date=mission_end,
            )

            safe_name = employee.name.replace(' ', '_').replace('/', '_')
            filename = f"Ordre_{safe_name}_{reference.replace('/', '-')}.docx"
            history_mgr.add_document(reference=reference, doc_type='ordre_mission',
                                     employee_name=employee.name, file_path=filename)

            return _send_docx(buf, filename)

        except Exception as e:
            return jsonify({'error': str(e)}), 400

    return render_template('main.html', **_ctx('ordre_mission'))


@app.route('/historique')
def historique():
    return render_template('main.html', **_ctx('historique'))


# ---------------------------------------------------------------------------
# Backward-compat legacy routes
# ---------------------------------------------------------------------------

@app.route('/references')
def references():
    return redirect(url_for('index'))


@app.route('/reset_references', methods=['POST'])
def reset_references_legacy():
    ref_mgr.reset_counter()
    return redirect(url_for('index'))


# ---------------------------------------------------------------------------
# AJAX endpoints
# ---------------------------------------------------------------------------

@app.route('/api/load_excel', methods=['POST'])
def api_load_excel():
    """
    Accept a file upload OR a cloud URL.
    Return JSON:
      {
        "status": "ok",
        "id_column": "cin",
        "employees": [{"id": "12345", "data": {...}}, ...]
      }
    The 'data' dict uses the same keys as the desktop fill_from_row mapping.
    """
    importer = ExcelImporter()
    tmp_path = None

    try:
        uploaded = request.files.get('excel_file')
        url = (request.form.get('excel_url') or '').strip()

        if uploaded and uploaded.filename:
            tmp_path = os.path.join(_UPLOAD_DIR, uploaded.filename)
            uploaded.save(tmp_path)
        elif url:
            normalized = normalize_cloud_excel_url(url)
            tmp_path = download_to_temp_excel(normalized)
        else:
            return jsonify({'error': 'Aucun fichier ni URL fourni'}), 400

        if not importer.load_excel(tmp_path):
            return jsonify({'error': 'Impossible de charger le fichier Excel'}), 400

        columns = importer.get_columns()
        rows = importer.get_all_rows()

        # Find ID column (same logic as desktop)
        id_col = None
        for col in columns:
            if col.lower() in ['id', 'employee_id', 'cin']:
                id_col = col
                break

        if not id_col:
            return jsonify({'error': "Aucune colonne 'ID' trouvée. Le fichier doit contenir une colonne 'ID', 'employee_id' ou 'cin'"}), 400

        employees = []
        for row in rows:
            emp_id = str(row.get(id_col, '')).strip()
            if not emp_id:
                continue
            # Normalise keys to lowercase for JS consumption
            normalised = {str(k).lower(): (str(v) if v is not None else '') for k, v in row.items()}
            employees.append({'id': emp_id, 'data': normalised})

        return jsonify({
            'status': 'ok',
            'id_column': id_col,
            'count': len(employees),
            'employees': employees,
        })

    except ValueError as e:
        return jsonify({'error': str(e)}), 400
    except Exception as e:
        return jsonify({'error': f'Erreur: {str(e)}'}), 500
    finally:
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.unlink(tmp_path)
            except Exception:
                pass


@app.route('/api/save_company', methods=['POST'])
def api_save_company():
    data = request.get_json(force=True)
    company_mgr.set_company_data(
        name=data.get('name', ''),
        legal_id=data.get('legal_id', ''),
        representative=data.get('representative_name', ''),
        address=data.get('address', ''),
        city=data.get('city', ''),
    )
    return jsonify({'status': 'ok'})


@app.route('/api/set_reference', methods=['POST'])
def api_set_reference():
    data = request.get_json(force=True)
    ref_mgr.set_year_prefix(int(data.get('year_prefix', ref_mgr.get_year_prefix())))
    ref_mgr.set_counter(int(data.get('counter', ref_mgr.get_counter())))
    return jsonify({'next': ref_mgr.get_next_reference(),
                    'year_prefix': ref_mgr.get_year_prefix(),
                    'counter': ref_mgr.get_counter()})


@app.route('/api/reset_reference', methods=['POST'])
def api_reset_reference():
    ref_mgr.reset_counter()
    return jsonify({'next': ref_mgr.get_next_reference(),
                    'counter': ref_mgr.get_counter()})


@app.route('/api/history')
def api_history():
    filter_type = request.args.get('type', 'all')
    if filter_type == 'attestation':
        docs = history_mgr.get_documents_by_type('attestation')
    elif filter_type == 'ordre_mission':
        docs = history_mgr.get_documents_by_type('ordre_mission')
    else:
        docs = history_mgr.get_all_documents()
    docs_sorted = sorted(docs, key=lambda x: x.get('timestamp', ''), reverse=True)
    return jsonify({'documents': docs_sorted})


@app.route('/api/clear_history', methods=['POST'])
def api_clear_history():
    history_mgr.clear_history()
    return jsonify({'status': 'ok'})


# ---------------------------------------------------------------------------
# Local development entry point
# ---------------------------------------------------------------------------

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)
