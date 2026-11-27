"""Flask viewer reading existing Excel results directly."""
import json
import os
from pathlib import Path
from functools import lru_cache
import zipfile
import xml.etree.ElementTree as ET
from threading import Lock
from excel_tables import normalize, read_table
from flask import Flask, abort, jsonify, render_template, request, send_file

BASE = Path(__file__).resolve().parent
MASTER = 'SO_CAI_TONG_HOP_PCGD_2026_THAI_NGUYEN.xlsx'
REPORTS = ['BAO_CAO_DOI_SOAT_60_QUY_TAC_PCGD_2026.xlsx', 'BAO_CAO_DOI_SOAT_63_QUY_TAC_PCGD_2026.xlsx']
LEVEL_FILES = {
    'MN': ('Mầm non', 'MN.xlsx', 'TONG_HOP_TOAN_TINH_MN_2026.xlsx'),
    'TH': ('Tiểu học', 'TH.xlsx', 'TONG_HOP_TOAN_TINH_TH_2026.xlsx'),
    'THCS': ('THCS', 'THCS.xlsx', 'TONG_HOP_TOAN_TINH_THCS_2026.xlsx'),
    'XMC': ('Xóa mù chữ', 'XMC.xlsx', 'TONG_HOP_TOAN_TINH_XMC_2026.xlsx'),
}
MASTER_ALIASES = dict(zip(
    [f'{group}.M{i}' for group, count in ((0, 7), (1, 7), (2, 10), (3, 9)) for i in range(1, count + 1)],
    ['MN_M1', 'MN_M2', 'MN_M3', 'MN_TK toàn tỉnh', 'MN_M5_TAI_CHINH', 'MN_M6_KHUYT_TAT', 'MN_M7_SO_THEO_DOI',
     'TH_1. TE_TH', 'TH_2. GV_TH', 'TH_3. CSVC_TH', 'TH_4. KQ_TH', 'TH_5. KT_TH', 'TH_6. NGOAI_DI_TH', 'TH_7. NGOAI_DEN_TH',
     'THCS_1. THONG KE TTN', '2. TONG HOP HUY DONG (mau 2.1)', 'THCS_3. THCS (mau 2.2)', 'THCS_4. CSVC', 'THCS_5. Doi ngu GV',
     'THCS_6. KT_THCS', 'THCS_7. NGOAI_DI_THCS', 'THCS_8. NGOAI_DEN_THCS', 'THCS_9. HUY_DONG_15_21', 'THCS_10. HIEU_QUA_18_21',
     '1.Thong ke dat chuan XMC(15-25)', '2.Thong ke dat chuan XMC(15-35)', '3.Thong ke dat chuan XMC(15-60)',
     '4. Hien trang MC muc 1(15-25)', '5. Hien trang MC muc 1(15-35)', '6. Hien trang MC muc 1(15-60)',
     '7. Hien trang MC muc 2(15-25)', '8. Hien trang MC muc 2(15-35)', '9. Hien trang MC muc 2(15-60)']))
app = Flask(__name__)
app.json.ensure_ascii = False
app.config['DATA_DIR'] = str(BASE / 'outputs')
excel_read_lock = Lock()


def data_dir():
    return Path(app.config['DATA_DIR'])


def read_json(name):
    try:
        return json.loads((data_dir() / name).read_text(encoding='utf-8'))
    except (OSError, ValueError):
        return {}


@lru_cache(maxsize=64)
def sheet_names(path, mtime_ns, size):
    with zipfile.ZipFile(path) as archive:
        root = ET.fromstring(archive.read('xl/workbook.xml'))
    return tuple(node.attrib['name'] for node in root.iter() if node.tag.endswith('}sheet'))


def workbook_sheets(filename):
    path = data_dir() / filename
    if not path.is_file():
        return ()
    stat = path.stat()
    return sheet_names(str(path.resolve()), stat.st_mtime_ns, stat.st_size)


def catalogue():
    tabs = []
    summary = read_json('summary_dashboard.json')
    allowed = allowed_files()
    for code, item in summary.get('sheets', {}).items():
        name = item.get('excel_file', f'TONG_HOP_THU_{code}_PCGD_2026.xlsx')
        if name not in allowed:
            continue
        titles = workbook_sheets(name)
        if not titles:
            name = MASTER
            names = workbook_sheets(MASTER)
            title = next((s for s in names if s.strip() in (code, MASTER_ALIASES.get(code))), None)
            titles = (title,) if title else ()
        for title in titles:
            tabs.append(dict(id=len(tabs) + 1, code=code, title=title, filename=name))
    report = next((name for name in REPORTS if (data_dir() / name).is_file()), None)
    if report:
        for title in workbook_sheets(report):
            tabs.append(dict(id=len(tabs) + 1, code='audit', title=title, filename=report))
    for level, (label, *files) in LEVEL_FILES.items():
        name = next((name for name in files if (data_dir() / name).is_file()), None)
        if name:
            for title in workbook_sheets(name):
                if not title.upper().startswith(('NHAP', 'DU PHONG', 'CHUYEN')):
                    tabs.append(dict(id=len(tabs) + 1, code='level:' + level, title=title, filename=name))
    return tabs


def allowed_files():
    result = {MASTER, *REPORTS, 'BO_DATA_TONG_HOP_4_CAP_2026.zip'}
    result.update(name for _, *files in LEVEL_FILES.values() for name in files)
    for item in read_json('summary_dashboard.json').get('sheets', {}).values():
        name = item.get('excel_file', '')
        if name and Path(name).name == name and '/' not in name and '\\' not in name:
            result.add(name)
    return result


@app.get('/')
def index():
    dashboard = read_json('summary_dashboard.json')
    metadata = read_json('last_sync_metadata.json')
    report = next((n for n in REPORTS if (data_dir() / n).is_file()), None)
    tabs = catalogue()
    return render_template('index.html', dashboard=dashboard, metadata=metadata, tabs=tabs,
                           levels={'level:' + key: {'name': value[0]} for key, value in LEVEL_FILES.items()},
                           bundle='BO_DATA_TONG_HOP_4_CAP_2026.zip' if (data_dir() / 'BO_DATA_TONG_HOP_4_CAP_2026.zip').is_file() else None,
                           master=MASTER if (data_dir() / MASTER).is_file() else None, report=report)


@app.get('/api/table/<int:sheet_id>')
def table(sheet_id):
    try:
        page = max(1, int(request.args.get('page', 1)))
        limit = min(200, max(10, int(request.args.get('limit', 50))))
    except ValueError:
        abort(400, description='Trang hoặc số dòng không hợp lệ.')
    query = request.args.get('q', '').strip()[:200]
    query = normalize(query)
    sheet = next((tab for tab in catalogue() if tab['id'] == sheet_id), None)
    if sheet is None:
        abort(404)
    path = data_dir() / sheet['filename']
    stat = path.stat()
    # Avoid concurrent cold reads of a large workbook on small Render instances.
    with excel_read_lock:
        headers, records = read_table(str(path.resolve()), stat.st_mtime_ns, stat.st_size, sheet['title'], sheet['code'])
    if query:
        records = [row for row in records if query in normalize(' '.join(row))]
    total = len(records)
    pages = max(1, (total + limit - 1) // limit)
    page = min(page, pages)
    records = records[(page - 1) * limit:page * limit]
    return jsonify(headers=headers, rows=records, total=total,
                   page=page, pages=pages, filename=sheet['filename'], title=sheet['title'])


@app.get('/download/<path:filename>')
def download(filename):
    if filename not in allowed_files() or not (data_dir() / filename).is_file():
        abort(404)
    return send_file(data_dir() / filename, as_attachment=True, conditional=True)


@app.get('/healthz')
def health():
    count = len(catalogue())
    if not count:
        abort(503, description='Chưa tìm thấy Excel và danh mục biểu trong outputs/.')
    return jsonify(status='ok', tables=count)


@app.errorhandler(503)
def unavailable(error):
    return jsonify(error=error.description), 503


def run_local():
    from waitress import serve
    serve(app, host='127.0.0.1', port=int(os.environ.get('PORT', '8502')), threads=4)
