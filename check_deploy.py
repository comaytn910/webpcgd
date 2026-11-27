"""Read-only smoke check of the actual Gunicorn entry point and packaged data."""
from pathlib import Path

from flask import Flask
from app import app
from viewer import catalogue


def main():
    if not isinstance(app, Flask):
        raise RuntimeError('app.py must export a Flask application named app.')
    root = Path(__file__).resolve().parent
    for name in ('templates/index.html', 'static/app.js', 'static/style.css'):
        if not (root / name).is_file():
            raise RuntimeError(f'Missing required deploy file: {name}')
    tables = catalogue()
    expected = {f'{g}.M{i}' for g, count in ((0, 7), (1, 7), (2, 10), (3, 9)) for i in range(1, count + 1)}
    missing = expected - {t['code'] for t in tables}
    if missing:
        raise RuntimeError(f'Missing Excel sheets: {sorted(missing)}. Upload outputs/ with the application.')
    with app.test_client() as client:
        for route in ('/healthz', '/', '/static/app.js'):
            response = client.get(route)
            if response.status_code != 200:
                raise RuntimeError(f'{route}: HTTP {response.status_code}')
        sid = next(t['id'] for t in tables if t['code'] == '0.M1')
        response = client.get(f'/api/table/{sid}')
        if response.status_code != 200 or not response.json['rows']:
            raise RuntimeError('0.M1 Excel data could not be read.')
    print(f'Deploy check OK: Flask app:app, 33 forms, {len(tables)} tables, Excel read-only.')


if __name__ == '__main__':
    main()
