import os
from flask import Flask, abort, jsonify, render_template, send_from_directory
import pandas as pd

app = Flask(__name__)


@app.route('/photo/<path:filename>')
def serve_photo(filename):
    photo_dir = os.path.join(app.root_path, 'photo')
    return send_from_directory(photo_dir, filename)


def get_all_products():
    """output 폴더 안의 엑셀/CSV 파일 데이터를 읽어오는 함수"""
    base_dir = os.path.join(app.root_path, 'output')

    # 읽어올 파일 목록 (엑셀 및 CSV)
    files_to_check = [
        os.path.join(base_dir, 'ikea_home_fragrance_products.xlsx'),
        os.path.join(base_dir, 'ikea_home_fragrance_products.csv'),
        os.path.join(
            app.root_path, 'DB', 'output', 'ikea_home_fragrance_products.csv'
        ),
    ]

    df = None
    for file_path in files_to_check:
        if os.path.exists(file_path):
            try:
                if file_path.endswith('.xlsx'):
                    df = pd.read_excel(file_path)
                else:
                    try:
                        df = pd.read_csv(file_path, encoding='utf-8')
                    except UnicodeDecodeError:
                        df = pd.read_csv(file_path, encoding='cp949')
                if df is not None and not df.empty:
                    break
            except Exception as e:
                print(f'파일 로드 에러 ({file_path}): {e}')
                continue

    if df is None or df.empty:
        return []

    # 고유 ID 부여
    df['id'] = df.index

    # 결측치(NaN) 빈 문자열로 처리
    df = df.astype(object).fillna('')

    return df.to_dict(orient='records')


@app.route('/')
def home():
    products = get_all_products()
    return render_template('index.html', products=products)


@app.route('/api/products')
def api_products():
    products = get_all_products()
    return jsonify(products)


if __name__ == '__main__':
    app.run(debug=True, port=5000)