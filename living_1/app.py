from flask import Flask, render_template, send_from_directory, abort
import pandas as pd
import os

app = Flask(__name__)

# photo 폴더 직접 접근 경로 설정
@app.route('/photo/<path:filename>')
def serve_photo(filename):
    photo_dir = os.path.join(app.root_path, 'photo')
    return send_from_directory(photo_dir, filename)

def get_all_products():
    """DB/output 폴더 안의 CSV 파일들을 읽어 합치는 함수"""
    output_dir = os.path.join(app.root_path, 'DB', 'output')
    ikea_path = os.path.join(output_dir, 'ikea_all_products.csv')
    
    dataframes = []
    
    # CSV 파일 읽기 (인코딩 에러 방어)
    for path in [ikea_path]:
        if os.path.exists(path):
            try:
                df = pd.read_csv(path, encoding='utf-8')
            except UnicodeDecodeError:
                df = pd.read_csv(path, encoding='cp949')
            dataframes.append(df)
            
    if not dataframes:
        return []

    # 데이터 합치기
    df_all = pd.concat(dataframes, ignore_index=True)
    
    # 상품 고유 식별을 위해 index를 id 컬럼으로 부여
    df_all['id'] = df_all.index
    
    # 결측치 처리 (빈 값이 있을 경우 대비)
    df_all = df_all.astype(object).fillna('')
    
    # Jinja2 템플릿에서 쓸 수 있게 딕셔너리 리스트로 변환
    return df_all.to_dict(orient='records')

@app.route('/')
def home():
    products = get_all_products()
    return render_template('index.html', products=products)

@app.route('/product/<int:product_id>')
def detail(product_id):
    products = get_all_products()
    # 해당 id를 가진 상품 찾기
    product = next((p for p in products if p['id'] == product_id), None)
    
    if product is None:
        abort(404) # 상품이 없을 경우 404 에러
        
    return render_template('detail.html', product=product)

if __name__ == '__main__':
    app.run(debug=True, port=5000)