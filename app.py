import pandas as pd
import os
from flask import Flask, render_template, jsonify
from flask_sqlalchemy import SQLAlchemy

app = Flask(__name__)
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///service_catalog.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
db = SQLAlchemy(app)

class ServiceItem(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    code = db.Column(db.String(50), index=True)
    name = db.Column(db.String(500))
    category = db.Column(db.String(200))
    price = db.Column(db.Float)
    unit = db.Column(db.String(100))
    fee = db.Column(db.String(5))
    rights = db.Column(db.String(50))
    start_date = db.Column(db.String(50))

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/services')
def get_services():
    return jsonify([{
        'code': s.code, 'name': s.name, 'category': s.category,
        'price': s.price, 'unit': s.unit, 'fee': s.fee,
        'rights': s.rights, 'start_date': s.start_date
    } for s in ServiceItem.query.all()])

def import_data():
    with app.app_context():
        db.create_all()
        if ServiceItem.query.count() == 0:
            # --- 1. นำเข้าไฟล์เดิม (data.xlsx) ---
            try:
                df1 = pd.read_excel('data.xlsx - Sheet1.csv', engine='openpyxl')
                for _, row in df1.iterrows():
                    code = str(row.iloc[2]).strip()
                    if not code or code.upper().startswith('EP') or code == 'nan': continue
                    
                    db.session.add(ServiceItem(
                        code=code,
                        name=str(row.iloc[3]),
                        category=str(row.iloc[0]),
                        price=float(row.iloc[4]) if pd.notnull(row.iloc[4]) else 0.0,
                        unit=str(row.iloc[5]) if pd.notnull(row.iloc[5]) else '-',
                        fee='Y' if str(row.iloc[9]) == '/' else 'N',
                        rights='-', # ไฟล์แรกไม่มีสิทธิ์
                        start_date=str(row.iloc[6]) if pd.notnull(row.iloc[6]) else '-'
                    ))
                print("✅ นำเข้าไฟล์ที่ 1 สำเร็จ!")
            except Exception as e:
                print(f"❌ Error ไฟล์ 1: {e}")

            # --- 2. นำเข้าไฟล์ใหม่ (รูปแบบ .xlsx) ---
            try:
                # แก้ชื่อไฟล์ให้เป็น .xlsx ตามไฟล์จริงที่คุณมี
                file2 = 'บริการอื่นๆ ที่ยังไม่จัดหมวดหมู่.xlsx' 
                
                # 🌟 โหมด Enterprise: ใช้ engine='openpyxl' สำหรับอ่านไฟล์ Excel รุ่นใหม่
                df2 = pd.read_excel(file2, engine='openpyxl')
                print("✅ อ่านไฟล์ .xlsx สำเร็จ!")
                    
                df2 = df2.fillna('') # จัดการค่าว่างให้ปลอดภัย ไม่ล่ม
                
                for _, row in df2.iterrows():
                    code = str(row.get('รหัส', '')).strip()
                    if not code or code.upper().startswith('EP') or code == 'nan': continue
                    
                    try:
                        price_str = str(row.get('ราคา', '0')).replace(',', '')
                        price = float(price_str) if price_str else 0.0
                    except: price = 0.0
                    
                    db.session.add(ServiceItem(
                        code=code,
                        name=str(row.get('ชื่อบริการ', '')).strip(),
                        category="บริการอื่นๆ",
                        price=price,
                        unit=str(row.get('หน่วย', '-')).strip() or '-',
                        fee='Y' if str(row.get('FEE', 'N')).strip().upper() in ['Y', '/'] else 'N',
                        rights=str(row.get('สิทธิ์', '-')).strip() or '-',
                        start_date=str(row.get('วันที่เริ่ม', '-')).strip() or '-'
                    ))
                print("✅ นำเข้าข้อมูลไฟล์ .xlsx เข้า Database สำเร็จ!")
            except Exception as e:
                print(f"❌ Error ไฟล์ .xlsx: {e}")
                print("💡 คำแนะนำ: อย่าลืมพิมพ์ python3 -m pip install openpyxl ใน Terminal นะครับ")

            db.session.commit()
            print("🎉 รวมข้อมูลเสร็จสิ้น! พร้อมใช้งานระดับ Enterprise")

            # เพิ่มโค้ดนี้ไว้ในฟังก์ชัน import_data ก่อนส่วนที่ 3
            df_temp = pd.read_csv('TMT_Drug.csv', encoding='utf-8')
            print("หัวคอลัมน์ที่แท้จริงคือ:", list(df_temp.columns))

            # --- 3. นำเข้าไฟล์ TMT (หัวตารางตรงเป๊ะ) ---
            try:
                # โหลดไฟล์ด้วยชื่อคอลัมน์ที่ถูกต้อง
                df = pd.read_csv('TMT_Drug.csv', encoding='utf-8')
                
                rows_to_insert = []
                for _, row in df.iterrows():
                    # ดึงข้อมูลโดยใช้ชื่อคอลัมน์ที่ตรวจสอบแล้ว
                    code = str(row['TPUCODE']).strip()
                    if not code or code.lower() == 'nan': continue
                    
                    rows_to_insert.append({
                        'code': code,
                        'name': str(row['FSN']).strip(),        # ใช้ FSN ตามชื่อคอลัมน์
                        'category': "ยา TMT",
                        'price': 0.0,
                        'unit': str(row['DispUnit']).strip(),   # ใช้ DispUnit ตามชื่อคอลัมน์
                        'fee': 'N',
                        'rights': '-',
                        'start_date': '-'
                    })
                
                db.session.bulk_insert_mappings(ServiceItem, rows_to_insert)
                db.session.commit()
                print("✅ นำเข้าข้อมูลยา TMT (ตรงตามชื่อคอลัมน์) สำเร็จ!")
                
            except Exception as e:
                print(f"❌ Error ส่วนที่ 3: {e}")
                    

if __name__ == '__main__':
    import_data()
    app.run(debug=True, port=5000)