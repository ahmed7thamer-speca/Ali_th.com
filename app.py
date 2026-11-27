from flask import Flask, request, jsonify
import pandas as pd
import os
from datetime import datetime

app = Flask(__name__, static_folder='.', static_url_path='')
DB_FILE = 'College_Rooms_Reservation_DB.xlsx'

@app.route('/')
def home():
    return app.send_static_file('index.html')

@app.route('/api/data', methods=['GET'])
def get_data():
    xls = pd.read_excel(DB_FILE, sheet_name=None)
    # استبدال NaN بـ None لكي لا يسبب خطأ في JSON
    for sheet in xls:
        xls[sheet] = xls[sheet].where(pd.notnull(xls[sheet]), None)
    return jsonify({
        'users': xls['المستخدمين'].to_dict(orient='records'),
        'rooms': xls['الغرف_والمختبرات'].to_dict(orient='records'),
        'requests': xls['الحجوزات'].to_dict(orient='records')
    })

@app.route('/api/requests', methods=['POST'])
def add_request():
    data = request.json
    xls = pd.read_excel(DB_FILE, sheet_name=None)
    req_df = xls['الحجوزات']
    
    new_row = {
        'رقم_الحجز': int(datetime.now().timestamp()),
        'اسم_المستخدم': data.get('userName'),
        'اسم_التدريسي': data.get('teacher'),
        'اسم_الغرفة': data.get('roomName'),
        'عدد_الطلاب': data.get('students'),
        'الغرض_من_الحجز': data.get('purpose'),
        'وقت_البداية': data.get('from'),
        'وقت_النهاية': data.get('to'),
        'حالة_الحجز': 'قيد الانتظار',
        'تاريخ_الطلب': datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    }
    
    req_df = pd.concat([req_df, pd.DataFrame([new_row])], ignore_index=True)
    xls['الحجوزات'] = req_df
    
    with pd.ExcelWriter(DB_FILE, engine='openpyxl') as writer:
        for sheet, df in xls.items():
            df.to_excel(writer, sheet_name=sheet, index=False)
            
    return jsonify({"status": "success", "id": new_row['رقم_الحجز']})

@app.route('/api/requests/update', methods=['POST'])
def update_request():
    data = request.json
    req_id = data.get('id')
    new_status = data.get('status')
    
    xls = pd.read_excel(DB_FILE, sheet_name=None)
    req_df = xls['الحجوزات']
    
    if new_status == 'cancelled':
        req_df = req_df[req_df['رقم_الحجز'] != req_id]
    else:
        status_map = {'approved': 'موافق عليه', 'rejected': 'مرفوض'}
        req_df.loc[req_df['رقم_الحجز'] == req_id, 'حالة_الحجز'] = status_map.get(new_status, new_status)
        
    xls['الحجوزات'] = req_df
    
    with pd.ExcelWriter(DB_FILE, engine='openpyxl') as writer:
        for sheet, df in xls.items():
            df.to_excel(writer, sheet_name=sheet, index=False)
            
    return jsonify({"status": "success"})

@app.route('/api/users', methods=['POST'])
def add_user():
    data = request.json
    xls = pd.read_excel(DB_FILE, sheet_name=None)
    users_df = xls['المستخدمين']
    
    new_user = {
        'معرف_المستخدم': int(datetime.now().timestamp()),
        'الاسم_الثلاثي': data.get('name'),
        'نوع_المستخدم': data.get('role'),
        'اسم_المستخدم': data.get('user'),
        'كلمة_المرور': data.get('pass')
    }
    
    users_df = pd.concat([users_df, pd.DataFrame([new_user])], ignore_index=True)
    xls['المستخدمين'] = users_df
    
    with pd.ExcelWriter(DB_FILE, engine='openpyxl') as writer:
        for sheet, df in xls.items():
            df.to_excel(writer, sheet_name=sheet, index=False)
            
    return jsonify({"status": "success"})

if __name__ == '__main__':
    print("الخادم يعمل الآن! افتح الرابط: http://127.0.0.1:5000")
    app.run(host='0.0.0.0', port=5000)
