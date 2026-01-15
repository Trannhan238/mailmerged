import pandas as pd
from docxtpl import DocxTemplate
import os
import datetime

# --- CẤU HÌNH FILE ---
FILE_EXCEL = 'danh sach.xlsx'
FILE_TEMPLATE = 'mau_giay_CN.docx' 
FOLDER_OUTPUT = 'Ket_Qua_Tron_Tin'

def clean_year(val):
    if pd.isna(val): return ""
    if isinstance(val, (datetime.datetime, datetime.date)):
        return str(val.year)
    val_str = str(val).strip()
    if '/' in val_str:
        return val_str.split('/')[-1]
    return val_str[-4:]

def run_merge():
    print("--- Đang đọc file Excel ---")
    try:
        df_tmp = pd.read_excel(FILE_EXCEL, header=None, engine='openpyxl')
        header_idx = 0
        for i, row in df_tmp.iterrows():
            if "STT" in row.values:
                header_idx = i
                break
        df = pd.read_excel(FILE_EXCEL, header=header_idx, engine='openpyxl')
    except Exception as e:
        print(f"Lỗi đọc file: {e}")
        return

    # Làm sạch tên cột
    df.columns = [str(c).strip().replace('\n', ' ').replace('  ', ' ') for c in df.columns]
    
    # --- LỌC RÁC ---
    # Chỉ giữ lại những dòng có cột 'STT' là số, loại bỏ dòng chữ ký/tổng cộng
    df['STT_check'] = pd.to_numeric(df['STT'], errors='coerce')
    df = df.dropna(subset=['STT_check'])
    # ---------------

    cols_to_fill = ['STT', 'Họ tên chủ hộ', 'CCCD chủ hộ', 'Địa chỉ.1']
    for col in cols_to_fill:
        if col in df.columns:
            df[col] = df[col].ffill()

    if not os.path.exists(FOLDER_OUTPUT):
        os.makedirs(FOLDER_OUTPUT)

    print(f"--- Đang bắt đầu trộn {len(df.groupby('STT'))} hộ gia đình ---")
    
    for stt, group in df.groupby('STT'):
        first_row = group.iloc[0]
        
        members_list = []
        for _, row in group.iterrows():
            # Xử lý lấy năm sinh - kiểm tra đúng tên cột của bồ
            year = clean_year(row.get('Ngày tháng năm sinh', ''))
            gender = str(row.get('Giới tính', '')).strip().lower()
            
            y_m = year if gender in ['nam', 'm'] else ''
            y_f = year if gender in ['nữ', 'nu', 'f'] else ''
            
            members_list.append({
                'stt': row.get('STT hộ', ''),
                'name': row.get('Họ và tên chủ hộ và các thành viên', ''),
                'rel': row.get('Quan hệ với chủ hộ', ''),
                'y_m': y_m,
                'y_f': y_f
            })
        
        context = {
            'head_name': str(first_row.get('Họ tên chủ hộ', 'KHONG_TEN')).upper(),
            'head_cccd': first_row.get('CCCD chủ hộ', ''),
            'address': first_row.get('Địa chỉ.1', ''),
            'members': members_list
        }

        try:
            doc = DocxTemplate(FILE_TEMPLATE)
            doc.render(context)
            file_name = f"GCN_{context['head_name']}.docx".replace(" ", "_").replace("/", "-")
            doc.save(os.path.join(FOLDER_OUTPUT, file_name))
            print(f"Thành công: {file_name}")
        except Exception as e:
            print(f"Lỗi render hộ {stt}: {e}")

    print(f"\n--- Xong! Bồ kiểm tra thư mục: {FOLDER_OUTPUT} ---")

if __name__ == "__main__":
    run_merge()