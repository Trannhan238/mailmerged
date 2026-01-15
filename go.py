import pandas as pd
from docxtpl import DocxTemplate
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docxcompose.composer import Composer
from docx2pdf import convert
import os
import concurrent.futures
import shutil # "Xe ủi" để xóa thư mục lỗi
import time

# --- CẤU HÌNH ---
FILE_EXCEL = 'CNdanh sach.xlsx'
FILE_TEMPLATE = 'mau_giay_CN.docx'
FOLDER_TEMP = 'Temp_Multi'
FILE_FINAL_WORD = 'CN_TAT_CA_GIAY_CHUNG_NHAN.docx'
FILE_FINAL_PDF = 'CN_TAT_CA_GIAY_CHUNG_NHAN.pdf'

def process_single_household(stt, group):
    try:
        first_row = group.iloc[0]
        num_members = len(group)
        stt_clean = str(stt).split('.')[0]
        
        cccd_raw = str(first_row.get('CCCD chủ hộ', ''))
        cccd_clean = cccd_raw.split('.')[0] if cccd_raw != 'nan' else ''
        
        context = {
            'stt': stt_clean,
            'head_name': str(first_row.get('Họ tên chủ hộ', '')).upper(),
            'head_cccd': cccd_clean, 
            'address': first_row.get('Địa chỉ.1', '')
        }

        doc = Document(FILE_TEMPLATE)
        deleted_count = 0
        for p in list(doc.paragraphs):
            if "{{d}}" in p.text and deleted_count < num_members:
                p._element.getparent().remove(p._element)
                deleted_count += 1
        
        temp_path = os.path.join(FOLDER_TEMP, f"tmp_{stt_clean}.docx")
        doc.save(temp_path)

        tpl = DocxTemplate(temp_path)
        tpl.render(context)
        tpl.save(temp_path)

        final_doc = Document(temp_path)
        target_table = None
        for table in final_doc.tables:
            if len(table.columns) == 7:
                target_table = table
                break
        
        if target_table:
            for i, (_, row) in enumerate(group.iterrows(), 1):
                new_row = target_table.add_row().cells
                new_row[0].text = str(i)
                new_row[1].text = str(row.get('Họ và tên chủ hộ và các thành viên', ''))
                new_row[2].text = "Kinh"
                new_row[3].text = str(row.get('Quan hệ với chủ hộ', ''))
                
                dob = str(row.get('Ngày tháng năm sinh', ''))
                year = str(dob).split('/')[-1] if '/' in str(dob) else str(dob)[-4:]
                year_clean = year.split('.')[0]
                
                gender = str(row.get('Giới tính', '')).strip().lower()
                if gender in ['nam', 'm']:
                    new_row[4].text = year_clean
                else:
                    new_row[5].text = year_clean

                for cell in new_row:
                    for p in cell.paragraphs:
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        for run in p.runs:
                            run.font.name = 'Times New Roman'
                            run.font.size = Pt(11)
        
        final_doc.save(temp_path)
        return stt, temp_path
    except Exception as e:
        return stt, f"LỖI: {e}"

def run_multi_core_project():
    print("--- 1. Đang dọn dẹp và chuẩn bị dữ liệu ---")
    # Nếu thư mục cũ còn tồn tại do lỗi lần trước, xóa nó luôn
    if os.path.exists(FOLDER_TEMP):
        shutil.rmtree(FOLDER_TEMP, ignore_errors=True)
    os.makedirs(FOLDER_TEMP)
    
    # Đọc Excel
    df_tmp = pd.read_excel(FILE_EXCEL, header=None, engine='openpyxl')
    header_idx = 0
    for i, row in df_tmp.iterrows():
        if "STT" in row.values: header_idx = i; break
    df = pd.read_excel(FILE_EXCEL, header=header_idx, engine='openpyxl')
    df.columns = [str(c).strip().replace('\n', ' ') for c in df.columns]
    
    for col in ['STT', 'Họ tên chủ hộ', 'CCCD chủ hộ', 'Địa chỉ.1']:
        if col in df.columns:
            df[col] = df[col].apply(lambda x: pd.NA if str(x).strip() == "" else x).ffill()
    df = df[pd.to_numeric(df['STT'], errors='coerce').notnull()]

    tasks = list(df.groupby('STT'))
    files_to_merge = []

    print(f"--- 2. Đang trộn {len(tasks)} hộ bằng đa nhân ---")
    
    with concurrent.futures.ProcessPoolExecutor() as executor:
        futures = [executor.submit(process_single_household, stt, group) for stt, group in tasks]
        for future in concurrent.futures.as_completed(futures):
            stt, result = future.result()
            if "LỖI" in str(result):
                print(f"Hộ {stt} thất bại: {result}")
            else:
                files_to_merge.append(result)
                print(f"Xong hộ STT {stt}")

    # Sắp xếp lại file
    files_to_merge.sort(key=lambda x: int(os.path.basename(x).split('_')[1].split('.')[0]))

    # --- 3. GỘP FILE MASTER ---
    if files_to_merge:
        print(f"--- 3. Đang gộp {len(files_to_merge)} hộ vào Master Word ---")
        master = Document(files_to_merge[0])
        composer = Composer(master)
        for i in range(1, len(files_to_merge)):
            master.add_page_break()
            composer.append(Document(files_to_merge[i]))
        master.save(FILE_FINAL_WORD)
        
        # Thêm 1 giây nghỉ để Windows kịp nhả file ra
        time.sleep(1)

        print(f"--- 4. Đang xuất PDF ---")
        try:
            convert(FILE_FINAL_WORD, FILE_FINAL_PDF)
        except Exception as e:
            print(f"Lỗi PDF: {e}")

        # --- DỌN DẸP CUỐI CÙNG (Dùng shutil cho chắc chắn) ---
        print(f"--- 5. Đang dọn dẹp file tạm ---")
        try:
            # Nghỉ 1 giây để các tiến trình con thoát hẳn
            time.sleep(1) 
            shutil.rmtree(FOLDER_TEMP, ignore_errors=True)
        except:
            pass
            
        print(f"\n--- HOÀN TẤT RỰC RỠ! ---")

if __name__ == "__main__":
    run_multi_core_project()