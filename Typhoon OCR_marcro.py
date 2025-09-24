import os
import re
import time
import pandas as pd
from datetime import datetime
from typhoon_ocr import ocr_document

# ==============================================================================
# 1. การตั้งค่า (Configuration)
# ==============================================================================
os.environ["TYPHOON_OCR_API_KEY"] = "sk-cJEym5E1NZrM3jQuj2KgXmEIf7UZBFhraJfHvJjAPjptWn0w"
PDF_FOLDER_TO_WATCH = r"D:\PDF Output"
EXCEL_OUTPUT_FILE = os.path.join(PDF_FOLDER_TO_WATCH, "Master_Invoice_Data.xlsx")

# ==============================================================================
# 2. ฟังก์ชันสกัดข้อมูล (Extractor & Parser)
# ==============================================================================

def extract_text_with_typhoon(pdf_path):
    """แปลง PDF ทั้งหมดเป็นข้อความโดยใช้ Typhoon OCR"""
    try:
        print(f"  - กำลังส่งไฟล์ไปให้ Typhoon OCR ประมวลผล...")
        full_text = ocr_document(pdf_path)
        print("  - อ่านข้อความด้วย Typhoon OCR สำเร็จ")
        return full_text
    except Exception as e:
        print(f"เกิดข้อผิดพลาดในการเรียกใช้ Typhoon OCR: {e}")
        return None

def parse_single_invoice(text):
    """
    [ปรับปรุงใหม่] ฟังก์ชันสกัดข้อมูลโดยใช้เทคนิค "ไล่ล่าหาคีย์เวิร์ด" ที่เรียบง่าย
    """
    # --- 1. กำหนดค่าเริ่มต้นทั้งหมดให้เป็น None ---
    invoice_number = None
    invoice_date = None
    item_code = None
    found_from = None
    found_to = None
    final_amount = 0.0

    # --- 2. สกัดข้อมูลแต่ละส่วน ---

    # Invoice Number (ใช้ตรรกะเดิมที่ทำงานได้ดี)
    inv_num_match = re.search(r"(?:เลขที|เลขที่)\s*/\s*No\.?\s*:\s*([A-Z\d]+)", text, re.IGNORECASE)
    if inv_num_match:
        invoice_number = inv_num_match.group(1).strip()
    else:
        inv_num_match_alt = re.search(r"(IV\d{7}|156\d{7}|\[\d{7}|1ห\d{7})", text, re.IGNORECASE)
        if inv_num_match_alt:
            invoice_number = inv_num_match_alt.group(1).strip().upper().replace("[","IV").replace("1ห","IV")

    # Invoice Date (ใช้ตรรกะเดิม)
    inv_date_match = re.search(r'(\d{1,2}/\d{2}/\d{4})', text)
    if inv_date_match:
        invoice_date = inv_date_match.group(1).strip()

    # Item Code (ใช้ตรรกะเดิม)
    item_code_match = re.search(r"(N-[A-Z\d]+-\d{3}|NA[A-Z\d]{8}|NC[A-Z\d]{8}|N-[A-Z\d]+-[A-Z\d]+-\d{3})", text, re.IGNORECASE)
    if item_code_match:
        item_code = item_code_match.group(1).strip().upper()

    # --- [ส่วนแก้ไขหลัก] ไล่ล่าหาคีย์เวิร์ดของ "From" และ "To" โดยตรง ---
    
    # "From": หาคีย์เวิร์ดทั้งหมดที่เข้าข่าย แล้วเลือกเอาตัวแรกที่เจอ
    from_pattern = r"\b(MMTH|EGAS|BIGAS|BGAS|TMT|OTC|HATC)\b"
    from_matches = re.findall(from_pattern, text, re.IGNORECASE)
    if from_matches:
        # โดยส่วนใหญ่ค่า From มักจะมาก่อน
        first_match = from_matches[0]
        found_from = first_match.upper().replace("BGAS", "EGAS").replace("BIGAS", "EGAS")

    # "To": หาคีย์เวิร์ดทั้งหมดที่เข้าข่าย แล้วเลือกเอาตัวสุดท้ายที่เจอ
    to_pattern = r"\b(TAKATSU\s*MFG|OTC|TC|HIROMITSU|TMT|THM|CNC\s*VS|EGAS-C|CNC\s*V8|BGAS-C)\b"
    to_matches = re.findall(to_pattern, text, re.IGNORECASE)
    if to_matches:
        # ค่า To มักจะอยู่ท้ายๆ หรือเป็นตัวที่สอง
        last_match = to_matches[-1]
        found_to = last_match.upper().replace("TC","OTC").replace("CNC V8","CNC VS").replace("BGAS-C","EGAS-C")

    # Amount (ใช้ตรรกะเดิม)
    amount_pattern = re.compile(r"(\d{1,3}(?:,\d{3})*(?:[.,]\d{2}))")
    found_numbers = [float(num.replace(",", "").replace(".",""))/100 for num in amount_pattern.findall(text)]
    if found_numbers:
        final_amount = max(found_numbers)

    # --- 3. รวบรวมข้อมูลทั้งหมด ---
    items_list = []
    item_data = {
        'ItemNo': '1',
        'Description': item_code,
        'From': found_from,
        'To': found_to,
        'Quantity': 1,
        'UnitPrice': final_amount,
        'Amount': final_amount
    }
    items_list.append(item_data)

    return {'InvoiceNumber': invoice_number, 'InvoiceDate': invoice_date, 'Items': items_list}


def process_multi_invoice_text(full_text):
    """
    ฟังก์ชันที่รองรับ Invoice หลายใบในไฟล์เดียว (ใช้โค้ดเดิม)
    """
    separator_text = "<logo>C.N.C. VS TRANSPORT LIMITED PARTNERSHIP</logo>"
    invoice_separator_regex = re.escape(separator_text)
    chunks = re.split(invoice_separator_regex, full_text, flags=re.IGNORECASE)
    all_items_to_save = []
    
    # ตรวจสอบว่ามีการแบ่งหน้าหรือไม่
    invoice_chunks = chunks[1:] if len(chunks) > 1 else [full_text]
    
    if len(chunks) <= 1:
        print("  - ไม่พบตัวแบ่งหน้า สันนิษฐานว่าเป็น Invoice เดียว")

    for i, chunk in enumerate(invoice_chunks, 1):
        # ประกอบร่างกลับในกรณีที่มีการแบ่งหน้า
        full_invoice_chunk = (separator_text + chunk) if len(chunks) > 1 else chunk
        
        single_invoice_data = parse_single_invoice(full_invoice_chunk)
        
        if single_invoice_data and single_invoice_data.get('Items'):
            for item in single_invoice_data['Items']:
                item['InvoiceNumber'] = single_invoice_data.get('InvoiceNumber')
                item['InvoiceDate'] = single_invoice_data.get('InvoiceDate')
                all_items_to_save.append(item)
                
    return all_items_to_save


def append_to_excel(all_items, excel_path):
    """ฟังก์ชันบันทึกข้อมูลลง Excel (ใช้โค้ดเดิม)"""
    if not all_items:
        print(" - ไม่พบรายการสินค้าที่สมบูรณ์ในไฟล์นี้ จะไม่ทำการบันทึก")
        return
    rows_to_add = [{'Invoice Number': item.get('InvoiceNumber'), 'Invoice Date': item.get('InvoiceDate'),
                    'Item No': item.get('ItemNo'), 'Description': item.get('Description'),
                    'From': item.get('From'), 'To': item.get('To'), 'Quantity': item.get('Quantity'),
                    'Unit Price': item.get('UnitPrice'), 'Amount': item.get('Amount'),
                    'Timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                    'Status':"Pending"} for item in all_items]
    df_new = pd.DataFrame(rows_to_add)
    try:
        if not os.path.exists(excel_path):
            df_new.to_excel(excel_path, index=False)
        else:
            df_existing = pd.read_excel(excel_path)
            df_combined = pd.concat([df_existing, df_new], ignore_index=True)
            df_combined.to_excel(excel_path, index=False)
        print(f"✅ บันทึกข้อมูลรวม {len(df_new)} รายการลง Excel สำเร็จ")
    except Exception as e:
        print(f"เกิดข้อผิดพลาดในการเขียนไฟล์ Excel: {e}")


# ==============================================================================
# 4. ฟังก์ชันหลัก (Main Function) - (ใช้โค้ดเดิม)
# ==============================================================================
def process_all_pdfs_in_folder(folder_path, excel_path):
    """
    ฟังก์ชันหลักที่จะค้นหาไฟล์ PDF ทั้งหมดในโฟลเดอร์และประมวลผลทีละไฟล์
    """
    print("===== เริ่มการประมวลผลไฟล์ PDF ทั้งหมดในโฟลเดอร์ =====")
    print(f"📂 กำลังสแกนโฟลเดอร์: {folder_path}")
    try:
        all_files = os.listdir(folder_path)
        pdf_files = [f for f in all_files if f.lower().endswith('.pdf')]
    except FileNotFoundError:
        print(f"!! ข้อผิดพลาด: ไม่พบโฟลเดอร์ '{folder_path}'")
        return
    if not pdf_files:
        print(" - ไม่พบไฟล์ PDF ในโฟลเดอร์นี้")
        return
    print(f" - พบไฟล์ PDF ทั้งหมด {len(pdf_files)} ไฟล์ที่จะประมวลผล")
    for filename in pdf_files:
        full_pdf_path = os.path.join(folder_path, filename)
        print(f"\n🚀 กำลังประมวลผลไฟล์: {filename}")
        text = extract_text_with_typhoon(full_pdf_path)
        if not text:
            print(f" - ข้ามไฟล์ {filename} เนื่องจากเกิดข้อผิดพลาดในการอ่าน OCR หรือไฟล์ว่างเปล่า")
            continue
        all_items = process_multi_invoice_text(text)
        append_to_excel(all_items, excel_path)
    print("\n===== ✅ การประมวลผลไฟล์ทั้งหมดเสร็จสิ้น =====")

# --- ส่วน Main ที่ใช้รันโปรแกรม ---
if __name__ == "__main__":
    process_all_pdfs_in_folder(PDF_FOLDER_TO_WATCH, EXCEL_OUTPUT_FILE)