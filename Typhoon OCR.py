import os
import re
import time
import pandas as pd
from datetime import datetime
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler
from typhoon_ocr import ocr_document

# ==============================================================================
# 1. การตั้งค่า (Configuration)
# ==============================================================================
os.environ["TYPHOON_OCR_API_KEY"] = "sk-cJEym5E1NZrM3jQuj2KgXmEIf7UZBFhraJfHvJjAPjptWn0w" # <--- วาง API Key ของคุณที่นี่
POPPLER_PATH = r"C:\poppler\Library\bin"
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
    ฟังก์ชันนี้ทำหน้าที่สกัดข้อมูลจาก Invoice *หนึ่ง* ใบ (ไม่มีการแก้ไข)
    """
    data = {'InvoiceNumber': None, 'InvoiceDate': None, 'Items': []}
    
    inv_num_match = re.search(r"เลขที่\s*/\s*No\.?\s*:\s*(\S+)", text, re.IGNORECASE)
    if inv_num_match:
        data['InvoiceNumber'] = inv_num_match.group(1).strip()
    else:
        inv_num_match_alt = re.search(r"(156\d{7}|\[\d{7}|1ห\d{7})", text)
        if inv_num_match_alt:
             data['InvoiceNumber'] = inv_num_match_alt.group(1).strip().replace("[","IV").replace("1ห","IV")

    inv_date_match = re.search(r'(\d{1,2}/\d{2}/\d{4})', text)
    if inv_date_match: data['InvoiceDate'] = inv_date_match.group(1).strip()
        
    print("\n--- [DEBUG] เริ่มค้นหารายการในตาราง ---")
    
    item_code_match = re.search(r"(N-[A-Z\d]+-\d{3}|NA[A-Z\d]{8}|NC[A-Z\d]{8}|N-[A-Z\d]+-[A-Z\d]+-\d{3})", text, re.IGNORECASE)
    found_item_code = item_code_match.group(1).strip().upper() if item_code_match else None
    
    from_match = re.search(r"((?:EGAS|BGAS|HATC)[^:\s]*)", text, re.IGNORECASE)
    found_from = from_match.group(1).upper().replace("-", "-").replace("BGAS","EGAS") if from_match else None
    
    to_match = re.search(r"(OTC|TC|HIROMITSU|TMT|THM)", text, re.IGNORECASE)
    found_to = to_match.group(1).upper().replace("TC","OTC") if to_match else None
    
    amount_pattern = re.compile(r"(\d{1,3}(?:,\d{3})*(?:[.,]\d{2}))")
    found_numbers = [float(num.replace(",", "").replace(".",""))/100 for num in amount_pattern.findall(text)]
    final_amount = max(found_numbers) if found_numbers else 0.0

    print(f"✅ เจอ Item Code: '{found_item_code}'")
    print(f"✅ เจอ From: '{found_from}'")
    print(f"✅ เจอ To: '{found_to}'")
    print(f"✅ ตัดสินใจเลือก Amount: {final_amount}")

    item_data = {
        'ItemNo': '1', 'Description': found_item_code, 'From': found_from, 'To': found_to,
        'Quantity': 1, 'UnitPrice': final_amount, 'Amount': final_amount
    }
    data['Items'].append(item_data)
    return data

def process_multi_invoice_text(full_text):
    """
    ฟังก์ชันใหม่ที่รองรับทั้งไฟล์ที่มี Invoice ใบเดียวและหลายใบ
    โดยจะใช้ชื่อบริษัทภาษาอังกฤษเป็นตัวแบ่ง
    """
    # 1. กำหนด "ตัวแบ่ง" ที่เสถียรที่สุด
    # เราใช้ re.escape เพื่อความปลอดภัยและ IGNORECASE เพื่อความยืดหยุ่น
    separator_text = "<logo>C.N.C. VS TRANSPORT LIMITED PARTNERSHIP</logo>"
    invoice_separator_regex = re.escape(separator_text)

    # 2. ตัดแบ่งข้อความทั้งหมดออกเป็นส่วนๆ ตามตัวแบ่ง
    chunks = re.split(invoice_separator_regex, full_text, flags=re.IGNORECASE)
    
    # 3. กรองและประกอบร่าง Invoice แต่ละใบกลับคืน
    # chunks[0] คือข้อความขยะก่อน Invoice แรก เราจึงเริ่มที่ chunks[1:]
    all_items_to_save = []
    if len(chunks) > 1:
        individual_invoices = chunks[1:]
        print(f"  - พบ {len(individual_invoices)} Invoice ที่อาจเป็นไปได้ในไฟล์นี้")

        for i, chunk in enumerate(individual_invoices, 1):
            # ประกอบร่างกลับ: เอาส่วนหัว (separator) กลับไปติดกับเนื้อหาของมัน
            full_invoice_chunk = separator_text + chunk
            print(f"\n--- กำลังประมวลผล Invoice ใบที่ {i} ---")
            single_invoice_data = parse_single_invoice(full_invoice_chunk)
            
            if single_invoice_data and single_invoice_data.get('Items'):
                print(f" - ✅ พบข้อมูล Invoice No: {single_invoice_data.get('InvoiceNumber')}")
                for item in single_invoice_data['Items']:
                    item['InvoiceNumber'] = single_invoice_data.get('InvoiceNumber')
                    item['InvoiceDate'] = single_invoice_data.get('InvoiceDate')
                    all_items_to_save.append(item)
            else:
                print(f" - ❌ ไม่พบข้อมูลที่สมบูรณ์ในส่วนนี้")
    else:
        # กรณีไฟล์มี Invoice ใบเดียว (หาตัวแบ่งไม่เจอ) ให้ประมวลผลทั้งหมด
        print("  - ไม่พบตัวแบ่งหน้า สันนิษฐานว่าเป็น Invoice เดียว")
        single_invoice_data = parse_single_invoice(full_text)
        if single_invoice_data and single_invoice_data.get('Items'):
             for item in single_invoice_data['Items']:
                    item['InvoiceNumber'] = single_invoice_data.get('InvoiceNumber')
                    item['InvoiceDate'] = single_invoice_data.get('InvoiceDate')
                    all_items_to_save.append(item)

    return all_items_to_save

def append_to_excel(all_items, excel_path):
    """ฟังก์ชันนี้ทำหน้าที่บันทึกข้อมูลลง Excel (ไม่มีการแก้ไข)"""
    # (โค้ดส่วนนี้เหมือนเดิมทุกประการ)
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
# 4. Watchdog เฝ้าดูไฟล์
# ==============================================================================
class PDFHandler(FileSystemEventHandler):
    def on_created(self, event):
        if not event.is_directory and event.src_path.lower().endswith('.pdf'):
            pdf_file = event.src_path
            print(f"\n🚀 พบไฟล์ PDF ใหม่: {os.path.basename(pdf_file)}")
            time.sleep(2)
            
            text = extract_text_with_typhoon(pdf_file)
            if not text: return
            
            # --- [ปรับปรุง] ---
            # เรียกใช้ฟังก์ชันเวอร์ชันใหม่ที่รองรับหลาย Invoice
            all_items = process_multi_invoice_text(text)
            
            append_to_excel(all_items, EXCEL_OUTPUT_FILE)

# --- ส่วน Main ที่ใช้รันโปรแกรม (ไม่มีการแก้ไข) ---
if __name__ == "__main__":
    if not os.path.isdir(PDF_FOLDER_TO_WATCH):
        print(f"Error: โฟลเดอร์ '{PDF_FOLDER_TO_WATCH}' ไม่มีอยู่จริง")
    else:
        print("===== ระบบเฝ้าดูไฟล์ PDF เริ่มทำงาน (เวอร์ชัน Multi-Invoice) =====")
        print(f"📂 โฟลเดอร์ที่กำลังเฝ้าดู: {PDF_FOLDER_TO_WATCH}")
        print(f"📄 ผลลัพธ์จะถูกบันทึกที่: {EXCEL_OUTPUT_FILE}")
        print("กด Ctrl+C เพื่อหยุดการทำงาน\n")
        event_handler = PDFHandler()
        observer = Observer()
        observer.schedule(event_handler, PDF_FOLDER_TO_WATCH, recursive=False)
        observer.start()
        try:
            while True: time.sleep(1)
        except KeyboardInterrupt:
            observer.stop()
        observer.join()
        print("\n===== ระบบหยุดทำงานแล้ว =====")