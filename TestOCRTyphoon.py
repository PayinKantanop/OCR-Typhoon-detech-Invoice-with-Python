import os
from typhoon_ocr import ocr_document

# ------------------- ตั้งค่า -------------------
# 1. ใส่ API Key ของคุณที่คัดลอกมา
os.environ["TYPHOON_OCR_API_KEY"] = "sk-cJEym5E1NZrM3jQuj2KgXmEIf7UZBFhraJfHvJjAPjptWn0w" # <--- วาง API Key ของคุณที่นี่

POPPLER_PATH = r"C:\poppler\Library\bin"
# 2. ระบุตำแหน่งไฟล์รูปภาพ หรือ PDF ของคุณ
file_path = r"D:\pdf-to-extract-text\PDF\invoice.pdf"  # <--- แก้เป็นที่อยู่ไฟล์ของคุณ เช่น "C:/Users/User/Desktop/receipt.png"

# ------------------- เรียกใช้งาน OCR -------------------
try:
    print(f"กำลังประมวลผลไฟล์ PDF: {file_path}")
    
    # เรียกใช้ฟังก์ชัน ocr_document โดยส่งที่อยู่ของ Poppler เข้าไปด้วย
    markdown_output = ocr_document(file_path) # <--- เพิ่มส่วนนี้
    
    # ------------------- แสดงผลลัพธ์ -------------------
    print("\n--- ผลลัพธ์จากการทำ OCR ---")
    print(markdown_output)
    print("--------------------------")

except Exception as e:
    print(f"เกิดข้อผิดพลาด: {e}")
