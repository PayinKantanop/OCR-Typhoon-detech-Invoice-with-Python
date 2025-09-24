import os
import shutil
from datetime import datetime

# --- 1. การตั้งค่า (เหมือนเดิม) ---
PDF_SOURCE_FOLDER = r"D:\PDF Output"
SUCCESS_FOLDER = r"D:\PDF Output\Sucess Extract OCR"

# --- 2. ฟังก์ชันหลัก ---

def move_all_pdf_files():
    """
    ย้ายไฟล์ .pdf ทั้งหมดจากโฟลเดอร์ต้นทางไปยังโฟลเดอร์สำเร็จ
    พร้อมทั้งจัดการไฟล์ที่ชื่อซ้ำโดยอัตโนมัติ
    """
    print("===== เริ่มกระบวนการย้ายไฟล์ PDF ทั้งหมด (เวอร์ชันจัดการไฟล์ซ้ำ) =====")

    if not os.path.exists(SUCCESS_FOLDER):
        print(f" - สร้างโฟลเดอร์ใหม่: {SUCCESS_FOLDER}")
        os.makedirs(SUCCESS_FOLDER)

    try:
        all_files = os.listdir(PDF_SOURCE_FOLDER)
        pdf_files = [f for f in all_files if f.lower().endswith('.pdf')]
    except FileNotFoundError:
        print(f"!! ข้อผิดพลาด: ไม่พบโฟลเดอร์ต้นทาง '{PDF_SOURCE_FOLDER}'")
        return

    if not pdf_files:
        print(" - ไม่พบไฟล์ PDF ในโฟลเดอร์ต้นทางที่จะย้าย")
        print("======================================================")
        return

    print(f" - พบไฟล์ PDF ทั้งหมด {len(pdf_files)} ไฟล์ที่จะย้าย")
    files_moved_count = 0

    for filename in pdf_files:
        source_path = os.path.join(PDF_SOURCE_FOLDER, filename)
        destination_path = os.path.join(SUCCESS_FOLDER, filename)

        # --- [ส่วนที่ปรับปรุงใหม่] ตรวจสอบไฟล์ซ้ำ ---
        if os.path.exists(destination_path):
            print(f"⚠️ พบไฟล์ชื่อซ้ำ: {filename}")
            # แยกชื่อไฟล์และนามสกุลออกจากกัน
            file_name_part, file_extension = os.path.splitext(filename)
            
            # สร้าง Timestamp ปัจจุบันในรูปแบบ YYYYMMDD_HHMMSS
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            
            # สร้างชื่อไฟล์ใหม่
            new_filename = f"{file_name_part}_{timestamp}{file_extension}"
            destination_path = os.path.join(SUCCESS_FOLDER, new_filename)
            print(f"   -> จะเปลี่ยนชื่อเป็น: {new_filename}")
        # --- [จบส่วนที่ปรับปรุง] ---

        try:
            print(f"🚀 กำลังย้าย: {filename}")
            shutil.move(source_path, destination_path)
            files_moved_count += 1
        except Exception as e:
            print(f"!! เกิดข้อผิดพลาดขณะย้ายไฟล์ {filename}: {e}")

    print(f"\n - ย้ายไฟล์สำเร็จทั้งหมด {files_moved_count} ไฟล์")
    print("===== ✅ กระบวนการย้ายไฟล์เสร็จสิ้น =====")


# --- 3. ส่วนที่ใช้รันโปรแกรม ---
if __name__ == "__main__":
    move_all_pdf_files()