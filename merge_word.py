import os
from docx import Document
from docxcompose.composer import Composer
from docx2pdf import convert

def merge_and_convert_to_pdf(input_folder, output_filename):
    # 1. ดึงรายชื่อไฟล์ .docx ทั้งหมดในโฟลเดอร์ (ไม่รวมไฟล์ชั่วคราวที่ขึ้นต้นด้วย ~$ )
    file_list = [
        os.path.join(input_folder, f) 
        for f in os.listdir(input_folder) 
        if f.endswith('.docx') and not f.startswith('~$')
    ]
    
    # เรียงลำดับไฟล์ตามชื่อ (แนะนำให้ตั้งชื่อไฟล์เรียงลำดับไว้ เช่น 01_file.docx, 02_file.docx)
    file_list.sort()
    
    if not file_list:
        print("❌ ไม่พบไฟล์ .docx ในโฟลเดอร์ที่ระบุ")
        return

    print(f"📚 พบไฟล์ Word ทั้งหมด {len(file_list)} ไฟล์ กำลังเริ่มรวมไฟล์...")

    # 2. ใช้ไฟล์แรกเป็นไฟล์หลัก (Master Document) สำหรับคงค่า Format หลักเอาไว้
    master_doc = Document(file_list[0])
    composer = Composer(master_doc)

    # 3. วนลูปเอาไฟล์ที่เหลือมาต่อท้าย
    for file in file_list[1:]:
        print(f"-> กำลังรวมไฟล์: {os.path.basename(file)}")
        doc_to_append = Document(file)
        composer.append(doc_to_append)

    # 4. บันทึกผลลัพธ์เป็นไฟล์ Word รวม
    output_docx = os.path.join(input_folder, f"{output_filename}.docx")
    composer.save(output_docx)
    print(f"🎉 รวมไฟล์ Word สำเร็จ! บันทึกไว้ที่: {output_docx}")
    
    # 5. แปลงไฟล์ Word รวมชิ้นนี้ให้เป็น PDF ทันที
    try:
        print("📄 กำลังแปลงไฟล์รวมเป็น PDF... (กรุณารอสักครู่)")
        output_pdf = os.path.join(input_folder, f"{output_filename}.pdf")
        
        # สั่งแปลงจาก Word เป็น PDF
        convert(output_docx, output_pdf)
        print(f"🚀 สำเร็จเสร็จสิ้น! ได้ไฟล์ PDF รวมแล้วที่: {output_pdf}")
        
    except Exception as e:
        print(f"⚠️ เกิดข้อผิดพลาดในการแปลงไฟล์ PDF: {e}")

# ==========================================================
# วิธีใช้งาน
# ==========================================================
if __name__ == "__main__":
    # 1. ใส่ที่อยู่โฟลเดอร์ที่เก็บไฟล์ Word ทั้งหมดไว้ที่นี่ (ใส่ r ข้างหน้าด้วย)
    TARGET_FOLDER = r"/Users/beamlattapol/Desktop/merge_word/TARGET_FOLDER" 
    
    # 2. ตั้งชื่อไฟล์ผลลัพธ์ที่ต้องการ (จะได้ทั้ง .docx และ .pdf)
    OUTPUT_NAME = "Merged_Document_Final"
    
    # รันฟังก์ชัน
    merge_and_convert_to_pdf(TARGET_FOLDER, OUTPUT_NAME)