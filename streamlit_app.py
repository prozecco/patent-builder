import os
import subprocess
import sys
import streamlit as st

st.set_page_config(
    page_title="Python Script Launcher (Portable)", layout="centered"
)

st.title("🛡️ Python Offline Script Launcher")
st.write(
    "ระบบจัดการและรันสคริปต์ Python อัตโนมัติ พร้อมรองรับไฟล์ Input/Output"
)

# กำหนดโฟลเดอร์เก็บสคริปต์
SCRIPTS_DIR = "scripts"
if not os.path.exists(SCRIPTS_DIR):
  os.makedirs(SCRIPTS_DIR)

# 1. ส่วนเลือกสคริปต์จากโฟลเดอร์
st.header("1. เลือกสคริปต์ที่ต้องการใช้งาน")
script_files = [
    f for f in os.listdir(SCRIPTS_DIR) if f.endswith(".py")
]

if not script_files:
  st.warning(
      "ไม่พบไฟล์ .py ในโฟลเดอร์ scripts/ กรุณานำไฟล์สคริปต์มาใส่ไว้ในระบบ"
  )
  selected_script = None
else:
  selected_script = st.selectbox("เลือกสคริปต์:", script_files)

st.divider()

# 2. ส่วนกำหนด Argument สำหรับสคริปต์
st.header("2. กำหนดค่าไฟล์ข้อมูล (Arguments)")

# สร้างฟอร์มรับค่าตามลักษณะคำสั่งที่คุณต้องการ
run_mode = st.radio(
    "เลือกรูปแบบคำสั่ง:",
    [
        (
            "1. dip_patent_offline_processor.py <ledger.txt>"
            " <output.docx>"
        ),
        (
            "2. restore_openxml.py <source.docx> <ledger.txt>"
            " <output.docx>"
        ),
    ],
)

ledger_file = st.file_uploader(
    "อัปโหลดไฟล์ Ledger (.txt)", type=["txt"]
)
output_filename = st.text_input(
    "ชื่อไฟล์ Output ผลลัพธ์:", value="output.docx"
)

source_file = None
if "2." in run_mode:
  source_file = st.file_uploader(
      "อัปโหลดไฟล์ Source ต้นฉบับ (.docx)", type=["docx"]
  )

# 3. ปุ่มสั่งรันการทำงาน
if st.button("🚀 รันสคริปต์ประมวลผล", type="primary"):
  if not selected_script:
    st.error("กรุณาเลือกสคริปต์ก่อนดำเนินการ")
  elif not ledger_file:
    st.error("กรุณาแนบไฟล์ Ledger (.txt)")
  else:
    # สร้างโฟลเดอร์ชั่วคราวสำหรับเก็บไฟล์ทำงาน
    os.makedirs("temp_work", exist_ok=True)

    # 1. บันทึกไฟล์ Ledger ลงเครื่องชั่วคราว
    ledger_path = os.path.join("temp_work", ledger_file.name)
    with open(ledger_path, "wb") as f:
      f.write(ledger_file.getbuffer())

    # 2. กำหนด path ของไฟล์ Output
    out_path = os.path.join("temp_work", output_filename)

    # 3. เตรียมคำสั่งพื้นฐาน
    # ตรวจสอบว่ารันจากไฟล์ .exe หรือไม่ เพื่อหา path ของโฟลเดอร์ปัจจุบัน
    if getattr(sys, "frozen", False):
        base_dir = os.path.dirname(sys.executable)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))

    # ชี้ไปยัง python.exe ที่ฝังมาในโฟลเดอร์
    python_executable = os.path.join(base_dir, "python_embed", "python.exe")

    # เวลาสั่งรัน ให้เปลี่ยนจาก ["python", ...] เป็น:
    cmd = [python_executable, os.path.join(SCRIPTS_DIR, selected_script)]

    # 4. ตรวจสอบเงื่อนไขตามสคริปต์ที่เลือก
    if "restore_openxml" in selected_script:
      if not source_file:
        st.error(
            "กรุณาแนบไฟล์ Source .docx สำหรับสคริปต์ restore_openxml ด้วยครับ"
        )
        st.stop()

      source_path = os.path.join("temp_work", source_file.name)
      with open(source_path, "wb") as f:
        f.write(source_file.getbuffer())

      # คำสั่งสำหรับ restore_openxml.py source.docx ledger.txt output.docx
      cmd.extend([source_path, ledger_path, out_path])
    else:
      # คำสั่งสำหรับ dip_patent_offline_processor.py ledger.txt output.docx
      cmd.extend([ledger_path, out_path])

    # เริ่มรันสคริปต์ผ่าน Subprocess
    with st.spinner("กำลังประมวลผลสคริปต์..."):
      try:
        result = subprocess.run(
            cmd, capture_output=True, text=True, check=True
        )
        st.success("ประมวลผลเสร็จสิ้นเรียบร้อย!")
        if result.stdout:
          st.code(result.stdout)

        # เปิดให้ดาวน์โหลดไฟล์ Output กลับมา
        if os.path.exists(out_path):
          with open(out_path, "rb") as f:
            st.download_button(
                label="📥 ดาวน์โหลดไฟล์ผลลัพธ์ (.docx)",
                data=f,
                file_name=output_filename,
                mime=(
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                ),
            )
      except subprocess.CalledProcessError as e:
        st.error("เกิดข้อผิดพลาดในการรันสคริปต์:")
        st.code(e.stderr)