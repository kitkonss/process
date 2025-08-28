import streamlit as st
import pandas as pd
from io import BytesIO
from pathlib import Path
import process

st.set_page_config(page_title="Measure Cleaner", layout="wide")
st.title("CHECK MEASURE Cleaner")

st.markdown("อัพโหลดไฟล์ .xlsx/.xls/.csv/.txt หรือใส่พาธไฟล์ในเครื่องเพื่อทำความสะอาดข้อมูลและดาวน์โหลดผลลัพธ์")

col1, col2 = st.columns([2, 1])

with col1:
    uploaded = st.file_uploader("อัพโหลดไฟล์ (Excel/CSV)", type=["xlsx", "xls", "csv", "txt"])
    local_path = st.text_input("หรือใส่พาธไฟล์ในเครื่อง (เช่น D:\\process\\file.xlsx)")
    use_local = st.checkbox("ใช้พาธในเครื่องแทน (Local path)")

with col2:
    st.write("\n")
    st.write("ตัวเลือก:")
    show_preview = st.checkbox("แสดงตัวอย่างข้อมูล", value=True)

input_df = None
input_filename = None

if uploaded is not None and not use_local:
    input_filename = uploaded.name
    try:
        if input_filename.lower().endswith('.csv') or input_filename.lower().endswith('.txt'):
            input_df = pd.read_csv(uploaded)
        else:
            input_df = pd.read_excel(uploaded)
    except Exception as e:
        st.error(f"อ่านไฟล์ล้มเหลว: {e}")

if use_local and local_path:
    p = Path(local_path)
    if not p.exists():
        st.error(f"ไม่พบไฟล์ที่ระบุ: {local_path}")
    else:
        input_filename = p.name
        try:
            input_df = process.read_input(p)
        except Exception as e:
            st.error(f"อ่านไฟล์ล้มเหลว: {e}")

if input_df is not None:
    st.success(f"อ่านไฟล์สำเร็จ: {input_filename} — {len(input_df)} แถว")
    cleaned = process.clean_dataframe(input_df)
    st.success(f"ข้อมูลหลังทำความสะอาด: {len(cleaned)} แถว")

    if show_preview:
        st.subheader("ตัวอย่างข้อมูล (ก่อน)")
        st.dataframe(input_df.head(50))
        st.subheader("ตัวอย่างข้อมูล (หลัง)")
        st.dataframe(cleaned.head(50))

    # Prepare Excel bytes for download
    towrite = BytesIO()
    try:
        cleaned.to_excel(towrite, index=False, engine='openpyxl')
        towrite.seek(0)
        b = towrite.read()
        st.download_button(label="ดาวน์โหลดไฟล์ผลลัพธ์ (Excel)", data=b, file_name='CHECK_MEASURE_2_CLEANED.xlsx', mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    except Exception as e:
        st.error(f"สร้างไฟล์สำหรับดาวน์โหลดล้มเหลว: {e}")

else:
    st.info("รอการอัพโหลดไฟล์หรือระบุพาธไฟล์ในเครื่อง...")
