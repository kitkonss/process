import pandas as pd
from pathlib import Path
import sys
from datetime import datetime

# --- ตั้งค่า ---
# หากต้องการให้สคริปต์เด้งหน้าต่างให้เลือกไฟล์ ให้ตั้งเป็น None
# ถ้าต้องการข้าม dialog ให้ใส่พาธเป็นสตริงแบบ raw เช่น: r'D:\process\CHECK MEASURE 2.xlsx'
input_file_path = None

# ผลลัพธ์จะถูกสร้างในโฟลเดอร์เดียวกับไฟล์ต้นฉบับ (ตั้งค่าเป็น None ให้กำหนดภายหลัง)
output_file_path = None

# พาธสำรองถ้าไม่มีการเลือกไฟล์ (ใช้เพื่อไม่ให้สคริปต์ค้างเมื่อรันแบบไม่โต้ตอบ)
_FALLBACK_PATH = Path(r'D:\process\CHECK MEASURE 2.xlsx')


# --- ฟังก์ชันช่วยเหลือเล็กน้อย ---
def read_input(path: Path) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix in ['.xls', '.xlsx']:
        return pd.read_excel(path)
    if suffix in ['.csv', '.txt']:
        # พยายามอ่านด้วย utf-8 ก่อน ถ้าไม่สำเร็จ ให้ลอง latin1
        try:
            return pd.read_csv(path, encoding='utf-8')
        except UnicodeDecodeError:
            return pd.read_csv(path, encoding='latin1')
    raise ValueError(f"Unsupported file type: {suffix}")


def clean_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Normalize MEASUREDATE and deduplicate by POINTNUM keeping the latest measurement.

    Returns the cleaned DataFrame.
    """
    # Ensure MEASUREDATE parsed
    if 'MEASUREDATE' in df.columns:
        df['MEASUREDATE'] = pd.to_datetime(df['MEASUREDATE'], errors='coerce')
    # If POINTNUM present, sort and drop duplicates
    if 'POINTNUM' in df.columns and 'MEASUREDATE' in df.columns:
        df_sorted = df.sort_values(by=['POINTNUM', 'MEASUREDATE'], ascending=[True, False])
        df_final = df_sorted.drop_duplicates(subset='POINTNUM', keep='first')
    else:
        df_final = df
    return df_final


def select_file_via_dialog() -> Path | None:
    """Open a file dialog to select the input file. Returns a Path or None if canceled.

    Falls back to console input if tkinter is not available or fails.
    """
    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        # Ensure dialog is on top
        try:
            root.attributes('-topmost', True)
        except Exception:
            pass

        filetypes = [
            ("Excel files", "*.xls *.xlsx"),
            ("CSV / Text files", "*.csv *.txt"),
            ("All files", "*.*"),
        ]
        selected = filedialog.askopenfilename(title="เลือกไฟล์ข้อมูล", filetypes=filetypes, initialdir=str(Path.cwd()))
        root.destroy()
        return Path(selected) if selected else None
    except Exception:
        # Fallback: ask for path in console
        try:
            print("ไม่สามารถเปิด dialog ได้ — กรุณาพิมพ์พาธไฟล์ (หรือกด Enter เพื่อใช้ไฟล์สำรอง): ")
            user_input = input().strip()
            return Path(user_input) if user_input else None
        except Exception:
            return None


# --- เริ่มการประมวลผล ---
def main():
    global output_file_path
    # If input_file_path is not set, open a file-selection dialog (or console fallback)
    if input_file_path is None:
        selected = select_file_via_dialog()
        if selected is None:
            # use fallback if available
            path = _FALLBACK_PATH
            print(f"ใช้ไฟล์สำรอง: {path}")
        else:
            path = selected
    else:
        path = Path(input_file_path)

    if not path.exists():
        print(f"เกิดข้อผิดพลาด: ไม่พบไฟล์ที่ '{path}'")
        return

    # ตั้งชื่อไฟล์ผลลัพธ์ในโฟลเดอร์เดียวกัน
    output_file_path = path.with_name('CHECK_MEASURE_2_CLEANED.xlsx')

    try:
        df = read_input(path)
        print(f"อ่านไฟล์สำเร็จ มีข้อมูลทั้งหมด {len(df)} แถว")

        # แปลงคอลัมน์ 'MEASUREDATE' เป็น datetime (ไม่ล้มเหลวเมื่อมีค่าไม่ถูกต้อง)
        if 'MEASUREDATE' in df.columns:
            df['MEASUREDATE'] = pd.to_datetime(df['MEASUREDATE'], errors='coerce')
        else:
            print("คำเตือน: ไม่มีคอลัมน์ 'MEASUREDATE' ในไฟล์ — จะใช้ลำดับต้นฉบับ")

        # ถ้าไม่มีคอลัมน์ 'POINTNUM' ให้แจ้งและแค่บันทึกข้อมูลที่แปลงแล้ว
        if 'POINTNUM' in df.columns and 'MEASUREDATE' in df.columns:
            df_sorted = df.sort_values(by=['POINTNUM', 'MEASUREDATE'], ascending=[True, False])
            df_final = df_sorted.drop_duplicates(subset='POINTNUM', keep='first')
            print(f"ลบข้อมูลซ้ำซ้อนเรียบร้อย เหลือข้อมูล {len(df_final)} แถว")
        else:
            df_final = df

        # บันทึกเป็น Excel — หากไฟล์ถูกล็อก, สร้างชื่อไฟล์ใหม่โดยต่อเวลากำกับ
        try:
            df_final.to_excel(output_file_path, index=False)
            print(f"สร้างไฟล์ '{output_file_path}' เรียบร้อยแล้ว!")
        except PermissionError:
            ts = datetime.now().strftime('%Y%m%d_%H%M%S')
            alt_path = output_file_path.with_name(f"CHECK_MEASURE_2_CLEANED_{ts}{output_file_path.suffix}")
            try:
                df_final.to_excel(alt_path, index=False)
                print(f"เปลี่ยนชื่อไฟล์แล้ว เนื่องจากไฟล์ต้นทางอาจถูกเปิดอยู่ — สร้างไฟล์ '{alt_path}' เรียบร้อยแล้ว!")
            except Exception as e:
                print(f"บันทึกไฟล์ล้มเหลว: {e}")

    except ValueError as e:
        print(f"เกิดข้อผิดพลาด: {e}")
    except Exception as e:
        print(f"เกิดข้อผิดพลาดที่ไม่คาดคิด: {e}")


if __name__ == '__main__':
    main()