import pandas as pd 
import glob
import logging
import smtplib
import os
from email.message import EmailMessage
from email import encoders
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

os.makedirs('Reports', exist_ok=True)
os.makedirs('Logs', exist_ok = True)
os.makedirs('input_Data', exist_ok = True)

to_day = datetime.today().strftime('%Y-%m-%d')

logging.basicConfig(
    filename=f'Logs/FishmanCode_{to_day}.log',
    level = logging.INFO,
    format = '%(asctime)s - %(levelname)s - %(message)s',
    encoding = 'utf-8'
)



try:
    logging.info('เริ่มต้นการทำงานของโค้ด')
    files = glob.glob(r"C:\Users\User\Downloads\Data Aotomation\final\input_Data\*.xlsx")
    all_df = []
    logging.info('กําลังรวมไฟล์ Excel ทั้งหมดในโฟลเดอร์')
    for file in files:
        df = pd.read_excel(file)
        all_df.append(df)
    
    df = pd.concat(all_df, ignore_index=True)

#____________________________________________________________________
    logging.info('เริ่มต้นการทำความสะอาดข้อมูล')
    df = df.dropna(subset=['ชื่อร้าน'])
    df = df.dropna(subset=['สถานที่ตั้ง'])
    df = df.dropna(subset=['เดือน'])

    df['จำนวน'] = pd.to_numeric(df['จำนวน'],errors='coerce')
    df['จำนวน'] = df['จำนวน'].fillna(0)
    df['หน่วย'] = 'บาท'
    df['เดือน'] = pd.to_datetime(df['เดือน'])
    df['เดือน'] = df['เดือน'].dt.to_period('M')

#____________________________________________________________________
    logging.info('เริ่มต้นการวิเคราะห์ข้อมูล')
    month = df.groupby(['เดือน','ชื่อร้าน'])['จำนวน'].sum().reset_index()
    month['หน่วย'] = 'บาท'

    best_month = df.groupby(df['เดือน'])['จำนวน'].sum().reset_index().sort_values(by='จำนวน',ascending=False)
    best_month['หน่วย'] = 'บาท'
    
    year_total = df['จำนวน'].sum()

#____________________________________________________________________
    logging.info('เริ่มต้นการสร้างรายงาน Excel')

    with pd.ExcelWriter(f'Reports/Report_{to_day}.xlsx') as writer:
        df.to_excel(writer,sheet_name = 'Data',index = False)
        month.to_excel(writer,sheet_name = 'Month_summary',index = False)
        best_month.to_excel(writer,sheet_name = 'Top_month',index = False)
    
        summary_df = pd.DataFrame({
            'ยอดรวมรายปี': [year_total],
            'หน่วย': 'บาท'
        })
    
        summary_df.to_excel(writer,sheet_name = 'Summary',index = False)

#____________________________________________________________________
    logging.info('เริ่มต้นการปรับแต่งรูปแบบของรายงาน Excel')
    def format_header(ws):
        for cell in ws[1]:
            cell.font = Font(
                name = 'Arial',
                bold = True,
                size = 11,
                color='FFFFFF'
            )
            cell.fill = PatternFill(
                fill_type='solid',
                start_color='1F5C8B'
            )
            cell.alignment = Alignment(
                horizontal = 'center',
                vertical= 'center'
            )
        ws.row_dimensions[1].height = 20
        ws.freeze_panes = 'A2'

    filepath = f'Reports/Report_{to_day}.xlsx'
    wb = load_workbook(filepath)

    for sheet_name in wb.sheetnames:
        format_header(wb[sheet_name])
    
    wb.save(filepath)
#_____________________________________________________________________

except FileNotFoundError as e:
    print(f"ไม่พบไฟล์: {e}")
    print("โปรดตรวจสอบว่ามีไฟล์ Excel อยู่่ในโฟลเดอร์ที่กำหนดและลองใหม่อีกครั้ง")
    logging.error(f"ไม่พบไฟล์: {e}") 
    
except PermissionError as e:
    print(f"ไม่สามารถเขียนไฟล์ได้: {e}")
    print("โปรดตรวจสอบว่าไฟล์ที่สร้างขึ้นไม่ได้ถูกเปิดอยู่และลองใหม่อีกครั้ง")
    logging.error(f"ไม่สามารถเขียนไฟล์ได้: {e}")

except Exception as e:
    print(f"เกิดข้อผิดพลาด: {e}")
    print("โค้ดมีข้อผิดพลาดที่ไม่คาดคิด สามารถทักมาถามได้เลยครับ")
    logging.error(f"เกิดข้อผิดพลาด: {e}")

#_____________________________________________________________________
    
    
def send_report(filepath, today):
    try:
        msg = MIMEMultipart()
        msg['subject'] = f'รายงานยอดขายประจำเดือน {today}'
        msg['from'] = 'thegodpic11@gmail.com'
        msg['to'] = 'pkongtoon@gmail.com'
        
        body = f"""
        เรียน คุณสมชาย
        
        รายงานยอดขายประจําเดือน{today} ไพร้อมเเล้วครับ
        กรุณาเปิดไฟล์ข้างล่าง
        
        ขอบคุณครับ
        """
        msg.attach(MIMEText(body,'plain','utf-8'))
        
        with open(filepath, 'rb') as f:
            part = MIMEBase('application', 'octet-stream')
            part.set_payload(f.read())
            encoders.encode_base64(part)
            part.add_header('Content-Disposition', f'attachment; filename={filepath}')
        msg.attach(part)
        
        with smtplib.SMTP_SSL('smtp.gmail.com', 465) as smtp:
            smtp.login('thegodpic11@gmail.com', 'vqfe spcs tfsl agce')
            smtp.send_message(msg)
        logging.info('ส่งอีเมลรายงานสำเร็จ')
    except Exception as e:
        logging.error(f'เกิดข้อผิดพลาดในการส่งอีเมล: {e}')
        print(f'เกิดข้อผิดพลาดในการส่งอีเมล: {e}')
        
send_report(filepath, to_day)
        
        
        
logging.info('เสร็จสิ้นการทำงาน')
print('************************************')
print('              เสร็จสิ้น                 ')
print('************************************')
    