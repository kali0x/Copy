import time
import os
import re
from datetime import datetime

import pyperclip
from openpyxl import Workbook, load_workbook
from googletrans import Translator
import keyboard

# تنظیمات فایل اکسل
EXCEL_PATH = "clipboard_log.xlsx"
SHEET_NAME = "Data"

# راه‌اندازی ترجمه‌گر
translator = Translator()

# ایجاد یا باز کردن فایل اکسل
def get_workbook_and_sheet():
    if os.path.exists(EXCEL_PATH):
        wb = load_workbook(EXCEL_PATH)
        if SHEET_NAME in wb.sheetnames:
            ws = wb[SHEET_NAME]
        else:
            ws = wb.create_sheet(SHEET_NAME)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = SHEET_NAME
        # هدرها
        ws.append(["Text", "Meaning", "Source lang", "Time"])
        wb.save(EXCEL_PATH)
    return wb, ws

# تشخیص فارسی بودن متن
def is_persian(text):
    return bool(re.search(r'[\u0600-\u06FF]', text))

# ترجمه با تشخیص زبان: فارسی -> انگلیسی، غیر فارسی -> فارسی
def smart_translate(text):
    if not text.strip():
        return "", "und"
    try:
        detect = translator.detect(text)
        src = detect.lang or ("fa" if is_persian(text) else "en")
        if src == "fa":
            target = "en"
        else:
            target = "fa"
        res = translator.translate(text, src=src, dest=target)
        return res.text, src
    except Exception:
        # اگر ترجمه خطا داد، خالی برگردان
        return "", "und"

# افزودن رکورد به اکسل
def append_to_excel(original, meaning, src_lang):
    wb, ws = get_workbook_and_sheet()
    ws.append([original, meaning, src_lang, datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    wb.save(EXCEL_PATH)

def main():
    print("Clipboard watcher started.")
    print("Every new copied text will be logged to Excel with translation.")
    print("Hotkey: Ctrl+Shift+T to force log current clipboard.")
    print(f"Excel file: {os.path.abspath(EXCEL_PATH)}")

    last_text = ""
    debounce_ts = 0

    # شرتکات دستی
    def manual_log():
        text = pyperclip.paste()
        if not text.strip():
            print("Clipboard is empty.")
            return
        meaning, src = smart_translate(text)
        append_to_excel(text, meaning, src)
        print(f"Logged (manual): {text[:60]}{'...' if len(text) > 60 else ''}")

    keyboard.add_hotkey("ctrl+shift+t", manual_log)

    while True:
        try:
            text = pyperclip.paste()
            # جلوگیری از ثبت‌های تکراری/لحظه‌ای
            if text != last_text and time.time() - debounce_ts > 0.6:
                if text.strip():
                    meaning, src = smart_translate(text)
                    append_to_excel(text, meaning, src)
                    print(f"Logged: {text[:60]}{'...' if len(text) > 60 else ''} | src={src}")
                    last_text = text
                    debounce_ts = time.time()
            time.sleep(0.3)
        except KeyboardInterrupt:
            print("Stopped.")
            break
        except Exception as e:
            # خطاهای گذرا را نادیده بگیر
            time.sleep(0.5)

if __name__ == "__main__":
    main()
