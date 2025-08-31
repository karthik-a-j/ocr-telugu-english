import os
import re
import cv2
import time
import threading
import logging
import tkinter as tk
from tkinter import filedialog, messagebox, IntVar, ttk
from docx import Document
from pdf2image import convert_from_path
import pytesseract
from deep_translator import GoogleTranslator, MyMemoryTranslator
from PIL import Image
import numpy as np
import openpyxl

# ---------------- Logging ----------------
logging.basicConfig(filename="translation_debug.log", level=logging.DEBUG)

# ---------------- Global State ----------------
cancel_requested = False

# ---------------- Text Fixing ----------------
def load_corrections_from_excel(file_path="corrections.xlsx"):
    corrections = {}
    try:
        wb = openpyxl.load_workbook(file_path)
        sheet = wb.active
        for row in sheet.iter_rows(min_row=2, values_only=True):  # skip header
            wrong, right = row
            if wrong and right:
                corrections[str(wrong)] = str(right)
    except Exception as e:
        logging.error(f"Failed to load corrections: {e}")
    return corrections

# cache corrections so we don’t reload every time
_CORRECTIONS = load_corrections_from_excel()

def fix_telugu_text(text):
    for wrong, right in _CORRECTIONS.items():
        text = text.replace(wrong, right)
    return text

def reload_corrections():
    global _CORRECTIONS
    _CORRECTIONS = load_corrections_from_excel()
    messagebox.showinfo("Reloaded", "Corrections reloaded from Excel.")

# ---------------- OCR Image Preprocessing ----------------
def preprocess_image(img_path):
    image = cv2.imread(img_path, cv2.IMREAD_GRAYSCALE)
    if image is None:
        return img_path
    _, thresh = cv2.threshold(image, 150, 255, cv2.THRESH_BINARY)
    kernel = np.ones((2, 2), np.uint8)
    processed = cv2.morphologyEx(thresh, cv2.MORPH_CLOSE, kernel)
    processed_path = img_path.replace(".png", "_proc.png")
    cv2.imwrite(processed_path, processed)
    return processed_path

# ---------------- Safe Translation ----------------
def safe_translate_text(text, retries=3, wait=2):
    text = text.strip()
    if not text:
        return ""

    if not re.search(r'[\u0C00-\u0C7F]', text):
        return text

    sentences = re.split(r'(?<=[।.!?])\s+', text)
    chunks, chunk = [], ""
    for sent in sentences:
        if len(chunk) + len(sent) < 4500:
            chunk += sent + " "
        else:
            chunks.append(chunk.strip())
            chunk = sent + " "
    if chunk:
        chunks.append(chunk.strip())

    translated_parts = []
    for c in chunks:
        for attempt in range(retries):
            try:
                translated_parts.append(
                    GoogleTranslator(source='auto', target='en').translate(c)
                )
                break
            except Exception:
                if attempt < retries - 1:
                    time.sleep(wait)
                else:
                    try:
                        translated_parts.append(
                            MyMemoryTranslator(source='auto', target='en').translate(c)
                        )
                    except Exception as e2:
                        translated_parts.append(f"[Translation failed: {e2}]")
    return " ".join(translated_parts).strip()

# ---------------- UI State ----------------
def disable_buttons():
    btn_step1.config(state="disabled")
    btn_step2.config(state="disabled")
    btn_step3.config(state="disabled")
    btn_cancel.config(state="normal")
    btn_reload.config(state="disabled")

def enable_buttons():
    btn_step1.config(state="normal")
    btn_step2.config(state="normal")
    btn_step3.config(state="normal")
    btn_cancel.config(state="disabled")
    btn_reload.config(state="normal")

def update_progress_safe(value, text=""):
    progress_var.set(value)
    progress_bar.update_idletasks()
    percent_label.config(text=f"{value}%")
    time_label.config(text=text)

# ---------------- Step 1: PDF → Telugu DOCX ----------------
def extract_telugu_from_pdf(dpi=400, auto_save=False):
    def run():
        global cancel_requested
        cancel_requested = False
        try:
            pdf_path = filedialog.askopenfilename(filetypes=[("PDF files", "*.pdf")])
            if not pdf_path:
                enable_buttons()
                return

            base_name = os.path.splitext(os.path.basename(pdf_path))[0]
            save_path = os.path.join(os.path.dirname(pdf_path), f"{base_name}_telugu.docx")

            pages = convert_from_path(pdf_path, dpi=dpi)
            doc = Document()
            total_pages = len(pages)

            for idx, page in enumerate(pages):
                if cancel_requested:
                    raise Exception("Cancelled by user")
                img_path = f"temp_page_{idx+1}.png"
                page.save(img_path, "PNG")
                proc_path = preprocess_image(img_path)
                text = pytesseract.image_to_string(Image.open(proc_path), lang="tel+eng")
                doc.add_paragraph(fix_telugu_text(text))
                os.remove(img_path)
                if os.path.exists(proc_path):
                    os.remove(proc_path)
                update_progress_safe(int((idx+1)/total_pages*100),
                                     f"OCR page {idx+1} of {total_pages}")

            doc.save(save_path)
            messagebox.showinfo("Done", f"Telugu DOCX saved at:\n{save_path}")
            update_progress_safe(100, "✅ Completed")
        except Exception as e:
            if "cancelled" in str(e).lower():
                messagebox.showinfo("Cancelled", "Operation cancelled")
            else:
                messagebox.showerror("Error", str(e))
        finally:
            enable_buttons()

    disable_buttons()
    threading.Thread(target=run, daemon=True).start()

# ---------------- Step 2: Telugu DOCX → English DOCX ----------------
def translate_docx_to_english(auto_save=False):
    def run():
        global cancel_requested
        cancel_requested = False
        try:
            docx_path = filedialog.askopenfilename(filetypes=[("Word Document", "*.docx")])
            if not docx_path:
                enable_buttons()
                return

            base_name = os.path.splitext(os.path.basename(docx_path))[0]
            save_path = os.path.join(os.path.dirname(docx_path), f"{base_name}_english.docx")

            input_doc = Document(docx_path)
            output_doc = Document()
            total = len(input_doc.paragraphs)

            for idx, para in enumerate(input_doc.paragraphs):
                if cancel_requested:
                    raise Exception("Cancelled by user")
                text = fix_telugu_text(para.text.strip())
                translated = safe_translate_text(text)
                output_doc.add_paragraph(translated)
                update_progress_safe(int((idx+1)/total*100),
                                     f"Translating paragraph {idx+1} of {total}")

            output_doc.save(save_path)
            messagebox.showinfo("Done", f"English DOCX saved at:\n{save_path}")
            update_progress_safe(100, "✅ Completed")
        except Exception as e:
            if "cancelled" in str(e).lower():
                messagebox.showinfo("Cancelled", "Operation cancelled")
            else:
                messagebox.showerror("Error", str(e))
        finally:
            enable_buttons()

    disable_buttons()
    threading.Thread(target=run, daemon=True).start()

# ---------------- Step 3: PDF → Telugu → English with auto-naming ----------------
def full_convert_pdf_to_english_docx(dpi=400):
    def run():
        global cancel_requested
        cancel_requested = False
        try:
            pdf_path = filedialog.askopenfilename(filetypes=[("PDF files", "*.pdf")])
            if not pdf_path:
                enable_buttons()
                return

            base_name = os.path.splitext(os.path.basename(pdf_path))[0]
            telugu_save_path = os.path.join(os.path.dirname(pdf_path), f"{base_name}_telugu.docx")
            english_save_path = os.path.join(os.path.dirname(pdf_path), f"{base_name}_english.docx")

            # Step 3a: OCR Telugu
            pages = convert_from_path(pdf_path, dpi=dpi)
            telugu_doc = Document()
            total_pages = len(pages)
            for idx, page in enumerate(pages):
                if cancel_requested:
                    raise Exception("Cancelled by user")
                img_path = f"temp_page_{idx+1}.png"
                page.save(img_path, "PNG")
                proc_path = preprocess_image(img_path)
                text = pytesseract.image_to_string(Image.open(proc_path), lang="tel+eng")
                telugu_doc.add_paragraph(fix_telugu_text(text))
                os.remove(img_path)
                if os.path.exists(proc_path):
                    os.remove(proc_path)
                update_progress_safe(int((idx+1)/total_pages*40),
                                     f"OCR page {idx+1} of {total_pages}")

            # Step 3b: Save Telugu DOCX automatically
            telugu_doc.save(telugu_save_path)

            # Step 3c: Translate Telugu → English
            english_doc = Document()
            total_paras = len(telugu_doc.paragraphs)
            for idx, para in enumerate(telugu_doc.paragraphs):
                if cancel_requested:
                    raise Exception("Cancelled by user")
                translated = safe_translate_text(para.text)
                english_doc.add_paragraph(translated)
                update_progress_safe(40 + int((idx+1)/total_paras*60),
                                     f"Translating paragraph {idx+1} of {total_paras}")

            # Step 3d: Save English DOCX automatically
            english_doc.save(english_save_path)
            messagebox.showinfo("Done", f"Files saved:\nTelugu: {telugu_save_path}\nEnglish: {english_save_path}")
            update_progress_safe(100, "✅ Completed")
        except Exception as e:
            if "cancelled" in str(e).lower():
                messagebox.showinfo("Cancelled", "Operation cancelled")
            else:
                messagebox.showerror("Error", str(e))
        finally:
            enable_buttons()

    disable_buttons()
    threading.Thread(target=run, daemon=True).start()

# ---------------- Cancel ----------------
def cancel_operation():
    global cancel_requested
    cancel_requested = True

# ---------------- UI ----------------
root = tk.Tk()
root.title("Telugu PDF → English Translator")
root.geometry("580x520")

label = tk.Label(root, text="📚 Telugu PDF ➔ English DOCX Tool", font=("Helvetica", 16, "bold"))
label.pack(pady=12)

dpi_frame = tk.Frame(root)
dpi_frame.pack(pady=5)
tk.Label(dpi_frame, text="Image DPI for OCR (Recommended 300-500): ", font=("Helvetica", 11)).pack(side=tk.LEFT)
dpi_entry = tk.Entry(dpi_frame, width=6, font=("Helvetica", 11))
dpi_entry.insert(0, "400")
dpi_entry.pack(side=tk.LEFT)

def get_dpi():
    try:
        val = int(dpi_entry.get())
        if val < 50 or val > 1200:
            raise ValueError
        return val
    except:
        messagebox.showwarning("Invalid DPI", "Please enter a valid DPI (50-1200). Using default 400.")
        dpi_entry.delete(0, tk.END)
        dpi_entry.insert(0, "400")
        return 400

btn_step1 = tk.Button(root, text="🗕️ Step 1: Extract Telugu from PDF",
                       command=lambda: extract_telugu_from_pdf(get_dpi()), bg="#3498db", fg="white", width=50, pady=10)
btn_step1.pack(pady=8)

btn_step2 = tk.Button(root, text="🌐 Step 2: Translate Telugu DOCX to English",
                             command=translate_docx_to_english, bg="#2ecc71", fg="white", width=50, pady=10)
btn_step2.pack(pady=8)

btn_step3 = tk.Button(root, text="🔁 Step 3: Full Convert (PDF → Telugu → English)",
                        command=lambda: full_convert_pdf_to_english_docx(get_dpi()), bg="#f39c12", fg="white", width=50, pady=10)
btn_step3.pack(pady=8)

btn_reload = tk.Button(root, text="🔄 Reload Corrections from Excel", command=reload_corrections,
                          bg="#9b59b6", fg="white", width=50, pady=10)
btn_reload.pack(pady=8)

btn_cancel = tk.Button(root, text="❌ Cancel Operation", command=cancel_operation,
                          bg="#e74c3c", fg="white", width=50, pady=10)
btn_cancel.pack(pady=8)

percent_label = tk.Label(root, text="0%", font=("Helvetica", 12))
percent_label.pack()

progress_var = tk.IntVar()
progress_bar = ttk.Progressbar(root, variable=progress_var, maximum=100, length=450)
progress_bar.pack(pady=6)

time_label = tk.Label(root, text="", font=("Helvetica", 11), fg="#555")
time_label.pack()

root.mainloop()
