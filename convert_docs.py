# import os
# import win32com.client
# from pdf2image import convert_from_path

# # Folder where script and DOC files are located
# BASE_DIR = r"C:\Users\User\Desktop\Code for doc to image"
# POPLER_PATH = r"C:\poppler-25.07.0\Library\bin"  # Change this to your Poppler path

# def doc_to_pdf(doc_path, pdf_path):
#     """Convert DOC to PDF using Word COM automation"""
#     word = win32com.client.Dispatch("Word.Application")
#     doc = word.Documents.Open(doc_path)
#     doc.SaveAs(pdf_path, FileFormat=17)  # 17 = wdFormatPDF
#     doc.Close()
#     word.Quit()

# def pdf_to_images(pdf_path, output_dir):
#     """Convert PDF pages to PNG images"""
#     images = convert_from_path(pdf_path, poppler_path=POPLER_PATH)
#     for i, img in enumerate(images, start=1):
#         img_path = os.path.join(output_dir, f"{os.path.splitext(os.path.basename(pdf_path))[0]}_page_{i}.png")
#         img.save(img_path, "PNG")
#         print(f"Saved: {img_path}")

# if __name__ == "__main__":
#     for file in os.listdir(BASE_DIR):
#         if file.lower().endswith(".doc"):
#             doc_path = os.path.join(BASE_DIR, file)
#             pdf_path = os.path.join(BASE_DIR, os.path.splitext(file)[0] + ".pdf")

#             print(f"Converting {file} to PDF...")
#             doc_to_pdf(doc_path, pdf_path)

#             print(f"Converting {pdf_path} to images...")
#             pdf_to_images(pdf_path, BASE_DIR)

#     print("✅ All .doc files converted to images.")




#//////////////////////////////
# import os
# import win32com.client
# from pdf2image import convert_from_path

# # Base folder where your .doc files are located
# BASE_DIR = r"C:\Users\User\Desktop\Code for doc to image"
# POPLER_PATH = r"C:\poppler-25.07.0\Library\bin"  # Change this to your Poppler path

# # Folder where all images will be saved
# OUTPUT_DIR = os.path.join(BASE_DIR, "Converted_Images")
# os.makedirs(OUTPUT_DIR, exist_ok=True)

# def doc_to_pdf(doc_path, pdf_path):
#     """Convert DOC to PDF using Word COM automation"""
#     word = win32com.client.Dispatch("Word.Application")
#     word.Visible = False
#     doc = word.Documents.Open(doc_path)
#     doc.SaveAs(pdf_path, FileFormat=17)  # 17 = wdFormatPDF
#     doc.Close()
#     word.Quit()

# def pdf_to_images(pdf_path, output_dir):
#     """Convert PDF pages to PNG images"""
#     images = convert_from_path(pdf_path, poppler_path=POPLER_PATH)
#     for i, img in enumerate(images, start=1):
#         img_name = f"{os.path.splitext(os.path.basename(pdf_path))[0]}_page_{i}.png"
#         img_path = os.path.join(output_dir, img_name)
#         img.save(img_path, "PNG")
#         print(f"✅ Saved: {img_path}")

# if __name__ == "__main__":
#     for file in os.listdir(BASE_DIR):
#         if file.lower().endswith(".doc"):
#             doc_path = os.path.join(BASE_DIR, file)
#             pdf_path = os.path.join(BASE_DIR, os.path.splitext(file)[0] + ".pdf")

#             print(f"Converting {file} → PDF...")
#             doc_to_pdf(doc_path, pdf_path)

#             print(f"Converting {pdf_path} → images...")
#             pdf_to_images(pdf_path, OUTPUT_DIR)

#             # Remove the temporary PDF
#             if os.path.exists(pdf_path):
#                 os.remove(pdf_path)
#                 print(f"🗑️ Removed temporary PDF: {pdf_path}")

#     print("\n🎉 All .doc files converted to images in:", OUTPUT_DIR)



#//////////////////////////////////////////////////

# import os
# import zipfile
# import tempfile
# import logging
# from uuid import uuid4
# from telegram import Update
# from telegram.ext import Application, CommandHandler, MessageHandler, filters, ContextTypes
# import win32com.client
# from pdf2image import convert_from_path

# # === CONFIG ===
# BOT_TOKEN = "8378553487:AAFL2hK0jS-453mh70lpk9-xR4XJHEqNu7c"
# POPLER_PATH = r"C:\poppler-25.07.0\Library\bin"  # adjust for your system

# logging.basicConfig(level=logging.INFO)

# # --- DOC → PDF ---
# def doc_to_pdf(doc_path, pdf_path):
#     word = win32com.client.Dispatch("Word.Application")
#     word.Visible = False
#     doc = word.Documents.Open(doc_path)
#     doc.SaveAs(pdf_path, FileFormat=17)  # 17 = PDF
#     doc.Close()
#     word.Quit()

# # --- PDF → Images ---
# def pdf_to_images(pdf_path, output_dir):
#     images = convert_from_path(pdf_path, poppler_path=POPLER_PATH)
#     paths = []
#     for i, img in enumerate(images, start=1):
#         img_name = f"{os.path.splitext(os.path.basename(pdf_path))[0]}_page_{i}.png"
#         img_path = os.path.join(output_dir, img_name)
#         img.save(img_path, "PNG")
#         paths.append(img_path)
#     return paths

# # --- ZIP files ---
# def zip_folder(folder_path, zip_path):
#     with zipfile.ZipFile(zip_path, 'w') as zf:
#         for root, _, files in os.walk(folder_path):
#             for file in files:
#                 zf.write(os.path.join(root, file), file)

# # --- Handlers ---
# async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
#     await update.message.reply_text("📄 Send me .doc or .docx files and I’ll return converted images as a ZIP.")

# async def handle_docs(update: Update, context: ContextTypes.DEFAULT_TYPE):
#     file = await update.message.document.get_file()
#     file_name = update.message.document.file_name

#     if not file_name.lower().endswith((".doc", ".docx")):
#         await update.message.reply_text("❌ Please send a .doc or .docx file only.")
#         return

#     # Create temp folder
#     with tempfile.TemporaryDirectory() as tmpdir:
#         doc_path = os.path.join(tmpdir, file_name)
#         pdf_path = os.path.splitext(doc_path)[0] + ".pdf"
#         img_dir = os.path.join(tmpdir, "images")
#         os.makedirs(img_dir, exist_ok=True)

#         # Download doc
#         await file.download_to_drive(doc_path)

#         # Convert doc → pdf → images
#         doc_to_pdf(doc_path, pdf_path)
#         pdf_to_images(pdf_path, img_dir)

#         # Zip result
#         zip_path = os.path.join(tmpdir, f"{uuid4().hex}.zip")
#         zip_folder(img_dir, zip_path)

#         # Send back
#         await update.message.reply_document(open(zip_path, "rb"), filename="converted_images.zip")

#         await update.message.reply_text("✅ Done!")

# # --- Main ---
# def main():
#     app = Application.builder().token(BOT_TOKEN).build()
#     app.add_handler(CommandHandler("start", start))
#     app.add_handler(MessageHandler(filters.Document.ALL, handle_docs))
#     app.run_polling()

# if __name__ == "__main__":
#     main()



# //////////////////////////////////////////////
# ishlavotgan versiya 
# import os
# import tempfile
# import logging
# from telegram import Update
# from telegram.ext import Application, CommandHandler, MessageHandler, filters, ContextTypes
# import win32com.client
# from pdf2image import convert_from_path

# # === CONFIG ===
# BOT_TOKEN = "8378553487:AAFL2hK0jS-453mh70lpk9-xR4XJHEqNu7c"
# POPLER_PATH = r"C:\poppler-25.07.0\Library\bin"  # update for your system

# logging.basicConfig(level=logging.INFO)

# # --- DOC → PDF ---
# def doc_to_pdf(doc_path, pdf_path):
#     word = win32com.client.Dispatch("Word.Application")
#     word.Visible = False
#     doc = word.Documents.Open(doc_path)
#     doc.SaveAs(pdf_path, FileFormat=17)  # 17 = PDF
#     doc.Close()
#     word.Quit()

# # --- PDF → Images ---
# def pdf_to_images(pdf_path, output_dir):
#     images = convert_from_path(pdf_path, poppler_path=POPLER_PATH)
#     paths = []
#     for i, img in enumerate(images, start=1):
#         img_name = f"{os.path.splitext(os.path.basename(pdf_path))[0]}_page_{i}.png"
#         img_path = os.path.join(output_dir, img_name)
#         img.save(img_path, "PNG")
#         paths.append(img_path)
#     return paths

# # --- Handlers ---
# async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
#     await update.message.reply_text("📄 .doc or .docx fayllarni yuboring va men rasm fayl yuboraman.")

# async def handle_docs(update: Update, context: ContextTypes.DEFAULT_TYPE):
#     file = await update.message.document.get_file()
#     file_name = update.message.document.file_name

#     if not file_name.lower().endswith((".doc", ".docx")):
#         await update.message.reply_text("❌ Faqat .doc or .docx fayllar yuboring.")
#         return

#     # Temp folder
#     with tempfile.TemporaryDirectory() as tmpdir:
#         doc_path = os.path.join(tmpdir, file_name)
#         pdf_path = os.path.splitext(doc_path)[0] + ".pdf"
#         img_dir = os.path.join(tmpdir, "images")
#         os.makedirs(img_dir, exist_ok=True)

#         # Download DOC
#         await file.download_to_drive(doc_path)

#         # Convert DOC → PDF → Images
#         doc_to_pdf(doc_path, pdf_path)
#         img_paths = pdf_to_images(pdf_path, img_dir)

#         # Send images one by one
#         for img_path in img_paths:
#             await update.message.reply_photo(open(img_path, "rb"))

#         await update.message.reply_text(f"✅ O'girildi {file_name} to {len(img_paths)} images.")

# # --- Main ---
# def main():
#     app = Application.builder().token(BOT_TOKEN).build()
#     app.add_handler(CommandHandler("start", start))
#     app.add_handler(MessageHandler(filters.Document.ALL, handle_docs))
#     app.run_polling()

# if __name__ == "__main__":
#     main()


#////////////////////////////////////////////////////////////
import os
import tempfile
import logging
import asyncio
from concurrent.futures import ThreadPoolExecutor
from telegram import Update
from telegram.ext import Application, CommandHandler, MessageHandler, filters, ContextTypes
import win32com.client
import pythoncom
from pdf2image import convert_from_path

# === CONFIG ===
BOT_TOKEN = "8378553487:AAFL2hK0jS-453mh70lpk9-xR4XJHEqNu7c"
POPLER_PATH = r"C:\poppler-25.07.0\Library\bin"

logging.basicConfig(level=logging.INFO)

# Thread pool for blocking operations
executor = ThreadPoolExecutor(max_workers=3)

# --- DOC → PDF (Thread-safe version) ---
def doc_to_pdf_threadsafe(doc_path, pdf_path):
    try:
        # Initialize COM for this thread
        pythoncom.CoInitialize()
        
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        
        # Additional settings for better stability
        word.DisplayAlerts = False
        word.ScreenUpdating = False
        
        doc = word.Documents.Open(doc_path)
        doc.SaveAs(pdf_path, FileFormat=17)  # 17 = PDF
        doc.Close()
        word.Quit()
        
        # Uninitialize COM
        pythoncom.CoUninitialize()
        return True
        
    except Exception as e:
        logging.error(f"DOC to PDF conversion failed: {e}")
        # Ensure COM is uninitialized even on error
        try:
            pythoncom.CoUninitialize()
        except:
            pass
        return False

# --- PDF → Images ---
def pdf_to_images_threadsafe(pdf_path, output_dir):
    try:
        images = convert_from_path(pdf_path, poppler_path=POPLER_PATH)
        paths = []
        for i, img in enumerate(images, start=1):
            img_name = f"{os.path.splitext(os.path.basename(pdf_path))[0]}_page_{i}.png"
            img_path = os.path.join(output_dir, img_name)
            img.save(img_path, "PNG")
            paths.append(img_path)
        return paths
    except Exception as e:
        logging.error(f"PDF to images conversion failed: {e}")
        return []

# --- Alternative approach using subprocess (more reliable) ---
def doc_to_pdf_using_libreoffice(doc_path, pdf_path):
    """Alternative method using LibreOffice if available"""
    try:
        import subprocess
        # Convert using LibreOffice headless mode
        result = subprocess.run([
            'soffice', '--headless', '--convert-to', 'pdf', 
            '--outdir', os.path.dirname(pdf_path), doc_path
        ], capture_output=True, text=True, timeout=60)
        
        if result.returncode == 0:
            # LibreOffice creates PDF with same name but .pdf extension
            expected_pdf = os.path.splitext(doc_path)[0] + '.pdf'
            if os.path.exists(expected_pdf):
                if expected_pdf != pdf_path:
                    os.rename(expected_pdf, pdf_path)
                return True
        return False
    except Exception as e:
        logging.error(f"LibreOffice conversion failed: {e}")
        return False

# --- Handlers ---
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("📄 .doc or .docx fayllarni yuboring va men rasm fayl yuboraman.")

async def handle_docs(update: Update, context: ContextTypes.DEFAULT_TYPE):
    file = await update.message.document.get_file()
    file_name = update.message.document.file_name

    if not file_name.lower().endswith((".doc", ".docx")):
        await update.message.reply_text("❌ Faqat .doc or .docx fayllar yuboring.")
        return

    # Send processing message
    processing_msg = await update.message.reply_text("⏳ Fayl qayta ishlanmoqda...")

    try:
        # Temp folder for this specific user
        with tempfile.TemporaryDirectory() as tmpdir:
            doc_path = os.path.join(tmpdir, file_name)
            pdf_path = os.path.splitext(doc_path)[0] + ".pdf"
            img_dir = os.path.join(tmpdir, "images")
            os.makedirs(img_dir, exist_ok=True)

            # Download DOC
            await file.download_to_drive(doc_path)

            # Run conversions in thread pool to avoid blocking
            loop = asyncio.get_event_loop()
            
            # Try Word conversion first
            success = await loop.run_in_executor(
                executor, 
                doc_to_pdf_threadsafe, 
                doc_path, 
                pdf_path
            )
            
            # If Word fails, try LibreOffice as alternative
            if not success:
                await processing_msg.edit_text("⚠️ Word bilan o'girishda xatolik, alternativa sinab ko'ramiz...")
                success = await loop.run_in_executor(
                    executor,
                    doc_to_pdf_using_libreoffice,
                    doc_path,
                    pdf_path
                )
            
            if not success:
                await processing_msg.edit_text("❌ DOC faylni PDF ga o'girishda xatolik. Iltimos, boshqa fayl bilan sinab ko'ring.")
                return

            # Convert PDF → Images
            img_paths = await loop.run_in_executor(
                executor,
                pdf_to_images_threadsafe,
                pdf_path,
                img_dir
            )

            if not img_paths:
                await processing_msg.edit_text("❌ PDF ni rasmlarga o'girishda xatolik.")
                return

            # Delete processing message
            await processing_msg.delete()

            # Send images one by one (with progress for large files)
            total_pages = len(img_paths)
            for i, img_path in enumerate(img_paths, 1):
                await update.message.reply_photo(
                    open(img_path, "rb"),
                    caption=f"📄 Sahifa {i}/{total_pages}" if total_pages > 1 else None
                )

            await update.message.reply_text(f"✅ Muvaffaqiyatli o'girildi! {file_name} → {len(img_paths)} ta rasm")

    except Exception as e:
        logging.error(f"Error processing document: {e}")
        await update.message.reply_text("❌ Faylni qayta ishlashda kutilmagan xatolik yuz berdi.")

# --- Main ---
def main():
    app = Application.builder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_docs))
    
    logging.info("Bot started with COM initialization fix")
    app.run_polling()

if __name__ == "__main__":
    main()