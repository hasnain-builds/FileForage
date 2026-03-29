from flask import Flask, render_template, request, send_file
from PIL import Image
from fpdf import FPDF
from docx2pdf import convert as docx_to_pdf
from pdf2docx import Converter as PdfToDocxConverter
import PyPDF2
import pythoncom
import os
from werkzeug.utils import secure_filename

app = Flask(__name__)

UPLOAD_FOLDER = "uploads"
if not os.path.exists(UPLOAD_FOLDER):
    os.makedirs(UPLOAD_FOLDER)

app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER


# Fix for docx2pdf (Windows COM)
def safe_docx_to_pdf(input_path, output_path):
    pythoncom.CoInitialize()
    docx_to_pdf(input_path, output_path)
    pythoncom.CoUninitialize()


@app.route("/")
def home():
    return render_template("index.html")


@app.route("/convert", methods=["POST"])
def convert_file():
    if "file" not in request.files:
        return "No file uploaded!"

    file = request.files["file"]
    if file.filename == "":
        return "No selected file!"

    # Secure filename
    filename = secure_filename(file.filename)

    input_path = os.path.join(app.config["UPLOAD_FOLDER"], filename)
    file.save(input_path)

    name, ext = os.path.splitext(filename)
    conversion_type = request.form["conversion_type"]

    output_path = os.path.join(app.config["UPLOAD_FOLDER"], f"{name}_converted")

    try:
        # 🔹 Word → PDF
        if conversion_type == "word_to_pdf":
            output_path += ".pdf"
            safe_docx_to_pdf(input_path, output_path)

        # 🔹 PDF → Word
        elif conversion_type == "pdf_to_word":
            output_path += ".docx"
            cv = PdfToDocxConverter(input_path)
            cv.convert(output_path, start=0, end=None)
            cv.close()

        # 🔹 Image → PDF
        elif conversion_type == "image_to_pdf":
            output_path += ".pdf"
            image = Image.open(input_path).convert("RGB")
            pdf = FPDF()
            pdf.add_page()
            pdf.image(input_path, x=10, y=10, w=pdf.w - 20)
            pdf.output(output_path)

            # 🔹 PDF → Text
        elif conversion_type == "pdf_to_text":
            output_path += ".txt"
            with open(input_path, "rb") as pdf_file:
                reader = PyPDF2.PdfReader(pdf_file)
                with open(output_path, "w", encoding="utf-8") as txt_file:
                    for page in reader.pages:
                        text = page.extract_text()
                        if text:
                            txt_file.write(text + "\n")

        # 🔹 TXT → PDF
        elif conversion_type == "txt_to_pdf":
            output_path += ".pdf"
            pdf = FPDF()
            pdf.add_page()
            pdf.add_font("DejaVu", "", "DejaVuSans.ttf", uni=True)
            pdf.set_font("DejaVu", size=12)

            with open(input_path, "r", encoding="utf-8", errors="ignore") as file:
                for line in file:
                    pdf.multi_cell(0, 10, line.strip())

            pdf.output(output_path)

        # 🔹 JPG → PNG
        elif conversion_type == "jpg_to_png":
            output_path += ".png"
            img = Image.open(input_path)
            img.save(output_path, "PNG")

        # 🔹 PNG → JPG
        elif conversion_type == "png_to_jpg":
            output_path += ".jpg"
            img = Image.open(input_path).convert("RGB")
            img.save(output_path, "JPEG")

        else:
            return "Invalid conversion type!"

        return send_file(output_path, as_attachment=True)

    except Exception as e:
        return f"Error: {str(e)}"


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 10000))
    app.run(host="0.0.0.0", port=port)
