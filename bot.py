from telegram import Update
from telegram.ext import ApplicationBuilder, MessageHandler, filters, ContextTypes
from docx import Document
from docx.shared import Pt, RGBColor
import re

def format_doc(input_file, output_file):
    doc = Document(input_file)

    for para in doc.paragraphs:
        text = para.text

        # الخط
        for run in para.runs:
            run.font.name = "Arial"
            run.font.size = Pt(12)

        # المسافات
        para.paragraph_format.line_spacing = 1.15
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(10)

        # M:
        if text.startswith("M:"):
            for run in para.runs:
                run.bold = True
                run.font.color.rgb = RGBColor(255, 0, 0)

        # R:
        elif text.startswith("R:"):
            for run in para.runs:
                run.bold = False
                run.font.color.rgb = RGBColor(0, 0, 0)

        # Time stamp
        matches = re.finditer(r"\b\d{2}:\d{2}:\d{2}\b", text)
        for match in matches:
            for run in para.runs:
                if match.group() in run.text:
                    run.bold = True
                    run.font.highlight_color = 7

    doc.save(output_file)


async def handle_file(update: Update, context: ContextTypes.DEFAULT_TYPE):
    file = await update.message.document.get_file()
    await file.download_to_drive("input.docx")

    format_doc("input.docx", "output.docx")

    await update.message.reply_document(document=open("output.docx", "rb"))


app = ApplicationBuilder().token("8057596352:AAGbs3qo1MnSu1vDs9-mUqJQZYA-7vrtxqg").build()
app.add_handler(MessageHandler(filters.Document.ALL, handle_file))

app.run_polling()