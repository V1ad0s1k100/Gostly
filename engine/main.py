import os 
import io
from docx import Document
from docx.shared import Cm
from docx.image.image import Image
from docx.enum.text import WD_ALIGN_PARAGRAPH
import math


doc = Document("../tests/not_formatted.docx")

output_folder = "../tests/extracted_images"
file_name = "images.docx"

new_doc = Document()

os.makedirs(output_folder, exist_ok=True)

count = 0

values = doc.part.rels.values()

for rel in values:

    print(rel.target_ref)


    if "image" in rel.target_ref:
        img_bytes = io.BytesIO(rel.target_part.blob)
        img_info = Image.from_file(img_bytes)
        img_height = img_info = Image.from_file(img_bytes).height / Cm(1)
        img_width = img_info = Image.from_file(img_bytes).width / Cm(1)
        count += 1

        if abs(img_width - img_height) < 5:
            new_doc.add_paragraph("")
            new_doc.add_picture(img_bytes, width=Cm(10))
            new_doc.add_paragraph(f"Рисунок {count} – ")
        else:
            new_doc.add_paragraph("")
            new_doc.add_picture(img_bytes, width=Cm(17))
            new_doc.add_paragraph(f"Рисунок {count} – ")


        new_doc.paragraphs[-1].alignment = new_doc.paragraphs[-2].alignment = WD_ALIGN_PARAGRAPH.CENTER

        new_doc.save(f"{output_folder}/{file_name}")

    if "text" in rel.target_ref:
        print(rel.target_ref)