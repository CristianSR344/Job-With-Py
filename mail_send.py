import re

import fitz # PyMuPDF
import PIL.Image #pillow
import io
from pdfminer.high_level import extract_text, extract_pages

# for page_layout in extract_pages("SAENZ RENTERIA CRISTIAN.pdf"):
#     for element in page_layout:
#         print(element)
        
# text = extract_text("SAENZ RENTERIA CRISTIAN.pdf")
# print(text)

# pattern = re.compile(r'[a-zA-Z]+,{1}\s{1}')
# matches = pattern.findall(text)
# print(matches)

# names = [n[:-2] for n in matches]

pdf = fitz.open("SAENZ RENTERIA CRISTIAN.pdf")
counter = 1
for i in range(len(pdf)):
    page = pdf[i]
    images = page.get_images()
    for image in images:
        base_img = pdf.extract_image(image[0])
        print(base_img)
        image_data = base_img["image"]
        img = PIL.Image.open(io.BytesIO(image_data))
        extension = base_img["ext"]
        img.save(open(f"image{counter}.{extension}", "wb"))
        counter +=1
        
