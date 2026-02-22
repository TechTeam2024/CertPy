from img2pdf import convert, AlphaChannelError
from PIL import Image, ImageDraw, ImageFont
from tkinter.filedialog import askopenfile
from openpyxl import load_workbook
import os
import sys

# Select workbook file
file = askopenfile(
    title='Select the Workbook',
    mode='r',
    filetypes=[('Microsoft Excel', '.xlsx .xlsm .xltx .xltm')]
)

if file is None:
    print("No file selected. Exiting...")
    sys.exit()

filepath = file.name
dirpath = os.path.dirname(filepath)

# Create directories
allCertPath = os.path.join(dirpath, "All_Certificates")
allCertImgPath = os.path.join(allCertPath, "Images")
allCertPdfPath = os.path.join(allCertPath, "PDFs")

for path in [allCertPath, allCertImgPath, allCertPdfPath]:
    os.makedirs(path, exist_ok=True)

wb = load_workbook(filepath, data_only=True)
ct = 0

ws=wb.worksheets[4]
for row in ws.iter_rows(values_only=True):
    if not row or not row[0]:
        continue  # Skip empty rows

    name ="  ".join(word.capitalize() for word in str(row[0]).strip().split())


    # Clean name to be a valid filename
    safe_name = "".join(c for c in name if c.isalnum() or c in " _-").rstrip()

    eachmemberIMGpath = os.path.join(allCertImgPath, f"{safe_name}.png")
    eachmemberPDFpath = os.path.join(allCertPdfPath, f"{safe_name}.pdf")

    # Open certificate template
    certificate = Image.open("wcc 4.png")

    # Ensure no alpha channel (avoid AlphaChannelError)
    if certificate.mode in ("RGBA", "LA"):
        background = Image.new("RGB", certificate.size, (255, 255, 255))
        background.paste(certificate, mask=certificate.split()[-1])
        certificate = background
    else:
        certificate = certificate.convert("RGB")

    draw = ImageDraw.Draw(certificate)
    name_font1 = ImageFont.truetype("Italianno-Regular.ttf", 110)

    W, H = certificate.size
    _, _, w1, h1 = draw.textbbox((0, 0), name, font=name_font1,stroke_width=50)

    left1 = (W - w1) / 2 + 15
    top1 = (H - h1) / 2-5#0 for strokes -33 for non

    draw.text((left1, top1), name, font=name_font1, fill="#303841")

    # Save the image
    certificate.save(eachmemberIMGpath)

    # Convert to PDF safely
    try:
        pdf_bytes = convert(eachmemberIMGpath)
        with open(eachmemberPDFpath, "wb") as f:
            f.write(pdf_bytes)
    except AlphaChannelError:
        print(f"AlphaChannelError for {name}. Skipping...")
        continue

    ct += 1
    print(f"Created certificate for: {name}")

print(f"\n✅ Successfully created {ct} certificates!")
