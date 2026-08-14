from pathlib import Path

import pypdfium2 as pdfium
from PIL import Image, ImageDraw


download_dir = Path("/Users/jaem/Downloads")
output_dir = Path("tmp/pdfs/review")

for pdf_path in sorted(download_dir.glob("sLLM*1반*pdf")):
    pdf = pdfium.PdfDocument(pdf_path)
    thumbs = []
    for index in range(len(pdf)):
        image = pdf[index].render(scale=0.8).to_pil().convert("RGB")
        image.thumbnail((430, 610))
        canvas = Image.new("RGB", (450, 650), "white")
        canvas.paste(image, ((450 - image.width) // 2, 20))
        ImageDraw.Draw(canvas).text((12, 628), f"Page {index + 1}", fill="black")
        thumbs.append(canvas)

    columns = 4
    rows = (len(thumbs) + columns - 1) // columns
    contact = Image.new("RGB", (columns * 450, rows * 650), "#dddddd")
    for index, thumb in enumerate(thumbs):
        contact.paste(thumb, ((index % columns) * 450, (index // columns) * 650))
    output_path = output_dir / f"{pdf_path.stem}_contact.jpg"
    contact.save(output_path, quality=88)
    print(output_path)
