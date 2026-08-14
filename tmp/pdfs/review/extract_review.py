from pathlib import Path
from pypdf import PdfReader


download_dir = Path("/Users/jaem/Downloads")
output_dir = Path("tmp/pdfs/review")

for pdf_path in sorted(download_dir.glob("sLLM*1반*pdf")):
    reader = PdfReader(pdf_path)
    pages = []
    for number, page in enumerate(reader.pages, start=1):
        pages.append(f"\n===== PAGE {number} =====\n{page.extract_text() or ''}")
    (output_dir / f"{pdf_path.stem}.txt").write_text("\n".join(pages), encoding="utf-8")
    print(f"{pdf_path.name}\t{len(reader.pages)} pages")
