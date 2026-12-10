from pypdf import PdfReader, PdfWriter
from pathlib import Path
import os
from datetime import datetime




ordner = Path(r"C:/Users/H02D/OneDrive - Mainova AG/Dokumente/EmailAnhang")

leitungsZielOrdner = Path(r"C:/Users/H02D/OneDrive - Mainova AG/TM Digitalisierung von Abnahmedokumenten Gas HD - Dokumente/General/HD's/10062")

for pdf_datei in ordner.glob("*.pdf"):
    print(pdf_datei)

    # Hier deine Verarbeitung
    # z.B. PDF öffnen, zerlegen, extrahieren ...

    ordnerID = pdf_datei.name.split(" ")

    neuer_ordner = leitungsZielOrdner / ordnerID[0]


    input_pdf = pdf_datei
    output_folder = neuer_ordner

    if not output_folder.exists():
        input_pdf = pdf_datei
        os.makedirs(output_folder, exist_ok=True)

    reader = PdfReader(input_pdf)
    zaehler = 0
    for i, page in enumerate(reader.pages):
        writer = PdfWriter()
        writer.add_page(page)

        zeitstempel = datetime.now().strftime("%Y%m%d_%H%M%S")

        output_file = os.path.join(output_folder, f"{zeitstempel}_{zaehler}.pdf")

        with open(output_file, "wb") as f:
            writer.write(f)
        zaehler+=1

    print("Fertig")