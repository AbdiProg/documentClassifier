import pdfplumber
import camelot
import re
from sklearn.feature_extraction.text import TfidfVectorizer
import os
from collections import Counter
from sklearn.linear_model import LogisticRegression
from sklearn.svm import LinearSVC
from sklearn.model_selection import cross_val_score
from pathlib import Path
import joblib
from openpyxl import Workbook
from openpyxl import load_workbook
import win32com.client as win32
from natsort import natsorted
import numpy as np
from pdf2image import convert_from_path
import cv2
import fitz
import miniaturGen
from scipy.sparse import hstack, csr_matrix
from datetime import datetime
import re

docs = []
Y = []
embeddings = []

root = Path(r"C:/Users/H02D/OneDrive - Mainova AG/TM Anlagendokumentation - Anlagen")

"""
import os

from pathlib import Path

for folder in root.rglob("*"):
    try:
        print(repr(folder))
        if folder.is_dir():
            list(folder.iterdir())
    except Exception as e:
        print(folder)
        print(e)

"""

import os

#pfad = r"C:/Users/H02D/OneDrive - Mainova AG/TM Digitalisierung von Abnahmedokumenten Gas HD - Dokumente/General/HD's/00000/00.4 - Projekt Unvollständige Dokumentationen/2.0 - unbebautes Gebiet/ID-Nr. C007 HD 0003 Frankfurt am Main Wächtersbacher Straße Harheim Am Auweg"

#print(os.path.exists(pfad))
#print(os.listdir(pfad))




print("Hallo Welt!")

for pdf in root.rglob("*.pdf"):

        text = ""
        print(pdf)
        strPDF = str(pdf)
        match = re.search(r"\d+\.\d+\.\d+\.\d+\.\d+", pdf.stem)

        if match:
            for attempt in range(5):
                try:
                    with pdfplumber.open(pdf) as pdfText:

                        text = ""

                        for page in pdfText.pages:

                            text += page.extract_text() or ""


                        text = text.lower()
                       # print(text)
                        woerter = re.findall(r"\b[a-zäöüß]{3,}\b", text)
                        docs.append(" ".join(woerter))
                        embeddings.append(miniaturGen.get_embedding(pdf))
                        Y.append(".".join(pdf.stem.split(" - ")[0].split(".")[:-1]))
                        break
                        
                except Exception as e:
                        print(f"Fehler und übersprüngen bei {pdf}: {e}")
                        continue

print(docs)
print(Y)


vectorizer = TfidfVectorizer(lowercase=True, min_df=10, max_features=50000)

X_text = vectorizer.fit_transform(docs)
X_img = csr_matrix(np.array(embeddings))
X = hstack([X_text, X_img])




print(X.shape)
print(Y)

print(Counter(Y))

model = LinearSVC(
max_iter=10000
)

scores = cross_val_score(
model,
X,
Y,
cv=5
)

print(scores)
print("Mittelwert:", scores.mean())

model.fit(X, Y)

joblib.dump(model, "classifier.pkl")
joblib.dump(vectorizer, "vectorizer.pkl")



"""
model = joblib.load("classifier.pkl")
vectorizer = joblib.load("vectorizer.pkl")


root2 = Path(r"C:/Users/H02D/OneDrive - Mainova AG/TM Digitalisierung von Abnahmedokumenten Gas HD - Dokumente/General/HD's/11013/33.0 - Bad Homburg")
neueZuordnungen = []
altePDFNamen = []
jahre = []

for pdf in natsorted(root2.rglob("*.pdf")):

    pdfEmbed = pdf
    strPDF = pdf.name
    with pdfplumber.open(pdf) as pdf:

        textNeu = ""

        for page in pdf.pages:

            textNeu += page.extract_text() or ""

       # print(textNeu)

        daten = re.findall(r"\b\d{2}\.\d{2}\.(?:\d{2}|\d{4})\b", textNeu)

        if daten:

            def parse_datum(d):
                tag, monat, jahr = d.split(".")

                if len(jahr) == 2:
                    jahr = "19" + jahr

                if str(monat) > str(12): return None

                return datetime(int(jahr), int(monat), int(tag))

            juengstes = max(daten, key=parse_datum)

            print("Jüngstes Datum:", juengstes)

            jahr = juengstes.split(".")[-1]

            if len(jahr) == 2 and int(jahr) > 26:

                jahr = "19" + jahr

                jahre.append(int(jahr))
                
            elif len(jahr) == 2 and int(jahr) < 26:
                
                jahr = "20" + jahr

                jahre.append(int(jahr))

            

        X_new = vectorizer.transform([textNeu])

        X_img_new = csr_matrix(miniaturGen.get_embedding(pdfEmbed).reshape(1, -1))

        X = hstack([X_new, X_img_new])

        scores = model.decision_function(X)[0]

        idx = np.argsort(scores)

        beste_klasse = model.classes_[idx[-1]]
        bester_score = scores[idx[-1]]
        zweiter_score = scores[idx[-2]]

        abstand = bester_score - zweiter_score

        print("Klasse:", beste_klasse)
        print("Bester Score:", bester_score)
        print("Zweiter Score:", zweiter_score)
        print("Abstand:", abstand)
       
        prediction = model.predict(X)
        print(strPDF+" : "+prediction[0])

        if abstand >= 0.5: 
            neueZuordnungen.append(prediction[0]) #Threshold
            altePDFNamen.append(strPDF)
        else: print("Nicht zugeordnet, wegen Unsicherheit: "+strPDF)



for nZ in neueZuordnungen:
    zuordnungsTeile = nZ.split(".")




from openpyxl import load_workbook

# Datei öffnen


wb = load_workbook("1.0.0.0 - Datenbank Rohrleitung Dokumentation(Kopie).xlsx")
ws = wb.active

ws = wb["Datenbank"]
print(ws.title)

wsDoku = wb["Dokumentation"]


EinfügeZeile = int(input("Bitte Zeile angeben, ab der eingefügt werden soll: "))
OrdnerNr = input("Bitte OrdnerNr angeben: ")
LeitungsNr = input("Bitte LeitungsNr angeben: ")

i = 0
dopplungenArray = []

for nZ in neueZuordnungen:
    zuordnungsTeile = nZ.split(".")
    strBez = ""
    for row in wsDoku.iter_rows(min_row=2):
       
        if row[0].value == zuordnungsTeile[0]+"." and row[1].value == zuordnungsTeile[1]+"." and row[2].value == zuordnungsTeile[2]+"." and row[3].value == zuordnungsTeile[3]+"." and row[4].value == zuordnungsTeile[4]+".":
            strBez = row[6].value
            print("Gefunden!")
            break

    if(i < len(jahre)):  ws.cell(row=EinfügeZeile+i, column=14, value=jahre[i]) #Jahr
    ws.cell(row=EinfügeZeile+i, column=11, value=strBez) #Bezeichnung
    ws.cell(row=EinfügeZeile+i, column=9, value=LeitungsNr) #LeitungsNr
    ws.cell(row=EinfügeZeile+i, column=8, value=OrdnerNr) #OrdnerNr
    ws.cell(row=EinfügeZeile+i, column=6, value=dopplungenArray.count(row[6].value)) #MehrfacheZähler
    dopplungenArray.append(str(row[6].value))
    
    i+=1

wb.save("1.0.0.0 - Datenbank Rohrleitung Dokumentation(Kopie).xlsx")
wb.close()

excel = win32.DispatchEx("Excel.Application")

print("Vorher:", excel.Workbooks.Count)

wb_excel = excel.Workbooks.Open(r"C:/Users/H02D/Documents/1.0.0.0 - Datenbank Rohrleitung Dokumentation(Kopie).xlsx")

print("Nachher:", excel.Workbooks.Count)

print(os.path.exists("C:/Users/H02D/Documents/1.0.0.0 - Datenbank Rohrleitung Dokumentation(Kopie).xlsx"))
print("Workbook:", wb_excel)
print("Typ Workbook:", type(wb_excel))

excel.CalculateFullRebuild()

wb_excel.Save()
wb_excel.Close()
excel.Quit()


wb2 = load_workbook("1.0.0.0 - Datenbank Rohrleitung Dokumentation(Kopie).xlsx", data_only=True)
ws2 = wb2.active

print("Umbenennen läuft...")

ordner = str(root2)
j = 0
for alterName in altePDFNamen:

    alter_name = os.path.join(ordner, alterName)
    neuer_name = os.path.join(ordner, ws2.cell(row=EinfügeZeile+j, column=47).value+".pdf")
    os.rename(alter_name, neuer_name)
    j+=1
    #print(ws2.cell(row=13100, column=47).value)

"""   
