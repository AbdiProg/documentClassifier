# documentClassifier

A simple Document Classifier with LinearSVC

The script pdfExtractor.pdf just extracts every pdf from a set of pdfs. The Use Case was a Folder full of PDFs which were extracted before from emails and their attachments with Power Automate.

docReader.py is the main classifier for any document set. Firstly it trains a model on the basis of already classified documents, outputs a classifier.pkl which can then be used to classify the aforementioned PDF documents from email attachments.

For proper documentation purposes it documents the assigned document class for each document in a EXCEL table. This table then outputs a file name which can then be used to name the file in the file explorer.

