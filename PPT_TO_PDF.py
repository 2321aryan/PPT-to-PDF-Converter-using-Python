import win32com.client
import os

def ppt_to_pdf(ppt_path, pdf_path):
    powerpoint = win32com.client.Dispatch("PowerPoint.Application")
    powerpoint.Visible = 1

    presentation = powerpoint.Presentations.Open(ppt_path, WithWindow=False)
    presentation.SaveAs(pdf_path, 32)  
    presentation.Close()
    powerpoint.Quit()

    print("Conversion completed successfully!")


ppt_file = r"D:\Download\CSPS\name.docx"
pdf_file = r"D:\Download\CSPS\name.pdf"

ppt_to_pdf(ppt_file, pdf_file)
