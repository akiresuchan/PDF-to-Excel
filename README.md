# pdf-to-excel
pdfの内容をエクセルに落とし込む
rom pdfminer.pdfinterp import PDFResourceManager, PDFPageInterpreter
from pdfminer.converter import PDFPageAggregator
from pdfminer.pdfpage import PDFPage
from pdfminer.layout import LAParams, LTTextContainer
import pandas as pd
import openpyxl
from tkinter import filedialog, Tk

def pdf_to_excel(pdf_file, excel_file):
    resource_manager = PDFResourceManager()
    laparams = LAParams()
    device = PDFPageAggregator(resource_manager, laparams=laparams)
    interpreter = PDFPageInterpreter(resource_manager, device)

    data = []
    
    with open(pdf_file, 'rb') as fp:
        for page in PDFPage.get_pages(fp):
            interpreter.process_page(page)
            layout = device.get_result()
            for element in layout:
                if isinstance(element, LTTextContainer):
                    data.append({
                        'page': page.pageid,
                        'text': element.get_text().strip()
                    })

    df = pd.DataFrame(data)
    df.to_excel(excel_file, index=False)

if __name__ == '__main__':
    root = Tk()
    root.withdraw()
    
    # ファイルダイアログを使ってPDFファイルを選択
    pdf_file = filedialog.askopenfilename(filetypes=[("PDF files", "*.pdf")])
    
    if pdf_file:
        excel_file = pdf_file.replace('.pdf', '.xlsx')
        pdf_to_excel(pdf_file, excel_file)
        print(f"Excelファイルにデータが保存されました: {excel_file}")
    else:
        print("ファイルが選択されませんでした。")
