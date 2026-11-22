"""
Script maestro para compilar y actualizar el CV y el Portfolio de Mario Ascaso Vicente.
- Genera CV_Mario_Ascaso_Vicente.pdf (1 página estricta) a partir de cv.html
- Genera CV_Mario_Ascaso_Vicente.docx a partir del PDF
- Genera Portfolio_Mario_Ascaso_Vicente.pdf (3 páginas) a partir de portfolio_pdf.html
- Sincroniza index.html con portfolio.html
"""
import os
import shutil
from playwright.sync_api import sync_playwright
import pymupdf
from pdf2docx import Converter

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

def build():
    print("=" * 60)
    print("Iniciando compilación de CV y Portfolio...")
    print("=" * 60)
    
    cv_html = os.path.join(BASE_DIR, "cv.html")
    cv_pdf = os.path.join(BASE_DIR, "CV_Mario_Ascaso_Vicente.pdf")
    cv_docx = os.path.join(BASE_DIR, "CV_Mario_Ascaso_Vicente.docx")
    
    portfolio_html = os.path.join(BASE_DIR, "portfolio.html")
    portfolio_index = os.path.join(BASE_DIR, "index.html")
    portfolio_pdf_html = os.path.join(BASE_DIR, "portfolio_pdf.html")
    portfolio_pdf = os.path.join(BASE_DIR, "Portfolio_Mario_Ascaso_Vicente.pdf")

    # 1. Sincronizar index.html
    if os.path.exists(portfolio_html):
        shutil.copyfile(portfolio_html, portfolio_index)
        print("✓ index.html sincronizado con portfolio.html")

    with sync_playwright() as p:
        browser = p.chromium.launch()
        
        # 2. Compilar CV PDF
        if os.path.exists(cv_html):
            print("Compilando CV PDF...")
            page = browser.new_page()
            page.goto(f"file://{os.path.abspath(cv_html)}")
            page.wait_for_timeout(500)
            page.pdf(
                path=cv_pdf,
                format="A4",
                print_background=True,
                margin={"top": "0px", "right": "0px", "bottom": "0px", "left": "0px"}
            )
            page.close()
            
            doc = pymupdf.open(cv_pdf)
            print(f"✓ CV_Mario_Ascaso_Vicente.pdf generado: {len(doc)} página(s)")
            doc.close()
        
        # 3. Compilar Portfolio PDF
        if os.path.exists(portfolio_pdf_html):
            print("Compilando Portfolio PDF...")
            page = browser.new_page()
            page.goto(f"file://{os.path.abspath(portfolio_pdf_html)}")
            page.wait_for_timeout(800)
            page.pdf(
                path=portfolio_pdf,
                format="A4",
                print_background=True,
                margin={"top": "0px", "right": "0px", "bottom": "0px", "left": "0px"}
            )
            page.close()
            
            doc = pymupdf.open(portfolio_pdf)
            print(f"✓ Portfolio_Mario_Ascaso_Vicente.pdf generado: {len(doc)} página(s)")
            doc.close()
            
        browser.close()

    # 4. Convertir CV a DOCX
    if os.path.exists(cv_pdf):
        print("Sincronizando CV Word (DOCX)...")
        try:
            cv_conv = Converter(cv_pdf)
            cv_conv.convert(cv_docx, start=0, end=None)
            cv_conv.close()
            print("✓ CV_Mario_Ascaso_Vicente.docx actualizado")
        except Exception as e:
            print(f"Aviso DOCX: {e}")

    print("=" * 60)
    print("Compilación finalizada con éxito.")
    print("=" * 60)

if __name__ == "__main__":
    build()
