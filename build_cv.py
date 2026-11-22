"""
Script maestro para compilar y actualizar el CV y el Portfolio de Mario Ascaso Vicente.
- Sincroniza index.html con portfolio.html
- Genera el PDF del CV (1 página estricta) a partir de cv.html
- Gestiona bloqueos de visualizadores de PDF (Adobe Acrobat)
- Genera CV_Mario_Ascaso_Vicente.docx a partir del PDF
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
    cv_pdf_primary = os.path.join(BASE_DIR, "CV_Mario_Ascaso_Vicente.pdf")
    cv_pdf_temp = os.path.join(BASE_DIR, "temp_build_cv.pdf")
    cv_pdf_actualizado = os.path.join(BASE_DIR, "CV_Mario_Ascaso_Vicente_Actualizado.pdf")
    cv_docx = os.path.join(BASE_DIR, "CV_Mario_Ascaso_Vicente.docx")
    
    portfolio_html = os.path.join(BASE_DIR, "portfolio.html")
    portfolio_index = os.path.join(BASE_DIR, "index.html")

    # 1. Sincronizar index.html
    if os.path.exists(portfolio_html):
        shutil.copyfile(portfolio_html, portfolio_index)
        print("✓ index.html sincronizado con portfolio.html")

    pdf_source_for_docx = None

    # 2. Compilar CV PDF con Playwright
    if os.path.exists(cv_html):
        print("Compilando CV PDF...")
        with sync_playwright() as p:
            browser = p.chromium.launch()
            page = browser.new_page()
            page.goto(f"file://{os.path.abspath(cv_html)}")
            page.wait_for_timeout(500)
            page.pdf(
                path=cv_pdf_temp,
                format="A4",
                print_background=True,
                margin={"top": "0px", "right": "0px", "bottom": "0px", "left": "0px"}
            )
            page.close()
            browser.close()

        # Intentar actualizar el archivo principal
        try:
            shutil.copyfile(cv_pdf_temp, cv_pdf_primary)
            os.remove(cv_pdf_temp)
            pdf_source_for_docx = cv_pdf_primary
            print("✓ CV_Mario_Ascaso_Vicente.pdf actualizado correctamente.")
        except PermissionError:
            print("⚠️ CV_Mario_Ascaso_Vicente.pdf está abierto en Adobe Acrobat.")
            shutil.copyfile(cv_pdf_temp, cv_pdf_actualizado)
            os.remove(cv_pdf_temp)
            pdf_source_for_docx = cv_pdf_actualizado
            print("✓ Guardado como CV_Mario_Ascaso_Vicente_Actualizado.pdf temporalmente.")

        doc = pymupdf.open(pdf_source_for_docx)
        print(f"✓ Verificación de maquetación: {len(doc)} página(s) estricta(s).")
        doc.close()

    # 3. Convertir CV a DOCX
    if pdf_source_for_docx and os.path.exists(pdf_source_for_docx):
        print("Sincronizando CV Word (DOCX)...")
        try:
            cv_conv = Converter(pdf_source_for_docx)
            cv_conv.convert(cv_docx, start=0, end=None)
            cv_conv.close()
            print("✓ CV_Mario_Ascaso_Vicente.docx actualizado.")
        except Exception as e:
            print(f"Aviso DOCX: {e}")

    print("=" * 60)
    print("Compilación finalizada.")
    print("=" * 60)

if __name__ == "__main__":
    build()
