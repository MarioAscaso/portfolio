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
    print("Iniciando compilación de CV...")
    print("=" * 60)
    
    cv_html = os.path.join(BASE_DIR, "cv.html")
    cv_pdf_primary = os.path.join(BASE_DIR, "CV_Mario_Ascaso_Vicente.pdf")
    cv_pdf_temp = os.path.join(BASE_DIR, "temp_build_cv.pdf")
    candidates = [
        cv_pdf_primary,
        os.path.join(BASE_DIR, "CV_Mario_Ascaso_Vicente_Actualizado.pdf"),
        os.path.join(BASE_DIR, "CV_Mario_Ascaso_Vicente_Final.pdf")
    ]
    cv_docx = os.path.join(BASE_DIR, "CV_Mario_Ascaso_Vicente.docx")
    
    portfolio_html = os.path.join(BASE_DIR, "portfolio.html")
    portfolio_index = os.path.join(BASE_DIR, "index.html")

    # 1. Sincronizar index.html
    if os.path.exists(portfolio_html):
        shutil.copyfile(portfolio_html, portfolio_index)
        print("✓ index.html sincronizado con portfolio.html")

    pdf_target_used = None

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

        # Intentar escribir en el primer archivo disponible que no esté bloqueado
        for cand in candidates:
            try:
                shutil.copyfile(cv_pdf_temp, cand)
                pdf_target_used = cand
                print(f"✓ Guardado con éxito en: {os.path.basename(cand)}")
                break
            except PermissionError:
                print(f"⚠️ {os.path.basename(cand)} está abierto en Adobe Acrobat (bloqueado).")

        if os.path.exists(cv_pdf_temp):
            os.remove(cv_pdf_temp)

        if pdf_target_used:
            doc = pymupdf.open(pdf_target_used)
            print(f"✓ Verificación de maquetación: {len(doc)} página(s) estricta(s).")
            doc.close()

    # 3. Convertir CV a DOCX
    if pdf_target_used and os.path.exists(pdf_target_used):
        print("Sincronizando CV Word (DOCX)...")
        try:
            cv_conv = Converter(pdf_target_used)
            cv_conv.convert(cv_docx, start=0, end=None)
            cv_conv.close()
            print("✓ CV_Mario_Ascaso_Vicente.docx actualizado.")
        except Exception as e:
            print(f"Aviso DOCX: {e}")

    print("=" * 60)
    print("Compilación finalizada.")
    print("=" * 60)
    return pdf_target_used

if __name__ == "__main__":
    build()
