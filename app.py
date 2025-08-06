import os
import shutil
import tempfile
import subprocess
from pathlib import Path
from flask import Flask, render_template, request, send_file, abort, url_for, redirect
from werkzeug.utils import secure_filename
from PyPDF2 import PdfMerger
from PIL import Image

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024  # 100 MB

# Caminho para o executável do LibreOffice
SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"

ALLOWED_PPT = {".ppt", ".pptx"}
ALLOWED_DOC = {".doc", ".docx"}
ALLOWED_XLS = {".xls", ".xlsx"}
ALLOWED_IMG = {".jpg", ".jpeg"}

def check_soffice():
    if not shutil.which(SOFFICE) and not Path(SOFFICE).is_file():
        app.logger.error("LibreOffice (soffice) não encontrado.")
        abort(500, description="LibreOffice não encontrado. Verifique o caminho do executável.")

@app.route("/mergePDF", methods=["GET", "POST"])
def mergePDF():
    if request.method == "GET":
        return render_template("mergePDF.html", title="Juntar PDFs")

    files = request.files.getlist("files")
    if not files:
        return render_template("mergePDF.html", error="Envie pelo menos dois arquivos PDF.")

    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir = Path(tmpdir)
        pdfs = []
        for f in files:
            if not f or not f.filename.lower().endswith(".pdf"):
                return render_template("mergePDF.html", error=f"Arquivo inválido: {f.filename}")
            safe = secure_filename(f.filename)
            p = tmpdir / safe
            f.save(p)
            pdfs.append(p)

        if len(pdfs) < 2:
            return render_template("mergePDF.html", error="Envie pelo menos dois arquivos PDF válidos.")

        merged_pdf = tmpdir / "pdf_unificado.pdf"
        try:
            merge_pdfs(pdfs, merged_pdf)
        except Exception as e:
            app.logger.error(f"Erro ao mesclar PDFs: {e}")
            return render_template("mergePDF.html", error="Erro ao mesclar os PDFs.")

        final_abs = save_final_and_cleanup(merged_pdf, "pdf_unificado.pdf")
        return send_file(final_abs, as_attachment=True, download_name="pdf_unificado.pdf")

def convert_office_to_pdf(src_path: Path, outdir: Path) -> Path:
    """
    Converte um arquivo Office para PDF usando o LibreOffice.
    Retorna o caminho do PDF gerado.
    """
    check_soffice()
    cmd = [
        SOFFICE,
        "--headless",
        "--convert-to", "pdf",
        "--outdir", str(outdir),
        str(src_path),
    ]
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if proc.returncode != 0:
        app.logger.error(f"Falha na conversão de {src_path.name}: {proc.stderr}")
        abort(500, description=f"Falha ao converter {src_path.name}.")

    pdf_path = outdir / (src_path.stem + ".pdf")
    if not pdf_path.exists():
        app.logger.error(f"PDF não encontrado após conversão: {pdf_path}")
        abort(500, description=f"PDF não gerado para {src_path.name}.")
    return pdf_path

def merge_pdfs(pdf_paths, output_pdf: Path):
    """
    Junta vários PDFs na ordem informada.
    """
    merger = PdfMerger()
    for p in pdf_paths:
        merger.append(str(p))
    merger.write(str(output_pdf))
    merger.close()

def save_final_and_cleanup(temp_pdf: Path, download_name: str) -> str:
    """
    Copia o PDF final para fora da pasta temporária (evita o WinError 32)
    e retorna o caminho final absoluto.
    """
    final_path = Path.cwd() / download_name
    # Se já existir, substitui
    if final_path.exists():
        try:
            final_path.unlink()
        except PermissionError:
            # Nomeia com sufixo único
            final_path = Path.cwd() / f"{final_path.stem}_novo{final_path.suffix}"
    shutil.copyfile(temp_pdf, final_path)
    return str(final_path)

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/pptToPDF", methods=["GET", "POST"])
def pptToPDF():
    if request.method == "GET":
        return render_template("pptToPDF.html", title="PowerPoint → PDF")

    files = request.files.getlist("files")
    if not files:
        return render_template("pptToPDF.html", error="Envie pelo menos um arquivo .ppt/.pptx")

    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir = Path(tmpdir)
        uploaded = []
        for f in files:
            if not f or not f.filename:
                continue
            ext = Path(f.filename).suffix.lower()
            if ext not in ALLOWED_PPT:
                return render_template("pptToPDF.html", error=f"Formato não suportado: {f.filename}")
            safe = secure_filename(f.filename)
            p = tmpdir / safe
            f.save(p)
            uploaded.append(p)

        if not uploaded:
            return render_template("pptToPDF.html", error="Nenhum arquivo válido enviado.")

        # Converte cada PPT/PPTX para PDF
        pdfs = [convert_office_to_pdf(p, tmpdir) for p in uploaded]

        if len(pdfs) == 1:
            # Somente um arquivo → envia diretamente
            final_abs = save_final_and_cleanup(pdfs[0], f"{pdfs[0].stem}.pdf")
            return send_file(final_abs, as_attachment=True, download_name=Path(final_abs).name)
        else:
            # Vários → junta todos num PDF único
            merged_pdf = tmpdir / "ppt_unificado.pdf"
            merge_pdfs(pdfs, merged_pdf)
            final_abs = save_final_and_cleanup(merged_pdf, "ppt_unificado.pdf")
            return send_file(final_abs, as_attachment=True, download_name="ppt_unificado.pdf")

@app.route("/wordToPDF", methods=["GET", "POST"])
def wordToPDF():
    if request.method == "GET":
        return render_template("wordToPDF.html", title="Word → PDF")

    files = request.files.getlist("files")
    if not files:
        return render_template("wordToPDF.html", error="Envie pelo menos um arquivo .doc/.docx")

    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir = Path(tmpdir)
        uploaded = []
        for f in files:
            if not f or not f.filename:
                continue
            ext = Path(f.filename).suffix.lower()
            if ext not in ALLOWED_DOC:
                return render_template("wordToPDF.html", error=f"Formato não suportado: {f.filename}")
            safe = secure_filename(f.filename)
            p = tmpdir / safe
            f.save(p)
            uploaded.append(p)

        if not uploaded:
            return render_template("wordToPDF.html", error="Nenhum arquivo válido enviado.")

        # Converte cada DOC/DOCX para PDF
        pdfs = [convert_office_to_pdf(p, tmpdir) for p in uploaded]

        if len(pdfs) == 1:
            final_abs = save_final_and_cleanup(pdfs[0], f"{pdfs[0].stem}.pdf")
            return send_file(final_abs, as_attachment=True, download_name=Path(final_abs).name)
        else:
            merged_pdf = tmpdir / "word_unificado.pdf"
            merge_pdfs(pdfs, merged_pdf)
            final_abs = save_final_and_cleanup(merged_pdf, "word_unificado.pdf")
            return send_file(final_abs, as_attachment=True, download_name="word_unificado.pdf")


@app.route("/excelToPDF", methods=["GET", "POST"])
def excelToPDF():
    if request.method == "GET":
        return render_template("excelToPDF.html", title="Excel → PDF")

    files = request.files.getlist("files")
    if not files:
        return render_template("excelToPDF.html", error="Envie pelo menos um arquivo .xls/.xlsx")

    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir = Path(tmpdir)
        uploaded = []
        for f in files:
            if not f or not f.filename:
                continue
            ext = Path(f.filename).suffix.lower()
            if ext not in ALLOWED_XLS:
                return render_template("excelToPDF.html", error=f"Formato não suportado: {f.filename}")
            safe = secure_filename(f.filename)
            p = tmpdir / safe
            f.save(p)
            uploaded.append(p)

        if not uploaded:
            return render_template("excelToPDF.html", error="Nenhum arquivo válido enviado.")

        # Converte cada XLS/XLSX para PDF
        pdfs = [convert_office_to_pdf(p, tmpdir) for p in uploaded]

        if len(pdfs) == 1:
            final_abs = save_final_and_cleanup(pdfs[0], f"{pdfs[0].stem}.pdf")
            return send_file(final_abs, as_attachment=True, download_name=Path(final_abs).name)
        else:
            merged_pdf = tmpdir / "excel_unificado.pdf"
            merge_pdfs(pdfs, merged_pdf)
            final_abs = save_final_and_cleanup(merged_pdf, "excel_unificado.pdf")
            return send_file(final_abs, as_attachment=True, download_name="excel_unificado.pdf")

@app.route("/jpgToPDF", methods=["GET", "POST"])
def jpgToPDF():
    if request.method == "GET":
        return render_template("jpgToPDF.html", title="JPG → PDF")

    files = request.files.getlist("files")
    if not files:
        return render_template("jpgToPDF.html", error="Envie pelo menos uma imagem .jpg/.jpeg")

    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir = Path(tmpdir)
        images = []

        for f in files:
            if not f or not f.filename:
                continue
            ext = Path(f.filename).suffix.lower()
            if ext not in ALLOWED_IMG:
                return render_template("jpgToPDF.html", error=f"Formato não suportado: {f.filename}")
            safe = secure_filename(f.filename)
            p = tmpdir / safe
            f.save(p)

            try:
                img = Image.open(p).convert("RGB")
                images.append(img)
            except Exception as e:
                return render_template("jpgToPDF.html", error=f"Erro ao processar a imagem: {f.filename}")

        if not images:
            return render_template("jpgToPDF.html", error="Nenhuma imagem válida enviada.")

        pdf_path = tmpdir / "imagens_convertidas.pdf"
        try:
            images[0].save(pdf_path, save_all=True, append_images=images[1:])
        except Exception as e:
            app.logger.error(f"Erro ao criar PDF: {e}")
            return render_template("jpgToPDF.html", error="Erro ao criar o PDF.")

        final_abs = save_final_and_cleanup(pdf_path, "imagens_convertidas.pdf")
        return send_file(final_abs, as_attachment=True, download_name="imagens_convertidas.pdf")

if __name__ == "__main__":
    # Em produção, sirva com um servidor WSGI (gunicorn, waitress, etc.)
    app.run(host="0.0.0.0", port=5000, debug=True)
