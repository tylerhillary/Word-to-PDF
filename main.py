import os
import platform
import shutil
import subprocess
import tempfile
import textwrap
from pathlib import Path

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse, Response

app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


def convert_docx_to_pdf_text_fallback(input_path: str, output_path: str) -> None:
    """Portable DOCX -> PDF fallback that keeps text content when office engines are unavailable."""
    try:
        from docx import Document
        from reportlab.lib.pagesizes import A4
        from reportlab.pdfgen import canvas
    except Exception as e:
        raise RuntimeError("Missing fallback dependencies (python-docx/reportlab): %s" % e)

    doc = Document(input_path)
    page_width, page_height = A4
    margin = 50
    line_height = 16
    max_chars = 95

    c = canvas.Canvas(output_path, pagesize=A4)
    y = page_height - margin

    def write_line(line: str) -> None:
        nonlocal y
        if y <= margin:
            c.showPage()
            y = page_height - margin
        c.drawString(margin, y, line)
        y -= line_height

    for para in doc.paragraphs:
        text = (para.text or "").strip()
        if not text:
            write_line("")
            continue

        wrapped = textwrap.wrap(text, width=max_chars) or [""]
        for line in wrapped:
            write_line(line)

    c.save()


def convert_docx_to_pdf(input_path: str, output_path: str) -> None:
    system = platform.system()
    # Try docx2pdf on Windows if available
    if system == "Windows":
        try:
            from docx2pdf import convert

            convert(input_path, output_path)
            return
        except Exception:
            pass

    # Try LibreOffice (soffice) for headless conversion when installed.
    outdir = str(Path(output_path).parent)
    soffice = shutil.which("soffice")
    if soffice:
        try:
            subprocess.run(
                [
                    soffice,
                    "--headless",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    outdir,
                    input_path,
                ],
                check=True,
            )
            stem = Path(input_path).stem
            generated = Path(outdir) / (stem + ".pdf")
            if not generated.exists():
                matches = list(Path(outdir).glob(stem + "*.pdf"))
                if matches:
                    generated = matches[0]
            if generated.exists():
                shutil.move(str(generated), output_path)
                return
        except Exception:
            pass

    # Vercel-safe fallback: text-preserving conversion with pure Python.
    try:
        convert_docx_to_pdf_text_fallback(input_path, output_path)
    except Exception as e:
        raise RuntimeError("Failed to convert DOCX to PDF: %s" % e)


def convert_pdf_to_docx(input_path: str, output_path: str) -> None:
    try:
        from pdf2docx import Converter

        cv = Converter(input_path)
        cv.convert(output_path, start=0, end=None)
        cv.close()
    except Exception as e:
        raise RuntimeError("Failed to convert PDF to DOCX: %s" % e)


@app.get("/")
async def homepage():
    here = Path(__file__).parent
    index_file = here / "index.html"
    if not index_file.exists():
        return HTMLResponse("<h1>Index not found</h1>")
    return FileResponse(index_file, media_type="text/html")


@app.get("/favicon.ico", include_in_schema=False)
async def favicon():
    return Response(status_code=204)


@app.post("/convert/word-to-pdf")
async def word_to_pdf(file: UploadFile = File(...)):
    filename = file.filename or "upload.docx"
    if not filename.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="Only .docx files allowed")

    tmp_in = tempfile.NamedTemporaryFile(delete=False, suffix=".docx")
    try:
        contents = await file.read()
        tmp_in.write(contents)
        tmp_in.flush()
        tmp_in.close()

        tmp_out_path = tmp_in.name[:-5] + ".pdf"
        try:
            convert_docx_to_pdf(tmp_in.name, tmp_out_path)
        except Exception as e:
            raise HTTPException(status_code=500, detail=str(e))

        return FileResponse(
            tmp_out_path,
            media_type="application/pdf",
            filename=Path(filename).with_suffix(".pdf").name,
        )
    finally:
        try:
            os.unlink(tmp_in.name)
        except Exception:
            pass


@app.post("/convert/pdf-to-word")
async def pdf_to_word(file: UploadFile = File(...)):
    filename = file.filename or "upload.pdf"
    if not filename.lower().endswith(".pdf"):
        raise HTTPException(status_code=400, detail="Only .pdf files allowed")

    tmp_in = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
    try:
        contents = await file.read()
        tmp_in.write(contents)
        tmp_in.flush()
        tmp_in.close()

        tmp_out_path = tmp_in.name[:-4] + ".docx"
        try:
            convert_pdf_to_docx(tmp_in.name, tmp_out_path)
        except Exception as e:
            raise HTTPException(status_code=500, detail=str(e))

        return FileResponse(
            tmp_out_path,
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            filename=Path(filename).with_suffix(".docx").name,
        )
    finally:
        try:
            os.unlink(tmp_in.name)
        except Exception:
            pass


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="0.0.0.0", port=8000)
