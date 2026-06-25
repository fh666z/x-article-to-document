from __future__ import annotations

from pathlib import Path

from fastapi import FastAPI, Form, Request
from fastapi.responses import HTMLResponse, Response
from fastapi.templating import Jinja2Templates

from app.docx_builder import build_docx
from app.fetcher import FetchError, fetch_article

BASE_DIR = Path(__file__).resolve().parent
templates = Jinja2Templates(directory=str(BASE_DIR / "templates"))

app = FastAPI(title="X Article to DOCX", version="1.0.0")


@app.get("/", response_class=HTMLResponse)
async def index(request: Request) -> HTMLResponse:
    return templates.TemplateResponse(
        request,
        "index.html",
        {"error": None, "url": ""},
    )


@app.post("/convert")
async def convert(request: Request, url: str = Form(...)) -> Response:
    cleaned_url = url.strip()
    try:
        article = await fetch_article(cleaned_url)
        docx_bytes, filename = await build_docx(article)
    except FetchError as exc:
        return templates.TemplateResponse(
            request,
            "index.html",
            {"error": str(exc), "url": cleaned_url},
            status_code=400,
        )
    except Exception as exc:
        return templates.TemplateResponse(
            request,
            "index.html",
            {"error": f"Conversion failed: {exc}", "url": cleaned_url},
            status_code=500,
        )

    headers = {
        "Content-Disposition": f'attachment; filename="{filename}"',
    }
    return Response(
        content=docx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers=headers,
    )
