from __future__ import annotations

import io
import re
from typing import Any

import httpx
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from docx.text.paragraph import Paragraph

USER_AGENT = "x-article-to-docx/1.0"
MAX_IMAGE_WIDTH = Inches(6.25)


def slugify(text: str, maxlen: int = 80) -> str:
    slug = re.sub(r"[^a-z0-9\s-]", "", (text or "").lower())
    slug = re.sub(r"\s+", "-", slug.strip())
    return slug[:maxlen].rstrip("-") or "x-article"


def _entity_map(article: dict[str, Any]) -> dict[str, Any]:
    raw = article["content"].get("entityMap", [])
    if isinstance(raw, list):
        return {str(item["key"]): item["value"] for item in raw}
    return {str(k): v for k, v in raw.items()}


def _media_by_id(article: dict[str, Any]) -> dict[str, str]:
    return {
        str(item["media_id"]): item["media_info"]["original_img_url"]
        for item in article.get("media_entities", [])
        if item.get("media_info", {}).get("original_img_url")
    }


async def _download_image(client: httpx.AsyncClient, url: str) -> bytes | None:
    try:
        response = await client.get(url, headers={"User-Agent": USER_AGENT})
        response.raise_for_status()
        return response.content
    except httpx.HTTPError:
        return None


def _add_horizontal_rule(paragraph: Paragraph) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "CCCCCC")
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def _styled_runs(paragraph: Paragraph, text: str, styles: list[dict[str, Any]]) -> None:
    if not text:
        return

    if not styles:
        paragraph.add_run(text)
        return

    breakpoints = {0, len(text)}
    for style in styles:
        breakpoints.add(style["offset"])
        breakpoints.add(style["offset"] + style["length"])

    for start, end in zip(sorted(breakpoints), sorted(breakpoints)[1:]):
        if start >= end:
            continue

        segment = text[start:end]
        active = {
            style["style"]
            for style in styles
            if style["offset"] <= start and end <= style["offset"] + style["length"]
        }

        run = paragraph.add_run(segment)
        if "Bold" in active:
            run.bold = True
        if "Italic" in active:
            run.italic = True


def _add_styled_paragraph(
    document: Document,
    text: str,
    styles: list[dict[str, Any]],
    *,
    style: str | None = None,
    alignment: WD_ALIGN_PARAGRAPH | None = None,
) -> Paragraph:
    paragraph = document.add_paragraph(style=style)
    if alignment is not None:
        paragraph.alignment = alignment
    _styled_runs(paragraph, text, styles)
    return paragraph


async def _add_image(
    document: Document,
    client: httpx.AsyncClient,
    url: str,
    width: float | None = None,
) -> None:
    image_bytes = await _download_image(client, url)
    if not image_bytes:
        paragraph = document.add_paragraph()
        paragraph.add_run(f"[Image unavailable: {url}]").italic = True
        return

    stream = io.BytesIO(image_bytes)
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    if width:
        run.add_picture(stream, width=Inches(width))
    else:
        run.add_picture(stream, width=MAX_IMAGE_WIDTH)


async def build_docx(article: dict[str, Any]) -> tuple[bytes, str]:
    document = Document()
    normal_style = document.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(11)

    title = (article.get("title") or "Untitled").strip()
    title_paragraph = document.add_heading(title, level=1)
    title_paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT

    entity_map = _entity_map(article)
    media_by_id = _media_by_id(article)
    blocks = article["content"]["blocks"]

    async with httpx.AsyncClient(timeout=60.0) as client:
        cover = (
            article.get("cover_media", {})
            .get("media_info", {})
            .get("original_img_url")
        )
        if cover:
            await _add_image(document, client, cover)
            document.add_paragraph()

        index = 0
        while index < len(blocks):
            block = blocks[index]
            block_type = block.get("type", "unstyled")
            text = block.get("text", "")
            inline_styles = block.get("inlineStyleRanges", [])

            if block_type == "atomic":
                handled = False
                for entity_range in block.get("entityRanges", []):
                    entity = entity_map.get(str(entity_range["key"]), {})
                    entity_type = entity.get("type")

                    if entity_type == "MEDIA":
                        for item in entity.get("data", {}).get("mediaItems", []):
                            image_url = media_by_id.get(str(item.get("mediaId")))
                            if image_url:
                                await _add_image(document, client, image_url)
                                document.add_paragraph()
                        handled = True
                    elif entity_type == "DIVIDER":
                        rule_paragraph = document.add_paragraph()
                        _add_horizontal_rule(rule_paragraph)
                        document.add_paragraph()
                        handled = True

                if not handled and text.strip():
                    _add_styled_paragraph(document, text, inline_styles)
                index += 1
                continue

            if block_type in {"unordered-list-item", "ordered-list-item"}:
                list_style = "List Bullet" if block_type == "unordered-list-item" else "List Number"
                while index < len(blocks) and blocks[index].get("type") == block_type:
                    current = blocks[index]
                    _add_styled_paragraph(
                        document,
                        current.get("text", ""),
                        current.get("inlineStyleRanges", []),
                        style=list_style,
                    )
                    index += 1
                continue

            if block_type == "header-two":
                paragraph = _add_styled_paragraph(
                    document,
                    text,
                    inline_styles,
                    style="Heading 2",
                )
                paragraph.paragraph_format.space_before = Pt(18)
                paragraph.paragraph_format.space_after = Pt(10)
            elif block_type == "header-three":
                paragraph = _add_styled_paragraph(
                    document,
                    text,
                    inline_styles,
                    style="Heading 3",
                )
                paragraph.paragraph_format.space_before = Pt(14)
                paragraph.paragraph_format.space_after = Pt(8)
            elif block_type == "header-one":
                paragraph = _add_styled_paragraph(
                    document,
                    text,
                    inline_styles,
                    style="Heading 1",
                )
                paragraph.paragraph_format.space_after = Pt(12)
            elif block_type == "blockquote":
                paragraph = _add_styled_paragraph(document, text, inline_styles)
                for run in paragraph.runs:
                    run.italic = True
                    run.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
            elif text.strip() or inline_styles:
                paragraph = _add_styled_paragraph(document, text, inline_styles)
                paragraph.paragraph_format.space_after = Pt(10)
            elif block_type == "unstyled":
                pass
            else:
                document.add_paragraph()

            index += 1

    buffer = io.BytesIO()
    document.save(buffer)
    filename = f"{slugify(title)}.docx"
    return buffer.getvalue(), filename
