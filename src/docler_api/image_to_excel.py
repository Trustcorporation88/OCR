"""Extract tabular data from statement images/PDFs and build Excel workbooks."""

from __future__ import annotations

import base64
import io
import os
import re
from typing import Any

import anyenv
from openpyxl import Workbook
from openpyxl.styles import Font
from pydantic import BaseModel, Field


ALLOWED_IMAGE_MIME_TYPES = frozenset(
    {
        "image/jpeg",
        "image/png",
        "image/webp",
        "image/gif",
    }
)

MAX_PDF_PAGES = 12

EXCEL_HEADERS = [
    "Data",
    "Estabelecimento",
    "Localidade",
    "Moeda Origem",
    "Valor Origem",
    "US$",
    "Cotação",
    "R$",
]

EXTRACT_PROMPT = """
Você extrai lançamentos de fatura de cartão de crédito brasileira (ex.: Safra).
A imagem contém uma tabela de transações.

Retorne APENAS um JSON válido (sem markdown) no formato:
{
  "cardholder": "nome se visível ou null",
  "card_label": "tipo do cartão se visível ou null",
  "page": "página se visível ou null",
  "rows": [
    {
      "data": "DD/MM",
      "estabelecimento": "texto",
      "localidade": "texto ou null",
      "moeda_origem": "USD/EUR/null",
      "valor_origem": number ou null,
      "usd": number ou null,
      "cotacao": number ou null,
      "reais": number ou null
    }
  ]
}

Regras:
- Extraia TODAS as linhas de lançamentos da tabela.
- Ignore cabeçalhos e o total ("Total Lançamentos Cartão"), a menos que venha como linha de total separada.
- Números brasileiros: "1.234,56" → 1234.56; "51,87" → 51.87; "5,3669" → 5.3669.
- Células vazias → null.
- Não invente linhas que não estejam na imagem.
""".strip()


class StatementRow(BaseModel):
    data: str | None = None
    estabelecimento: str | None = None
    localidade: str | None = None
    moeda_origem: str | None = None
    valor_origem: float | None = None
    usd: float | None = None
    cotacao: float | None = None
    reais: float | None = None


class StatementExtract(BaseModel):
    cardholder: str | None = None
    card_label: str | None = None
    page: str | None = None
    rows: list[StatementRow] = Field(default_factory=list)


def _guess_mime(filename: str | None, content_type: str | None) -> str:
    mime = (content_type or "").split(";")[0].strip().lower()
    if mime == "image/jpg":
        return "image/jpeg"
    if mime in ALLOWED_IMAGE_MIME_TYPES or mime == "application/pdf":
        return mime
    name = (filename or "").lower()
    if name.endswith((".jpg", ".jpeg")):
        return "image/jpeg"
    if name.endswith(".png"):
        return "image/png"
    if name.endswith(".webp"):
        return "image/webp"
    if name.endswith(".gif"):
        return "image/gif"
    if name.endswith(".pdf"):
        return "application/pdf"
    return mime


def _parse_json_content(text: str) -> dict[str, Any]:
    cleaned = text.strip()
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned)
        cleaned = re.sub(r"\s*```$", "", cleaned)
    return anyenv.load_json(cleaned)


def _pdf_to_png_pages(content: bytes) -> list[bytes]:
    from pdf2image import convert_from_bytes

    images = convert_from_bytes(content, fmt="png", dpi=200)
    if not images:
        msg = "PDF has no pages"
        raise ValueError(msg)
    if len(images) > MAX_PDF_PAGES:
        msg = f"PDF has too many pages (max {MAX_PDF_PAGES})"
        raise ValueError(msg)

    pages: list[bytes] = []
    for image in images:
        buffer = io.BytesIO()
        image.save(buffer, format="PNG")
        pages.append(buffer.getvalue())
        image.close()
    return pages


async def _extract_from_png_bytes(
    content: bytes,
    *,
    model: str | None = None,
    page_label: str | None = None,
) -> StatementExtract:
    api_key = os.getenv("DEEPSEEK_API_KEY")
    if not api_key:
        msg = "DEEPSEEK_API_KEY environment variable is not set"
        raise ValueError(msg)

    from openai import AsyncOpenAI

    client = AsyncOpenAI(api_key=api_key, base_url="https://api.deepseek.com")
    b64 = base64.standard_b64encode(content).decode("ascii")
    data_url = f"data:image/png;base64,{b64}"
    chosen_model = model or os.getenv("DEEPSEEK_VISION_MODEL", "deepseek-chat")
    prompt = EXTRACT_PROMPT
    if page_label:
        prompt += f"\n\nEsta é a página {page_label} do documento."

    response = await client.chat.completions.create(
        model=chosen_model,
        messages=[
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": prompt},
                    {"type": "image_url", "image_url": {"url": data_url}},
                ],
            }
        ],
        response_format={"type": "json_object"},
        temperature=0,
    )
    raw = response.choices[0].message.content or "{}"
    parsed = _parse_json_content(raw)
    return StatementExtract.model_validate(parsed)


async def extract_statement_from_file(
    content: bytes,
    *,
    filename: str | None,
    content_type: str | None,
    model: str | None = None,
) -> StatementExtract:
    """Extract statement rows from a single image or multi-page PDF."""
    return await extract_statement_from_files(
        [(content, filename, content_type)],
        model=model,
    )


def _image_bytes_to_png(content: bytes, mime: str) -> bytes:
    if mime == "image/png":
        return content
    from PIL import Image

    image = Image.open(io.BytesIO(content))
    buffer = io.BytesIO()
    if image.mode in ("RGBA", "P"):
        image = image.convert("RGB")
    image.save(buffer, format="PNG")
    image.close()
    return buffer.getvalue()


def _merge_extract(target: StatementExtract, part: StatementExtract, page_span: str) -> None:
    if not target.cardholder and part.cardholder:
        target.cardholder = part.cardholder
    if not target.card_label and part.card_label:
        target.card_label = part.card_label
    target.page = page_span
    target.rows.extend(part.rows)


async def extract_statement_from_files(
    items: list[tuple[bytes, str | None, str | None]],
    *,
    model: str | None = None,
) -> StatementExtract:
    """Extract and merge statement rows from one or more images/PDFs."""
    if not items:
        msg = "At least one file is required"
        raise ValueError(msg)

    merged = StatementExtract()
    page_index = 0

    for content, filename, content_type in items:
        if not content:
            continue
        mime = _guess_mime(filename, content_type)

        if mime == "application/pdf":
            pages = _pdf_to_png_pages(content)
            for page_bytes in pages:
                page_index += 1
                if page_index > MAX_PDF_PAGES:
                    msg = f"Too many pages in total (max {MAX_PDF_PAGES})"
                    raise ValueError(msg)
                part = await _extract_from_png_bytes(
                    page_bytes,
                    model=model,
                    page_label=str(page_index),
                )
                _merge_extract(merged, part, f"1-{page_index}")
            continue

        if mime not in ALLOWED_IMAGE_MIME_TYPES:
            msg = (
                f"Unsupported file type for {filename or 'file'}. "
                "Use PNG/JPG/WEBP/GIF images or PDF."
            )
            raise ValueError(msg)

        page_index += 1
        if page_index > MAX_PDF_PAGES:
            msg = f"Too many pages in total (max {MAX_PDF_PAGES})"
            raise ValueError(msg)

        png = _image_bytes_to_png(content, mime)
        part = await _extract_from_png_bytes(
            png,
            model=model,
            page_label=str(page_index),
        )
        _merge_extract(merged, part, f"1-{page_index}")

    if page_index == 0:
        msg = "No readable pages found in the upload"
        raise ValueError(msg)
    return merged


# Backward-compatible alias
async def extract_statement_from_image(
    content: bytes,
    *,
    filename: str | None,
    content_type: str | None,
    model: str | None = None,
) -> StatementExtract:
    return await extract_statement_from_file(
        content,
        filename=filename,
        content_type=content_type,
        model=model,
    )


def build_excel_bytes(extract: StatementExtract) -> bytes:
    """Build an .xlsx workbook from extracted statement rows."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Lancamentos"

    ws.append(EXCEL_HEADERS)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    for row in extract.rows:
        ws.append(
            [
                row.data,
                row.estabelecimento,
                row.localidade,
                row.moeda_origem,
                row.valor_origem,
                row.usd,
                row.cotacao,
                row.reais,
            ]
        )

    meta = wb.create_sheet("Metadados", 0)
    meta.append(["Campo", "Valor"])
    meta["A1"].font = Font(bold=True)
    meta["B1"].font = Font(bold=True)
    meta.append(["Titular", extract.cardholder])
    meta.append(["Cartão", extract.card_label])
    meta.append(["Página", extract.page])
    meta.append(["Qtd lançamentos", len(extract.rows)])

    for sheet in (ws, meta):
        for column in sheet.columns:
            letter = column[0].column_letter
            width = max(len(str(cell.value or "")) for cell in column)
            sheet.column_dimensions[letter].width = min(max(width + 2, 12), 48)

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()
