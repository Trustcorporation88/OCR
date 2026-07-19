"""Convert one or more images into a single PDF document."""

from __future__ import annotations

import io

from PIL import Image


ALLOWED_IMAGE_MIME = frozenset(
    {
        "image/jpeg",
        "image/png",
        "image/webp",
        "image/gif",
        "image/bmp",
        "image/tiff",
    }
)


def _guess_image_mime(filename: str | None, content_type: str | None) -> str:
    mime = (content_type or "").split(";")[0].strip().lower()
    if mime == "image/jpg":
        return "image/jpeg"
    if mime in ALLOWED_IMAGE_MIME:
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
    if name.endswith(".bmp"):
        return "image/bmp"
    if name.endswith((".tif", ".tiff")):
        return "image/tiff"
    return mime


def images_to_pdf(files: list[tuple[bytes, str | None, str | None]]) -> bytes:
    """Build a PDF from one or more image payloads."""
    if not files:
        msg = "At least one image is required"
        raise ValueError(msg)

    pages: list[Image.Image] = []
    for content, filename, content_type in files:
        mime = _guess_image_mime(filename, content_type)
        if mime not in ALLOWED_IMAGE_MIME:
            msg = f"Unsupported image type for {filename or 'file'}: {mime or 'unknown'}"
            raise ValueError(msg)
        image = Image.open(io.BytesIO(content))
        if image.mode in ("RGBA", "P"):
            image = image.convert("RGB")
        elif image.mode != "RGB":
            image = image.convert("RGB")
        pages.append(image)

    buffer = io.BytesIO()
    first, *rest = pages
    first.save(buffer, format="PDF", save_all=True, append_images=rest)
    for page in pages:
        page.close()
    return buffer.getvalue()
