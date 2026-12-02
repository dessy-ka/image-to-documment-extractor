"""Checking uploaded images and preparing them for the model."""

import io

from PIL import Image, ImageOps, UnidentifiedImageError


def _validate_and_normalize_image(raw_bytes: bytes) -> bytes:
    """Verify image magic bytes via Pillow, fix EXIF orientation, and return JPEG bytes."""
    if not raw_bytes:
        raise ValueError("Uploaded file is empty.")

    try:
        with Image.open(io.BytesIO(raw_bytes)) as img_check:
            if img_check.width * img_check.height > Image.MAX_IMAGE_PIXELS:
                raise ValueError(
                    "Image is too large (over 40 megapixels). Resize it and try again."
                )
            img_check.verify()
    except ValueError:
        raise
    except Image.DecompressionBombError as exc:
        raise ValueError("Image is too large (over 40 megapixels). Resize it and try again.") from exc
    except (UnidentifiedImageError, SyntaxError, OSError) as exc:
        raise ValueError("File is not a valid or supported image.") from exc

    try:
        with Image.open(io.BytesIO(raw_bytes)) as img:
            transposed = ImageOps.exif_transpose(img)
            if transposed.mode in ("RGBA", "LA", "P"):
                rgba = transposed.convert("RGBA")
                background = Image.new("RGB", rgba.size, (255, 255, 255))
                background.paste(rgba, mask=rgba.split()[3])
                rgb = background
            elif transposed.mode != "RGB":
                rgb = transposed.convert("RGB")
            else:
                rgb = transposed

            out_buf = io.BytesIO()
            rgb.save(out_buf, format="JPEG", quality=90)
            return out_buf.getvalue()
    except (OSError, SyntaxError, ValueError, Image.DecompressionBombError) as exc:
        raise ValueError(f"Failed to decode or normalize image: {exc}") from exc
