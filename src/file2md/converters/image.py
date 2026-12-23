import os

from PIL import Image, ImageSequence

from .common import ocr_image


def convert_image(filepath: str) -> str:
    with Image.open(filepath) as img:
        width, height = img.size
        fmt = img.format
        pages = getattr(img, "n_frames", 1) if fmt == "TIFF" else 1

        md = []
        md.append(f"**Image:** `{os.path.basename(filepath)}`")
        md.append(f"- **Dimensions:** {width} x {height} px")
        md.append(f"- **Format:** {fmt}")
        if pages > 1:
            md.append(f"- **Pages:** {pages}")
        md.append(f"- **File size:** {os.path.getsize(filepath):,} bytes")

        texts = []
        note = ""
        frames = ImageSequence.Iterator(img) if pages > 1 else [img]
        for page_num, frame in enumerate(frames, 1):
            text, note = ocr_image(frame)
            if note:
                break
            if text:
                texts.append(f"#### Page {page_num}\n\n{text}" if pages > 1 else text)

    if texts:
        md.append("\n### Extracted text\n\n" + "\n\n".join(texts))
    if note:
        md.append(f"\n{note}")
    elif not texts:
        md.append("\n_(No text detected in image)_")
    return "\n".join(md)
