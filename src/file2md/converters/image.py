import os

from PIL import Image, ImageSequence

from .ocr import submit_image


def convert_image(filepath: str) -> str:
    with Image.open(filepath) as img:
        width, height = img.size
        fmt = img.format
        # Frames of other formats are animations, not pages
        pages = getattr(img, "n_frames", 1) if fmt == "TIFF" else 1
        md = [
            f"**Image:** `{os.path.basename(filepath)}`",
            f"- **Dimensions:** {width} x {height} px",
            f"- **Format:** {fmt}",
        ]
        if pages > 1:
            md.append(f"- **Pages:** {pages}")
            jobs = [submit_image(frame.copy()) for frame in ImageSequence.Iterator(img)]
        else:
            jobs = [submit_image(img.copy())]
        md.append(f"- **File size:** {os.path.getsize(filepath):,} bytes")

    results = [job.result() for job in jobs]
    texts = [
        f"#### Page {page_num}\n\n{text}" if pages > 1 else text
        for page_num, (text, _) in enumerate(results, 1)
        if text
    ]
    notes = dict.fromkeys(note for _, note in results if note)
    if texts:
        md.append("\n### Extracted text\n\n" + "\n\n".join(texts))
    md += [f"\n{note}" for note in notes]
    if not texts and not notes:
        md.append("\n_(No text detected in image)_")
    return "\n".join(md)
