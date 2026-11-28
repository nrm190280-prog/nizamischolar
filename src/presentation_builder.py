"""
Module for building Presentation Slide Decks from uploaded images and PDF scans.
Allows uploading multiple images/PDF pages, reordering slides, and compiling them into:
1. High-resolution Presentation PDF (.pdf)
2. MS PowerPoint Widescreen Presentation (.pptx)
"""

import io
import fitz  # PyMuPDF
from PIL import Image
from typing import List, Dict, Any, Tuple
import pptx
from pptx import Presentation
from pptx.util import Inches, Pt

class PresentationBuilder:
    def __init__(self):
        pass

    def extract_slides_from_file(self, filename: str, file_bytes: bytes) -> List[Dict[str, Any]]:
        """
        Parses an uploaded file (Image or PDF) into a list of slide image objects.
        """
        slides = []
        ext = filename.split('.')[-1].lower()

        if ext == 'pdf':
            # Render each page of PDF as high-res PNG slide
            doc = fitz.open(stream=file_bytes, filetype="pdf")
            for page_num in range(len(doc)):
                page = doc[page_num]
                pix = page.get_pixmap(dpi=150)  # 150 DPI for high quality slide
                img_bytes = pix.tobytes("png")
                slides.append({
                    "name": f"{filename} (Сторінка {page_num + 1})",
                    "image_bytes": img_bytes,
                    "mime": "image/png"
                })
            doc.close()
        else:
            # Assume image (PNG, JPG, WEBP, etc.)
            try:
                img = Image.open(io.BytesIO(file_bytes))
                # Convert to RGB if RGBA/CMYK to prevent PDF/PPTX save issues
                if img.mode in ("RGBA", "P"):
                    img = img.convert("RGB")
                
                buf = io.BytesIO()
                img.save(buf, format="JPEG", quality=92)
                
                slides.append({
                    "name": filename,
                    "image_bytes": buf.getvalue(),
                    "mime": "image/jpeg"
                })
            except Exception as e:
                pass
        return slides

    def build_pdf_presentation(self, slides: List[Dict[str, Any]]) -> bytes:
        """
        Compiles the ordered slide images into a single presentation PDF file.
        """
        if not slides:
            return b""

        doc = fitz.open()

        for slide in slides:
            img_bytes = slide["image_bytes"]
            img_doc = fitz.open(stream=img_bytes, filetype="image")
            pdf_bytes = img_doc.convert_to_pdf()
            img_pdf = fitz.open("pdf", pdf_bytes)
            doc.insert_pdf(img_pdf)
            img_doc.close()
            img_pdf.close()

        out_pdf = doc.tobytes()
        doc.close()
        return out_pdf

    def build_pptx_presentation(self, slides: List[Dict[str, Any]]) -> bytes:
        """
        Compiles the ordered slide images into a widescreen (16:9) PowerPoint presentation (.pptx).
        """
        if not slides:
            return b""

        prs = Presentation()
        # Set slide dimensions to widescreen 16:9 (13.333 x 7.5 inches)
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)

        blank_slide_layout = prs.slide_layouts[6]  # Blank layout

        for slide in slides:
            p_slide = prs.slides.add_slide(blank_slide_layout)
            img_stream = io.BytesIO(slide["image_bytes"])
            
            # Calculate image dimensions to fit slide while preserving aspect ratio
            img = Image.open(img_stream)
            img_w, img_h = img.size
            img_stream.seek(0)

            slide_w_in = 13.333
            slide_h_in = 7.5
            
            scale = min(slide_w_in / img_w, slide_h_in / img_h)
            fit_w = img_w * scale
            fit_h = img_h * scale

            left = (slide_w_in - fit_w) / 2.0
            top = (slide_h_in - fit_h) / 2.0

            p_slide.shapes.add_picture(
                img_stream,
                Inches(left),
                Inches(top),
                width=Inches(fit_w),
                height=Inches(fit_h)
            )

        out_pptx = io.BytesIO()
        prs.save(out_pptx)
        return out_pptx.getvalue()
