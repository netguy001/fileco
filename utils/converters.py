import os
from PIL import Image
from PyPDF2 import PdfReader
from docx import Document
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import inch
import openpyxl
import pandas as pd
import json
from html.parser import HTMLParser
import re
import logging

logger = logging.getLogger(__name__)

# OCR support
try:
    import pytesseract
    from pdf2image import convert_from_path

    HAS_OCR = True
except ImportError:
    HAS_OCR = False
    logger.warning(
        "OCR libraries not available. Image-based PDF conversion will be limited."
    )


class MLStripper(HTMLParser):
    def __init__(self):
        super().__init__()
        self.reset()
        self.strict = False
        self.convert_charrefs = True
        self.text = []

    def handle_data(self, d):
        self.text.append(d)

    def get_data(self):
        return "".join(self.text)


def strip_tags(html):
    """Remove HTML tags from text"""
    s = MLStripper()
    s.feed(html)
    return s.get_data()


def convert_file(input_path, target_format):
    """Main conversion router"""
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"Input file not found: {input_path}")

    ext = os.path.splitext(input_path)[1].lower()
    output_path = input_path.rsplit(".", 1)[0] + "." + target_format

    logger.info(f"Converting {ext} to {target_format}")

    # Image conversions
    if ext in [".jpg", ".jpeg", ".png", ".webp", ".bmp"]:
        if target_format in ["jpg", "jpeg", "png", "webp", "bmp"]:
            return convert_image(input_path, output_path, target_format)
        elif target_format == "pdf":
            return image_to_pdf(input_path, output_path)

    # PDF conversions
    elif ext == ".pdf":
        if target_format == "txt":
            return pdf_to_txt(input_path, output_path)
        elif target_format == "html":
            return pdf_to_html(input_path, output_path)
        elif target_format == "docx":
            return pdf_to_docx(input_path, output_path)

    # DOCX conversions
    elif ext in [".docx", ".doc"]:
        if target_format == "pdf":
            return docx_to_pdf(input_path, output_path)
        elif target_format == "txt":
            return docx_to_txt(input_path, output_path)
        elif target_format == "html":
            return docx_to_html(input_path, output_path)

    # TXT conversions
    elif ext == ".txt":
        if target_format == "pdf":
            return txt_to_pdf(input_path, output_path)
        elif target_format == "docx":
            return txt_to_docx(input_path, output_path)
        elif target_format == "html":
            return txt_to_html(input_path, output_path)

    # HTML conversions
    elif ext == ".html":
        if target_format == "pdf":
            return html_to_pdf(input_path, output_path)
        elif target_format == "txt":
            return html_to_txt(input_path, output_path)
        elif target_format == "docx":
            return html_to_docx(input_path, output_path)

    # Excel conversions
    elif ext in [".xlsx", ".xls"]:
        if target_format == "csv":
            return excel_to_csv(input_path, output_path)
        elif target_format == "json":
            return excel_to_json(input_path, output_path)
        elif target_format == "pdf":
            return excel_to_pdf(input_path, output_path)

    # CSV conversions
    elif ext == ".csv":
        if target_format == "xlsx":
            return csv_to_excel(input_path, output_path)
        elif target_format == "json":
            return csv_to_json(input_path, output_path)
        elif target_format == "pdf":
            return csv_to_pdf(input_path, output_path)

    # JSON conversions
    elif ext == ".json":
        if target_format == "csv":
            return json_to_csv(input_path, output_path)
        elif target_format == "xlsx":
            return json_to_excel(input_path, output_path)
        elif target_format == "pdf":
            return json_to_pdf(input_path, output_path)

    raise ValueError(f"Conversion from {ext} to {target_format} is not supported")


# ============= IMAGE CONVERTERS =============


def convert_image(input_path, output_path, target_format):
    """Convert between image formats"""
    try:
        img = Image.open(input_path)

        # Convert RGBA to RGB for JPEG
        if img.mode == "RGBA" and target_format in ["jpg", "jpeg"]:
            background = Image.new("RGB", img.size, (255, 255, 255))
            background.paste(img, mask=img.split()[3])
            img = background
        elif img.mode not in ["RGB", "RGBA"]:
            img = img.convert("RGB")

        # Save with appropriate format
        save_format = (
            "JPEG" if target_format in ["jpg", "jpeg"] else target_format.upper()
        )
        img.save(output_path, format=save_format, quality=95)

        logger.info(f"Image converted successfully: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"Image conversion failed: {str(e)}")


def image_to_pdf(input_path, output_path):
    """Convert image to PDF"""
    try:
        img = Image.open(input_path)

        if img.mode == "RGBA":
            background = Image.new("RGB", img.size, (255, 255, 255))
            background.paste(img, mask=img.split()[3])
            img = background
        elif img.mode != "RGB":
            img = img.convert("RGB")

        img.save(output_path, "PDF", resolution=100.0)
        logger.info(f"Image to PDF converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"Image to PDF conversion failed: {str(e)}")


# ============= PDF CONVERTERS =============


def pdf_to_txt(input_path, output_path):
    """Convert PDF to text"""
    try:
        reader = PdfReader(input_path)
        page_list = []
        has_text = False
        has_images = False

        for page_num, page in enumerate(reader.pages):
            try:
                text = page.extract_text()
                if text and text.strip() and len(text.strip()) > 10:
                    page_list.append(text)
                    has_text = True
                else:
                    # Check if page has images
                    try:
                        if "/XObject" in page["/Resources"]:
                            xObject = page["/Resources"]["/XObject"].get_object()
                            for obj in xObject:
                                if xObject[obj]["/Subtype"] == "/Image":
                                    has_images = True
                                    break
                    except:
                        pass

                    page_list.append(
                        f"[Page {page_num + 1}: Contains images - No extractable text]"
                    )

            except Exception as e:
                logger.warning(f"Page {page_num + 1} extraction failed: {e}")
                page_list.append(f"[Page {page_num + 1}: Extraction error]")

        # Build final output - Header added ONCE at the beginning
        if not has_text and has_images:
            header_message = (
                "=" * 60 + "\n"
                "IMAGE-BASED PDF DETECTED\n"
                "=" * 60 + "\n\n"
                "This PDF contains scanned images or image-based content.\n"
                "No text could be extracted because the text is embedded in images.\n\n"
                "RECOMMENDATIONS:\n"
                "- Use an OCR (Optical Character Recognition) tool\n"
                "- Convert to images first (PDF -> PNG/JPG)\n"
                "- Use online OCR services like Google Drive or Adobe Acrobat\n\n"
                f"PDF Information:\n"
                f"- Total Pages: {len(reader.pages)}\n"
                f"- Contains Images: Yes\n"
                f"- Extractable Text: No\n\n"
                "=" * 60 + "\n\n"
            )
            combined_text = header_message + "\n\n".join(page_list)

        elif not has_text:
            raise Exception(
                "No extractable text found in PDF. "
                "This may be an empty PDF or uses unsupported encoding."
            )
        else:
            combined_text = "\n\n".join(page_list)

        with open(output_path, "w", encoding="utf-8") as f:
            f.write(combined_text)

        logger.info(f"PDF to TXT converted: {output_path}")
        return output_path

    except Exception as e:
        raise Exception(f"PDF to TXT conversion failed: {str(e)}")


def pdf_to_html(input_path, output_path):
    """Convert PDF to HTML"""
    try:
        reader = PdfReader(input_path)
        has_text = False
        has_images = False
        page_contents = []

        # First pass: check for text and images
        for i, page in enumerate(reader.pages):
            try:
                text = page.extract_text()
                if text and text.strip():
                    has_text = True
                    text = (
                        text.replace("&", "&amp;")
                        .replace("<", "&lt;")
                        .replace(">", "&gt;")
                    )
                    text = text.replace("\n", "<br>\n")
                    page_contents.append(("text", i + 1, text))
                else:
                    # Check for images
                    try:
                        if "/XObject" in page["/Resources"]:
                            xObject = page["/Resources"]["/XObject"].get_object()
                            for obj in xObject:
                                if xObject[obj]["/Subtype"] == "/Image":
                                    has_images = True
                                    break
                    except:
                        pass
                    page_contents.append(("no-text", i + 1, None))
            except Exception as e:
                logger.warning(f"Page {i+1} error: {e}")
                page_contents.append(("error", i + 1, str(e)))

        # Build HTML
        html_parts = [
            "<!DOCTYPE html>",
            '<html lang="en">',
            "<head>",
            '<meta charset="UTF-8">',
            '<meta name="viewport" content="width=device-width, initial-scale=1.0">',
            "<title>Converted PDF</title>",
            "<style>",
            "body { font-family: Arial, sans-serif; max-width: 800px; margin: 40px auto; padding: 20px; line-height: 1.6; background: #f5f5f5; }",
            ".warning-banner { background: #fff3cd; border: 2px solid #ffc107; padding: 20px; margin-bottom: 30px; border-radius: 8px; }",
            ".warning-banner h2 { margin: 0 0 15px 0; color: #856404; }",
            ".warning-banner p { margin: 5px 0; color: #856404; }",
            ".warning-banner ul { margin: 10px 0; padding-left: 20px; }",
            ".page { margin-bottom: 30px; padding: 25px; border: 1px solid #ddd; background: #fff; box-shadow: 0 2px 4px rgba(0,0,0,0.1); border-radius: 8px; }",
            ".page-number { font-weight: bold; color: #666; margin-bottom: 15px; padding-bottom: 10px; border-bottom: 2px solid #eee; }",
            ".error { color: #d32f2f; font-style: italic; background: #ffebee; padding: 10px; border-radius: 4px; }",
            ".no-text { color: #f57c00; font-style: italic; background: #fff3e0; padding: 10px; border-radius: 4px; }",
            "</style>",
            "</head>",
            "<body>",
        ]

        # Add warning banner if image-based
        if not has_text and has_images:
            html_parts.extend(
                [
                    '<div class="warning-banner">',
                    "<h2>IMAGE-BASED PDF DETECTED</h2>",
                    "<p>This PDF contains scanned images or image-based content.</p>",
                    "<p>No text could be extracted because the text is embedded in images.</p>",
                    "<p><strong>RECOMMENDATIONS:</strong></p>",
                    "<ul>",
                    "<li>Use an OCR (Optical Character Recognition) tool</li>",
                    "<li>Convert to images first (PDF -&gt; PNG/JPG)</li>",
                    "<li>Use online OCR services like Google Drive or Adobe Acrobat</li>",
                    "</ul>",
                    f"<p><strong>Total Pages:</strong> {len(reader.pages)}</p>",
                    "</div>",
                ]
            )

        # Add page contents
        for page_type, page_num, content in page_contents:
            html_parts.append(f'<div class="page">')
            html_parts.append(f'<div class="page-number">Page {page_num}</div>')

            if page_type == "text":
                html_parts.append(f"<div>{content}</div>")
            elif page_type == "no-text":
                html_parts.append(
                    '<div class="no-text">Contains images - No extractable text</div>'
                )
            else:
                html_parts.append(f'<div class="error">Extraction error</div>')

            html_parts.append("</div>")

        html_parts.extend(["</body>", "</html>"])

        if not has_text and not has_images:
            raise Exception("No text or images could be found in the PDF")

        with open(output_path, "w", encoding="utf-8") as f:
            f.write("\n".join(html_parts))

        logger.info(f"PDF to HTML converted: {output_path}")
        return output_path

    except Exception as e:
        raise Exception(f"PDF to HTML conversion failed: {str(e)}")


def pdf_to_docx(input_path, output_path):
    """Convert PDF to DOCX"""
    try:
        reader = PdfReader(input_path)
        doc = Document()
        has_text = False
        has_images = False

        for page_num, page in enumerate(reader.pages):
            try:
                text = page.extract_text()
                if text and text.strip():
                    doc.add_paragraph(text.strip())
                    if page_num < len(reader.pages) - 1:
                        doc.add_page_break()
                    has_text = True
                else:
                    # Check for images
                    try:
                        if "/XObject" in page["/Resources"]:
                            xObject = page["/Resources"]["/XObject"].get_object()
                            for obj in xObject:
                                if xObject[obj]["/Subtype"] == "/Image":
                                    has_images = True
                                    break
                    except:
                        pass

                    doc.add_paragraph(
                        f"[Page {page_num + 1}: Contains images - No extractable text]"
                    )
            except Exception as e:
                logger.warning(f"Page {page_num + 1} error: {e}")
                doc.add_paragraph(f"[Page {page_num + 1}: Extraction error]")

        # Add warning header if image-based
        if not has_text and has_images:
            # Insert at beginning
            first_para = doc.paragraphs[0]
            new_para = first_para.insert_paragraph_before("=" * 60)
            new_para = first_para.insert_paragraph_before("IMAGE-BASED PDF DETECTED")
            new_para = first_para.insert_paragraph_before("=" * 60)
            new_para = first_para.insert_paragraph_before("")
            new_para = first_para.insert_paragraph_before(
                "This PDF contains scanned images or image-based content."
            )
            new_para = first_para.insert_paragraph_before(
                "No text could be extracted because the text is embedded in images."
            )
            new_para = first_para.insert_paragraph_before("")
            new_para = first_para.insert_paragraph_before("RECOMMENDATIONS:")
            new_para = first_para.insert_paragraph_before(
                "- Use an OCR (Optical Character Recognition) tool"
            )
            new_para = first_para.insert_paragraph_before(
                "- Convert to images first (PDF -> PNG/JPG)"
            )
            new_para = first_para.insert_paragraph_before(
                "- Use online OCR services like Google Drive or Adobe Acrobat"
            )
            new_para = first_para.insert_paragraph_before("")
            new_para = first_para.insert_paragraph_before(f"PDF Information:")
            new_para = first_para.insert_paragraph_before(
                f"- Total Pages: {len(reader.pages)}"
            )
            new_para = first_para.insert_paragraph_before(f"- Contains Images: Yes")
            new_para = first_para.insert_paragraph_before(f"- Extractable Text: No")
            new_para = first_para.insert_paragraph_before("")
            new_para = first_para.insert_paragraph_before("=" * 60)
            new_para = first_para.insert_paragraph_before("")

        if not has_text and not has_images:
            raise Exception("No text could be extracted from the PDF")

        doc.save(output_path)
        logger.info(f"PDF to DOCX converted: {output_path}")
        return output_path

    except Exception as e:
        raise Exception(f"PDF to DOCX conversion failed: {str(e)}")


# ============= DOCX CONVERTERS =============


def docx_to_txt(input_path, output_path):
    """Convert DOCX to TXT"""
    try:
        doc = Document(input_path)
        text_content = []
        has_images = False

        # Check for images
        for rel in doc.part.rels.values():
            if "image" in rel.target_ref:
                has_images = True
                break

        for para in doc.paragraphs:
            if para.text.strip():
                text_content.append(para.text.strip())

        if not text_content:
            if has_images:
                return_text = (
                    "=" * 60 + "\n"
                    "IMAGE-BASED DOCUMENT DETECTED\n"
                    "=" * 60 + "\n\n"
                    "This document contains images but no extractable text.\n\n"
                    "RECOMMENDATIONS:\n"
                    "- The document may contain only images or diagrams\n"
                    "- Use OCR software if the images contain text\n"
                    "- Try opening the document in Word and copy-paste the content\n\n"
                    "=" * 60
                )
                with open(output_path, "w", encoding="utf-8") as f:
                    f.write(return_text)
                return output_path
            else:
                raise Exception("Document is empty or contains no text")

        with open(output_path, "w", encoding="utf-8") as f:
            f.write("\n\n".join(text_content))

        logger.info(f"DOCX to TXT converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"DOCX to TXT conversion failed: {str(e)}")


def docx_to_html(input_path, output_path):
    """Convert DOCX to HTML"""
    try:
        doc = Document(input_path)
        has_images = False

        # Check for images
        for rel in doc.part.rels.values():
            if "image" in rel.target_ref:
                has_images = True
                break

        html_parts = [
            "<!DOCTYPE html>",
            '<html lang="en">',
            "<head>",
            '<meta charset="UTF-8">',
            '<meta name="viewport" content="width=device-width, initial-scale=1.0">',
            "<title>Converted Document</title>",
            "<style>",
            "body { font-family: Arial, sans-serif; max-width: 800px; margin: 40px auto; padding: 20px; line-height: 1.6; }",
            "p { margin: 15px 0; }",
            ".warning { background: #fff3cd; border: 2px solid #ffc107; padding: 20px; margin-bottom: 30px; border-radius: 8px; color: #856404; }",
            "</style>",
            "</head>",
            "<body>",
        ]

        has_content = False

        for para in doc.paragraphs:
            if para.text.strip():
                text = (
                    para.text.replace("&", "&amp;")
                    .replace("<", "&lt;")
                    .replace(">", "&gt;")
                )
                html_parts.append(f"<p>{text}</p>")
                has_content = True

        if not has_content and has_images:
            html_parts.append('<div class="warning">')
            html_parts.append("<h2>IMAGE-BASED DOCUMENT DETECTED</h2>")
            html_parts.append(
                "<p>This document contains images but no extractable text.</p>"
            )
            html_parts.append("</div>")
            has_content = True

        html_parts.extend(["</body>", "</html>"])

        if not has_content:
            raise Exception("Document is empty or contains no text")

        with open(output_path, "w", encoding="utf-8") as f:
            f.write("\n".join(html_parts))

        logger.info(f"DOCX to HTML converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"DOCX to HTML conversion failed: {str(e)}")


def docx_to_pdf(input_path, output_path):
    """Convert DOCX to PDF"""
    try:
        doc = Document(input_path)
        pdf_doc = SimpleDocTemplate(output_path, pagesize=letter)
        styles = getSampleStyleSheet()
        story = []

        for para in doc.paragraphs:
            if para.text.strip():
                try:
                    text = para.text.strip()
                    p = Paragraph(text, styles["Normal"])
                    story.append(p)
                    story.append(Spacer(1, 0.2 * inch))
                except Exception as e:
                    logger.warning(f"Paragraph conversion issue: {e}")
                    safe_text = para.text.encode("ascii", "ignore").decode("ascii")
                    if safe_text.strip():
                        p = Paragraph(safe_text, styles["Normal"])
                        story.append(p)
                        story.append(Spacer(1, 0.2 * inch))

        if not story:
            raise Exception("Document is empty or contains no text")

        pdf_doc.build(story)
        logger.info(f"DOCX to PDF converted: {output_path}")
        return output_path

    except Exception as e:
        logger.warning(f"Primary DOCX to PDF failed, trying fallback: {e}")
        return docx_to_pdf_fallback(input_path, output_path)


def docx_to_pdf_fallback(input_path, output_path):
    """Fallback DOCX to PDF converter"""
    try:
        doc = Document(input_path)
        c = canvas.Canvas(output_path, pagesize=letter)
        width, height = letter
        y = height - 50
        has_content = False

        for para in doc.paragraphs:
            text = para.text.strip()
            if text:
                has_content = True
                words = text.split()
                line = ""

                for word in words:
                    test_line = f"{line} {word}" if line else word
                    if len(test_line) < 80:
                        line = test_line
                    else:
                        if y < 50:
                            c.showPage()
                            y = height - 50
                        try:
                            c.drawString(50, y, line)
                        except:
                            safe_line = line.encode("ascii", "ignore").decode("ascii")
                            c.drawString(50, y, safe_line[:90])
                        y -= 15
                        line = word

                if line:
                    if y < 50:
                        c.showPage()
                        y = height - 50
                    try:
                        c.drawString(50, y, line)
                    except:
                        safe_line = line.encode("ascii", "ignore").decode("ascii")
                        c.drawString(50, y, safe_line[:90])
                    y -= 20

        if not has_content:
            raise Exception("Document is empty")

        c.save()
        logger.info(f"DOCX to PDF (fallback) converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"DOCX to PDF fallback conversion failed: {str(e)}")


# ============= TXT CONVERTERS =============


def txt_to_pdf(input_path, output_path):
    """Convert TXT to PDF"""
    try:
        with open(input_path, "r", encoding="utf-8") as f:
            text = f.read()

        if not text.strip():
            raise Exception("Text file is empty")

        pdf_doc = SimpleDocTemplate(output_path, pagesize=letter)
        styles = getSampleStyleSheet()
        story = []

        for line in text.split("\n"):
            if line.strip():
                try:
                    p = Paragraph(line.strip(), styles["Normal"])
                    story.append(p)
                    story.append(Spacer(1, 0.1 * inch))
                except:
                    safe_line = line.encode("ascii", "ignore").decode("ascii")
                    if safe_line.strip():
                        p = Paragraph(safe_line, styles["Normal"])
                        story.append(p)
                        story.append(Spacer(1, 0.1 * inch))

        if not story:
            raise Exception("No content to convert")

        pdf_doc.build(story)
        logger.info(f"TXT to PDF converted: {output_path}")
        return output_path

    except Exception as e:
        raise Exception(f"TXT to PDF conversion failed: {str(e)}")


def txt_to_docx(input_path, output_path):
    """Convert TXT to DOCX"""
    try:
        doc = Document()

        with open(input_path, "r", encoding="utf-8") as f:
            content = f.read()

        if not content.strip():
            raise Exception("Text file is empty")

        for line in content.split("\n"):
            doc.add_paragraph(line)

        doc.save(output_path)
        logger.info(f"TXT to DOCX converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"TXT to DOCX conversion failed: {str(e)}")


def txt_to_html(input_path, output_path):
    """Convert TXT to HTML"""
    try:
        with open(input_path, "r", encoding="utf-8") as f:
            text = f.read()

        if not text.strip():
            raise Exception("Text file is empty")

        html_parts = [
            "<!DOCTYPE html>",
            '<html lang="en">',
            "<head>",
            '<meta charset="UTF-8">',
            '<meta name="viewport" content="width=device-width, initial-scale=1.0">',
            "<title>Converted Text</title>",
            "<style>",
            "body { font-family: monospace; max-width: 800px; margin: 40px auto; padding: 20px; line-height: 1.6; white-space: pre-wrap; }",
            "</style>",
            "</head>",
            "<body>",
            text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"),
            "</body>",
            "</html>",
        ]

        with open(output_path, "w", encoding="utf-8") as f:
            f.write("\n".join(html_parts))

        logger.info(f"TXT to HTML converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"TXT to HTML conversion failed: {str(e)}")


# ============= HTML CONVERTERS =============


def html_to_txt(input_path, output_path):
    """Convert HTML to TXT"""
    try:
        with open(input_path, "r", encoding="utf-8") as f:
            html = f.read()

        text = strip_tags(html)
        text = re.sub(r"\n\s*\n", "\n\n", text)
        text = text.strip()

        if not text:
            raise Exception("HTML file contains no text")

        with open(output_path, "w", encoding="utf-8") as f:
            f.write(text)

        logger.info(f"HTML to TXT converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"HTML to TXT conversion failed: {str(e)}")


def html_to_pdf(input_path, output_path):
    """Convert HTML to PDF"""
    try:
        with open(input_path, "r", encoding="utf-8") as f:
            html = f.read()

        text = strip_tags(html)
        text = re.sub(r"\n\s*\n", "\n\n", text)
        text = text.strip()

        if not text:
            raise Exception("HTML file contains no text")

        pdf_doc = SimpleDocTemplate(output_path, pagesize=letter)
        styles = getSampleStyleSheet()
        story = []

        for line in text.split("\n"):
            if line.strip():
                try:
                    p = Paragraph(line.strip(), styles["Normal"])
                    story.append(p)
                    story.append(Spacer(1, 0.1 * inch))
                except:
                    safe_line = line.encode("ascii", "ignore").decode("ascii")
                    if safe_line.strip():
                        p = Paragraph(safe_line, styles["Normal"])
                        story.append(p)
                        story.append(Spacer(1, 0.1 * inch))

        pdf_doc.build(story)
        logger.info(f"HTML to PDF converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"HTML to PDF conversion failed: {str(e)}")


def html_to_docx(input_path, output_path):
    """Convert HTML to DOCX"""
    try:
        with open(input_path, "r", encoding="utf-8") as f:
            html = f.read()

        text = strip_tags(html)
        text = re.sub(r"\n\s*\n", "\n\n", text)
        text = text.strip()

        if not text:
            raise Exception("HTML file contains no text")

        doc = Document()
        for line in text.split("\n"):
            if line.strip():
                doc.add_paragraph(line.strip())

        doc.save(output_path)
        logger.info(f"HTML to DOCX converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"HTML to DOCX conversion failed: {str(e)}")


# ============= EXCEL/CSV CONVERTERS =============


def excel_to_csv(input_path, output_path):
    """Convert Excel to CSV"""
    try:
        df = pd.read_excel(input_path, engine="openpyxl")
        if df.empty:
            raise Exception("Excel file is empty")
        df.to_csv(output_path, index=False, encoding="utf-8")
        logger.info(f"Excel to CSV converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"Excel to CSV conversion failed: {str(e)}")


def excel_to_json(input_path, output_path):
    """Convert Excel to JSON"""
    try:
        df = pd.read_excel(input_path, engine="openpyxl")
        if df.empty:
            raise Exception("Excel file is empty")
        df.to_json(output_path, orient="records", indent=2, force_ascii=False)
        logger.info(f"Excel to JSON converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"Excel to JSON conversion failed: {str(e)}")


def excel_to_pdf(input_path, output_path):
    """Convert Excel to PDF"""
    try:
        df = pd.read_excel(input_path, engine="openpyxl")

        if df.empty:
            raise Exception("Excel file is empty")

        c = canvas.Canvas(output_path, pagesize=letter)
        width, height = letter
        y = height - 50
        x_start = 50

        headers = df.columns.tolist()
        header_text = " | ".join(str(h)[:20] for h in headers)
        c.setFont("Helvetica-Bold", 10)
        c.drawString(x_start, y, header_text)
        y -= 25

        c.setFont("Helvetica", 9)
        for idx, row in df.iterrows():
            if y < 50:
                c.showPage()
                y = height - 50
                c.setFont("Helvetica", 9)

            row_text = " | ".join(str(v)[:20] for v in row.values)
            try:
                c.drawString(x_start, y, row_text)
            except:
                safe_text = row_text.encode("ascii", "ignore").decode("ascii")
                c.drawString(x_start, y, safe_text)
            y -= 20

        c.save()
        logger.info(f"Excel to PDF converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"Excel to PDF conversion failed: {str(e)}")


def csv_to_excel(input_path, output_path):
    """Convert CSV to Excel"""
    try:
        df = pd.read_csv(input_path, encoding="utf-8")
        if df.empty:
            raise Exception("CSV file is empty")
        df.to_excel(output_path, index=False, engine="openpyxl")
        logger.info(f"CSV to Excel converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"CSV to Excel conversion failed: {str(e)}")


def csv_to_json(input_path, output_path):
    """Convert CSV to JSON"""
    try:
        df = pd.read_csv(input_path, encoding="utf-8")
        if df.empty:
            raise Exception("CSV file is empty")
        df.to_json(output_path, orient="records", indent=2, force_ascii=False)
        logger.info(f"CSV to JSON converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"CSV to JSON conversion failed: {str(e)}")


def csv_to_pdf(input_path, output_path):
    """Convert CSV to PDF"""
    try:
        df = pd.read_csv(input_path, encoding="utf-8")

        if df.empty:
            raise Exception("CSV file is empty")

        c = canvas.Canvas(output_path, pagesize=letter)
        width, height = letter
        y = height - 50
        x_start = 50

        headers = df.columns.tolist()
        header_text = " | ".join(str(h)[:20] for h in headers)
        c.setFont("Helvetica-Bold", 10)
        c.drawString(x_start, y, header_text)
        y -= 25

        c.setFont("Helvetica", 9)
        for idx, row in df.iterrows():
            if y < 50:
                c.showPage()
                y = height - 50
                c.setFont("Helvetica", 9)

            row_text = " | ".join(str(v)[:20] for v in row.values)
            try:
                c.drawString(x_start, y, row_text)
            except:
                safe_text = row_text.encode("ascii", "ignore").decode("ascii")
                c.drawString(x_start, y, safe_text)
            y -= 20

        c.save()
        logger.info(f"CSV to PDF converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"CSV to PDF conversion failed: {str(e)}")


# ============= JSON CONVERTERS =============


def json_to_csv(input_path, output_path):
    """Convert JSON to CSV"""
    try:
        with open(input_path, "r", encoding="utf-8") as f:
            data = json.load(f)

        if not data:
            raise Exception("JSON file is empty")

        df = pd.DataFrame(data)
        df.to_csv(output_path, index=False, encoding="utf-8")
        logger.info(f"JSON to CSV converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"JSON to CSV conversion failed: {str(e)}")


def json_to_excel(input_path, output_path):
    """Convert JSON to Excel"""
    try:
        with open(input_path, "r", encoding="utf-8") as f:
            data = json.load(f)

        if not data:
            raise Exception("JSON file is empty")

        df = pd.DataFrame(data)
        df.to_excel(output_path, index=False, engine="openpyxl")
        logger.info(f"JSON to Excel converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"JSON to Excel conversion failed: {str(e)}")


def json_to_pdf(input_path, output_path):
    """Convert JSON to PDF"""
    try:
        with open(input_path, "r", encoding="utf-8") as f:
            data = json.load(f)

        if not data:
            raise Exception("JSON file is empty")

        c = canvas.Canvas(output_path, pagesize=letter)
        width, height = letter
        y = height - 50

        c.setFont("Helvetica", 10)
        json_text = json.dumps(data, indent=2, ensure_ascii=False)

        for line in json_text.split("\n"):
            if y < 50:
                c.showPage()
                y = height - 50
                c.setFont("Helvetica", 10)

            try:
                c.drawString(50, y, line[:100])
            except:
                safe_line = line.encode("ascii", "ignore").decode("ascii")
                c.drawString(50, y, safe_line[:100])
            y -= 15

        c.save()
        logger.info(f"JSON to PDF converted: {output_path}")
        return output_path
    except Exception as e:
        raise Exception(f"JSON to PDF conversion failed: {str(e)}")
