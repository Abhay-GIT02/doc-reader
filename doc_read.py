# doc.py
import os
import re
import json
import sys
import io
from typing import List, Dict, Any
import pandas as pd

# Optional libs used at runtime; wrapped in try/except where used
try:
    import fitz  # PyMuPDF
except Exception:
    fitz = None

try:
    import pdfplumber
except Exception:
    pdfplumber = None

# pdf2image, pytesseract, pypandoc, textract, Pillow, cv2 etc are imported in functions as needed

class RobustDocumentProcessor:
    def __init__(self, tesseract_path: str = None):
        self.supported_formats = ['.pdf', '.docx', '.doc']
        self.tesseract_available = False

        # Try to configure Tesseract if path provided
        if tesseract_path:
            try:
                import pytesseract
                pytesseract.pytesseract.tesseract_cmd = tesseract_path
                self.tesseract_available = self.check_tesseract_installation()
            except Exception:
                self.tesseract_available = False
        else:
            self.tesseract_available = self.check_tesseract_installation()

    # ---------------------------
    # Word extraction
    # ---------------------------
    def extract_text_from_docx(self, file_path: str) -> str:
        """Extract text from .docx or .doc using multiple fallbacks."""
        ext = os.path.splitext(file_path)[1].lower()

        # 1) Try docx2txt (works for many docx)
        try:
            import docx2txt
            text = docx2txt.process(file_path)
            if text and text.strip():
                return self.clean_text(text)
        except Exception:
            pass

        # 2) python-docx for .docx specifically
        if ext == '.docx':
            try:
                from docx import Document
                doc = Document(file_path)
                parts = []
                for p in doc.paragraphs:
                    if p.text and p.text.strip():
                        parts.append(p.text)
                for table in doc.tables:
                    for row in table.rows:
                        row_text = [cell.text for cell in row.cells if cell.text and cell.text.strip()]
                        if row_text:
                            parts.append('[TABLE] ' + ' | '.join(row_text))
                txt = "\n".join(parts)
                if txt and txt.strip():
                    # If we have little text but images exist, try OCRing images embedded in the .docx
                    cleaned = self.clean_text(txt)
                    if len(cleaned.strip()) < 50 and self.tesseract_available:
                        try:
                            # extract images from docx (word/media/*) and OCR them
                            import zipfile, tempfile
                            ocr_texts = []
                            with zipfile.ZipFile(file_path) as z:
                                for name in z.namelist():
                                    if name.startswith('word/media/') and not name.endswith('/'):
                                        data = z.read(name)
                                        try:
                                            from PIL import Image
                                            import io
                                            img = Image.open(io.BytesIO(data))
                                            img_text = self.extract_text_with_ocr_from_image(img)
                                            if img_text and img_text.strip():
                                                ocr_texts.append(img_text.strip())
                                        except Exception:
                                            continue
                            if ocr_texts:
                                return self.clean_text(cleaned + '\n\n' + '\n\n'.join(ocr_texts))
                        except Exception:
                            pass
                    return cleaned
            except Exception:
                # fallthrough to other fallbacks
                pass

        # 3) pypandoc fallback (works for .doc and .docx if pandoc installed)
        try:
            import pypandoc
            try:
                txt = pypandoc.convert_file(file_path, 'plain')
                if txt and txt.strip():
                    return self.clean_text(txt)
            except Exception:
                # pypandoc may require system pandoc binary
                pass
        except Exception:
            pass

        # 4) textract as last resort (requires native deps)
        try:
            import textract
            raw = textract.process(file_path)
            if isinstance(raw, (bytes, bytearray)):
                txt = raw.decode('utf-8', errors='ignore')
            else:
                txt = str(raw)
            if txt and txt.strip():
                return self.clean_text(txt)
        except Exception:
            pass

        return "⚠️ No text found in Word file using available extractors. Consider converting .doc to .docx or installing pypandoc/textract."

    # ---------------------------
    # PDF extraction (robust)
    # ---------------------------
    def extract_text_from_pdf(self, file_path: str, use_ocr: bool = False, ocr_quality: str = 'standard', debug: bool = False) -> str:
        """
        Robust multi-strategy PDF extraction:
        - PyMuPDF (fitz): try 'text', 'blocks', 'dict' spans
        - pdfplumber: extract_text(layout=True), words, tables
        - Optional OCR escalation (pdf2image -> pytesseract) when text is insufficient
        """
        # If fitz not available, return helpful error
        if fitz is None:
            return "Error: PyMuPDF (fitz) is not installed. Install with: pip install PyMuPDF"

        # If OCR requested but not available, warn and proceed without OCR
        if use_ocr and not self.tesseract_available:
            print("❌ OCR requested but Tesseract not available - proceeding without OCR")
            use_ocr = False

        # Try opening with PyMuPDF and check encryption
        fitz_text = ""
        plumber_text = ""
        try:
            doc = fitz.open(file_path)
        except Exception as e:
            return f"Error opening PDF with PyMuPDF: {e}"

        try:
            if doc.is_encrypted:
                try:
                    # try empty password
                    doc.authenticate('')
                except Exception:
                    doc.close()
                    return "⚠️ PDF is encrypted. Cannot extract text without a password."

            all_text_fitz = []
            for page_num in range(len(doc)):
                page = doc[page_num]
                page_text_parts = []

                # Strategy A: simple text extraction
                try:
                    text_simple = page.get_text("text") or ""
                    if text_simple and text_simple.strip():
                        page_text_parts.append(text_simple.strip())
                except Exception:
                    pass

                # Strategy B: blocks
                try:
                    blocks = page.get_text("blocks") or []
                    block_texts = []
                    for block in blocks:
                        # block format: (x0, y0, x1, y1, "text", block_no, block_type)
                        if len(block) >= 5 and isinstance(block[4], str) and block[4].strip():
                            block_texts.append(block[4].strip())
                    if block_texts:
                        page_text_parts.append("\n".join(block_texts))
                except Exception:
                    pass

                # Strategy C: dict -> spans
                try:
                    d = page.get_text("dict")
                    if d and 'blocks' in d:
                        span_texts = []
                        for b in d.get('blocks', []):
                            for line in b.get('lines', []):
                                for span in line.get('spans', []):
                                    t = span.get('text')
                                    if t and t.strip():
                                        span_texts.append(t)
                        if span_texts:
                            page_text_parts.append(" ".join(span_texts))
                except Exception:
                    pass

                # Embedded images OCR if requested
                if use_ocr:
                    try:
                        image_list = page.get_images(full=True)
                        for img_idx, img_info in enumerate(image_list):
                            try:
                                xref = img_info[0]
                                base_image = doc.extract_image(xref)
                                image_bytes = base_image.get("image")
                                if image_bytes:
                                    from PIL import Image
                                    image = Image.open(io.BytesIO(image_bytes))
                                    image_text = self.extract_text_with_ocr_from_image(image, ocr_quality)
                                    if image_text and image_text.strip():
                                        page_text_parts.append(f"[Embedded Image {img_idx+1} OCR]:\n{image_text.strip()}")
                            except Exception:
                                # continue even if an image fails
                                pass
                    except Exception:
                        pass

                if page_text_parts:
                    all_text_fitz.append(f"--- Page {page_num + 1} ---\n" + "\n\n".join(page_text_parts))
                else:
                    all_text_fitz.append(f"--- Page {page_num + 1} ---\n[No text found with PyMuPDF]")

            fitz_text = "\n\n".join(all_text_fitz)
        finally:
            doc.close()

        # reset OCR flag for this run
        self._last_ocr_used = False

        # If fitz produced good text (not coordinate-like), return it
        if len(fitz_text.strip()) > 100 and not self._is_coordinate_data(fitz_text, debug=debug):
            return self.clean_text(fitz_text)

        # Try pdfplumber (if available)
        if pdfplumber is not None:
            try:
                all_text_plumber = []
                with pdfplumber.open(file_path) as pdf:
                    for page_num, page in enumerate(pdf.pages, 1):
                        try:
                            page_text = page.extract_text(layout=True) or ""
                            if not page_text or len(page_text.strip()) < 10:
                                page_text = page.extract_text() or ""
                            if not page_text or len(page_text.strip()) < 10:
                                # try words
                                words = page.extract_words()
                                if words:
                                    page_text = " ".join(w.get('text', '') for w in words)
                                else:
                                    # try tables
                                    tables = page.extract_tables()
                                    if tables:
                                        table_lines = []
                                        for t in tables:
                                            for row in t:
                                                table_lines.append(" | ".join([c if c else "" for c in row]))
                                        page_text = "\n".join(table_lines)
                            if page_text and page_text.strip():
                                all_text_plumber.append(f"--- Page {page_num} ---\n{page_text}")
                            else:
                                all_text_plumber.append(f"--- Page {page_num} ---\n[No text found with pdfplumber]")
                        except Exception as e:
                            all_text_plumber.append(f"--- Page {page_num} ---\n[pdfplumber error: {e}]")
                plumber_text = "\n\n".join(all_text_plumber)
            except Exception as e:
                if debug:
                    print("pdfplumber failed:", e)
                plumber_text = ""
        else:
            if debug:
                print("pdfplumber not installed; skipping pdfplumber fallback.")

        if len(plumber_text.strip()) > 100 and not self._is_coordinate_data(plumber_text, debug=debug):
            return self.clean_text(plumber_text)

        # If neither produced good results and Tesseract is available, escalate to OCR
        if (self.tesseract_available and (not fitz_text.strip() or self._is_coordinate_data(fitz_text, debug=debug) or not plumber_text.strip())):
            if debug:
                print("Escalating to OCR because text appears insufficient or coordinate-like.")
            ocr_text = self.extract_text_with_ocr(file_path, ocr_quality)
            # mark that OCR actually ran
            self._last_ocr_used = True
            if ocr_text and len(ocr_text.strip()) > 50:
                return self.clean_text(ocr_text)

        # Return the best available non-empty candidate
        candidates = [(fitz_text, 'fitz'), (plumber_text, 'pdfplumber')]
        best_text = ""
        best_name = None
        for txt, name in candidates:
            if txt and len(txt.strip()) > len(best_text.strip()):
                best_text = txt
                best_name = name

        if best_text and best_text.strip() and not self._is_coordinate_data(best_text, debug=debug):
            return self.clean_text(best_text)

        # Final fallback messages
        if best_text and best_text.strip():
            # If it's coordinate-like but non-empty, return trimmed result so user can see it (debug helps)
            return self.clean_text(best_text)

        return "⚠️ No extractable text found in PDF. Try enabling OCR or check whether the PDF is scanned/image-based."

    # ---------------------------
    # OCR helpers
    # ---------------------------
    def extract_text_with_ocr(self, file_path: str, ocr_quality: str = 'standard') -> str:
        """Run OCR over each PDF page using pdf2image + pytesseract with preprocessing."""
        # Lazy imports & helpful error messages
        try:
            import pytesseract
            from pdf2image import convert_from_path
            from PIL import Image, ImageEnhance
            import cv2
            import numpy as np
        except Exception as e:
            return f"OCR libraries missing or misconfigured. Install: pytesseract, pdf2image, pillow, opencv-python. Error: {e}"

        dpi = 300 if ocr_quality == 'standard' else 400

        try:
            images = convert_from_path(file_path, dpi=dpi)
        except Exception as e:
            return f"PDF to image conversion failed (pdf2image/poppler issue): {e}"

        ocr_results = []
        for i, image in enumerate(images):
            try:
                # Preprocessing pipeline
                opencv_image = cv2.cvtColor(np.array(image), cv2.COLOR_RGB2BGR)
                gray = cv2.cvtColor(opencv_image, cv2.COLOR_BGR2GRAY)
                # adaptive thresholding may help for uneven lighting
                binary = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, 11, 2)
                denoised = cv2.fastNlMeansDenoising(binary)
                pil_img = Image.fromarray(denoised)
                enhancer = ImageEnhance.Contrast(pil_img)
                pil_img = enhancer.enhance(1.5)

                config = '--oem 3 --psm 3 -l eng' if ocr_quality == 'standard' else '--oem 3 --psm 1 -l eng'
                page_text = pytesseract.image_to_string(pil_img, config=config)
                if page_text and page_text.strip():
                    ocr_results.append(f"--- Page {i+1} (OCR) ---\n{page_text.strip()}")
            except Exception:
                # Best-effort: try raw pytesseract on original image
                try:
                    import pytesseract
                    page_text = pytesseract.image_to_string(image)
                    if page_text and page_text.strip():
                        ocr_results.append(f"--- Page {i+1} (OCR fallback) ---\n{page_text.strip()}")
                except Exception:
                    ocr_results.append(f"--- Page {i+1} ---\n[OCR failed]")
        return "\n\n".join(ocr_results) if ocr_results else "No text found with OCR"

    def extract_text_with_ocr_from_image(self, image, ocr_quality: str = 'standard') -> str:
        """OCR helper for single PIL image (used for embedded images)."""
        try:
            import pytesseract
            import cv2
            import numpy as np
            from PIL import ImageEnhance
        except Exception:
            return ""

        try:
            opencv_image = cv2.cvtColor(np.array(image), cv2.COLOR_RGB2BGR)
            gray = cv2.cvtColor(opencv_image, cv2.COLOR_BGR2GRAY)
            binary = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, 11, 2)
            denoised = cv2.fastNlMeansDenoising(binary)
            from PIL import Image as PILImage
            enhanced_image = PILImage.fromarray(denoised)
            enhancer = ImageEnhance.Contrast(enhanced_image)
            enhanced_image = enhancer.enhance(1.5)
            config = '--oem 3 --psm 3 -l eng' if ocr_quality == 'standard' else '--oem 3 --psm 1 -l eng'
            text = pytesseract.image_to_string(enhanced_image, config=config)
            return text or ""
        except Exception:
            return ""

    # ---------------------------
    # Utility helpers
    # ---------------------------
    def _is_coordinate_data(self, text: str, debug: bool = False) -> bool:
        """
        Heuristic to detect if a text dump is coordinate-like (many numeric coordinates / tuples)
        This is relaxed to reduce false positives.
        """
        if not text or len(text) < 200:
            return False

        patterns = [
            r'\(\s*\d+\.\d+,\s*\d+\.\d+',   # (123.45, 678.90
            r'\[\s*\(',                     # [(
            r'\),\s*\(',                    # ), (
            r'^\s*\d+\s*\d+\s*\d+',         # lines with many numbers
        ]
        sample = text[:2000]
        coord_count = sum(len(re.findall(p, sample)) for p in patterns)
        if debug:
            print(f"DEBUG: coordinate_count={coord_count}")
            print("DEBUG sample preview:", sample[:500])
        # require a larger number to confidently call it coordinate only
        return coord_count > 25

    def clean_text(self, text: str) -> str:
        """Simple cleaning of whitespace and repeated newlines while preserving paragraph breaks."""
        if not text:
            return ""
        text = re.sub(r'[ \t]+', ' ', text)
        text = re.sub(r'\r\n', '\n', text)
        text = re.sub(r'\n\s*\n', '\n\n', text)
        text = re.sub(r'\n{3,}', '\n\n', text)
        return text.strip()

    def check_tesseract_installation(self) -> bool:
        """Return True if pytesseract and tesseract binary are available."""
        try:
            import pytesseract
            version = pytesseract.get_tesseract_version()
            print(f"✓ Tesseract OCR found: version {version}")
            return True
        except Exception as e:
            if isinstance(e, Exception):
                # Keep message user-friendly
                print("⚠️ Tesseract OCR is not installed or not found.")
                print("Install Tesseract (binary) and the pytesseract Python package.")
            return False

    # ---------------------------
    # Orchestration functions
    # ---------------------------
    def get_file_metadata(self, file_path: str) -> Dict[str, Any]:
        import datetime
        try:
            stat = os.stat(file_path)
            return {
                'file_size_mb': round(stat.st_size / (1024 * 1024), 2),
                'created_date': datetime.datetime.fromtimestamp(stat.st_ctime).strftime('%Y-%m-%d %H:%M:%S'),
                'modified_date': datetime.datetime.fromtimestamp(stat.st_mtime).strftime('%Y-%m-%d %H:%M:%S'),
            }
        except Exception:
            return {'file_size_mb': 0, 'created_date': 'Unknown', 'modified_date': 'Unknown'}

    def process_document(self, file_path: str, use_ocr: bool = False, ocr_quality: str = 'standard', debug: bool = False) -> Dict[str, Any]:
        """Process a single document. Returns a dict with content and metadata."""
        file_ext = os.path.splitext(file_path)[1].lower()
        file_name = os.path.basename(file_path)

        print(f"📄 Processing: {file_name}")

        content = ""
        extraction_method = ""
        error_message = None

        try:
            if file_ext in ('.docx', '.doc'):
                content = self.extract_text_from_docx(file_path)
                extraction_method = "docx2txt/python-docx/pypandoc/textract"
            elif file_ext == '.pdf':
                content = self.extract_text_from_pdf(file_path, use_ocr=use_ocr, ocr_quality=ocr_quality, debug=debug)
                extraction_method = "PyMuPDF + pdfplumber" + (" + OCR" if use_ocr else "")
            else:
                content = f"Unsupported file format: {file_ext}"
                extraction_method = "unsupported"
        except Exception as e:
            content = ""
            error_message = str(e)
            extraction_method = f"failed: {str(e)}"

        metadata = self.get_file_metadata(file_path)

        return {
            'filename': file_name,
            'filepath': file_path,
            'filetype': file_ext,
            'file_size_mb': metadata['file_size_mb'],
            'created_date': metadata['created_date'],
            'modified_date': metadata['modified_date'],
            'extraction_method': extraction_method,
            # 'ocr_used' reflects whether OCR actually ran during extraction
            'ocr_used': bool(getattr(self, '_last_ocr_used', False)) if file_ext == '.pdf' else False,
            'ocr_quality': ocr_quality if (getattr(self, '_last_ocr_used', False) and file_ext == '.pdf') else None,
            'content': content,
            'content_length': len(content),
            'word_count': len(content.split()) if content else 0,
            'has_content': bool(content and content.strip()),
            'error': error_message,
            'debug_excerpt': (content[:2000] + '...') if content and len(content) > 2000 else (content if debug else None),
            'processing_timestamp': pd.Timestamp.now().strftime('%Y-%m-%d %H:%M:%S')
        }

    def process_folder(self, folder_path: str, use_ocr: bool = False, ocr_quality: str = 'standard', output_format: str = 'csv', debug: bool = False) -> List[Dict[str, Any]]:
        """Process all supported documents in a folder."""
        if not os.path.exists(folder_path):
            print(f"❌ Error: Folder path '{folder_path}' does not exist!")
            return []

        supported_files = []
        for filename in os.listdir(folder_path):
            file_ext = os.path.splitext(filename)[1].lower()
            if file_ext in self.supported_formats:
                supported_files.append(os.path.join(folder_path, filename))

        print(f"🔍 Found {len(supported_files)} supported documents")
        if not supported_files:
            return []

        results = []
        for file_path in supported_files:
            result = self.process_document(file_path, use_ocr=use_ocr, ocr_quality=ocr_quality, debug=debug)
            results.append(result)

        if results:
            output_file = self.save_results(results, output_format)
            print(f"✅ Results saved to: {output_file}")

        self.print_summary(results)
        return results

    def save_results(self, data: List[Dict[str, Any]], output_format: str = 'csv') -> str:
        timestamp = pd.Timestamp.now().strftime("%Y%m%d_%H%M%S")
        if output_format.lower() == 'csv':
            # Save CSV-formatted content into a .txt file as requested
            output_file = f'extracted_documents_{timestamp}.txt' 
            df = pd.DataFrame(data)
            # write CSV content into a .txt file (comma-separated values, UTF-8-sig)
            df.to_csv(output_file, index=False, encoding='utf-8-sig')
        elif output_format.lower() == 'txt':
            # Human-readable plain text report: one section per document
            output_file = f'extracted_documents_{timestamp}.txt'
            lines = []
            for item in data:
                lines.append("----------------------------------------")
                lines.append(f"Filename: {item.get('filename')}")
                lines.append(f"Filepath: {item.get('filepath')}")
                lines.append(f"Filetype: {item.get('filetype')}")
                lines.append(f"Size (MB): {item.get('file_size_mb')}")
                lines.append(f"Created: {item.get('created_date')}")
                lines.append(f"Modified: {item.get('modified_date')}")
                lines.append(f"Extraction method: {item.get('extraction_method')}")
                lines.append(f"OCR used: {item.get('ocr_used')}")
                lines.append("")
                lines.append("--- Extracted content start ---")
                content = item.get('content') or ''
                # Ensure content is string
                if not isinstance(content, str):
                    try:
                        content = json.dumps(content, ensure_ascii=False)
                    except Exception:
                        content = str(content)
                lines.append(content)
                lines.append("--- Extracted content end ---")
                lines.append("")
            with open(output_file, 'w', encoding='utf-8') as f:
                f.write('\n'.join(lines))
        else:
            output_file = f'extracted_documents_{timestamp}.json'
            with open(output_file, 'w', encoding='utf-8') as f:
                json.dump(data, f, indent=2, ensure_ascii=False)
        return output_file

    def print_summary(self, results: List[Dict[str, Any]]):
        total_files = len(results)
        files_with_content = sum(1 for r in results if r.get('has_content'))
        total_words = sum(r.get('word_count', 0) for r in results)
        total_size = sum(r.get('file_size_mb', 0) for r in results)
        files_with_errors = sum(1 for r in results if r.get('error'))

        print(f"\n📊 Processing Summary:")
        print(f"   Total files processed: {total_files}")
        print(f"   Files with extracted content: {files_with_content}")
        print(f"   Files with errors: {files_with_errors}")
        print(f"   Total words extracted: {total_words:,}")
        print(f"   Total file size: {total_size:.2f} MB")
        if total_files > 0:
            print(f"   Success rate: {(files_with_content/total_files)*100:.1f}%")

# ---------------------------
# If run as script for quick CLI tests
# ---------------------------
def main():
    print("🚀 Robust Document Text Extractor (CLI)")
    print("=" * 60)

    # Basic Tesseract detection on Windows
    tesseract_path = None
    if sys.platform == 'win32':
        default_path = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
        if os.path.exists(default_path):
            tesseract_path = default_path
        else:
            custom = input("Enter Tesseract path (or press Enter to skip OCR): ").strip()
            if custom and os.path.exists(custom):
                tesseract_path = custom

    processor = RobustDocumentProcessor(tesseract_path=tesseract_path)

    folder_path = input("Enter folder path containing documents: ").strip()
    if not os.path.exists(folder_path):
        print("❌ Folder does not exist. Exiting.")
        return

    use_ocr_input = input("Use OCR for scanned PDFs? (y/n) [n]: ").strip().lower()
    use_ocr = (use_ocr_input == 'y') and processor.tesseract_available
    if use_ocr_input == 'y' and not processor.tesseract_available:
        print("⚠️ OCR requested but Tesseract not available. Continuing without OCR.")

    ocr_quality = 'standard'
    if use_ocr:
        q = input("OCR quality (standard/high) [standard]: ").strip().lower()
        if q == 'high':
            ocr_quality = 'high'

    output_format = input("Output format (csv/json) [csv]: ").strip().lower() or 'csv'
    debug_input = input("Enable debug mode (show excerpts) (y/n) [n]: ").strip().lower()
    debug = debug_input == 'y'

    print("\n🔄 Starting processing...\n")
    results = processor.process_folder(folder_path, use_ocr=use_ocr, ocr_quality=ocr_quality, output_format=output_format, debug=debug)
    print("\nDone.")

if __name__ == "__main__":
    main()
