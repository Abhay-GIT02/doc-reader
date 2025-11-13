# app.py
import streamlit as st
import os
import sys
import pandas as pd
import json
import tempfile
from pathlib import Path

# Make sure this matches the filename you used for the processor class
# If you saved the class in doc.py, change to: from doc import RobustDocumentProcessor
from doc_read import RobustDocumentProcessor

st.set_page_config(page_title="Document Text Extractor", page_icon="📄", layout="wide")

# --- Session state defaults ---
if 'tesseract_path' not in st.session_state:
    st.session_state.tesseract_path = None
if 'processor' not in st.session_state:
    st.session_state.processor = None
if 'last_results' not in st.session_state:
    st.session_state.last_results = None

st.title("📄 Document Text Extractor")
st.write("Extract text from PDF and Word documents (supports OCR for scanned images)")

# --- Sidebar: Settings ---
with st.sidebar:
    st.header("⚙️ Settings")

    # Tesseract path (Windows)
    if sys.platform == 'win32':
        st.subheader("Tesseract OCR Configuration")
        default_tesseract = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
        if os.path.exists(default_tesseract):
            st.success("✓ Tesseract found at default location")
            st.session_state.tesseract_path = default_tesseract
        else:
            st.warning("⚠️ Tesseract not found at default location")
        custom_path = st.text_input(
            "Tesseract Path (Windows)", 
            value=st.session_state.tesseract_path or "",
            placeholder=r"C:\Program Files\Tesseract-OCR\tesseract.exe",
            help="If Tesseract is not in your PATH, enter the full path to tesseract.exe"
        )
        if custom_path and os.path.exists(custom_path):
            st.session_state.tesseract_path = custom_path
            st.success("✓ Custom Tesseract path set")
        elif custom_path:
            st.error("❌ File not found at this path")

        st.markdown(
            "Don't have Tesseract? Download from: "
            "[Tesseract Wiki](https://github.com/UB-Mannheim/tesseract/wiki)"
        )

    st.divider()

    # Processing options
    use_ocr = st.checkbox(
        "🔍 Use OCR for scanned PDFs",
        value=False,
        help="Enable OCR to extract text from scanned pages and embedded images"
    )

    ocr_quality = st.selectbox(
        "OCR Quality", 
        ["standard", "high"],
        index=0,
        help="Higher quality = slower but more accurate"
    )

    output_format = st.radio("📁 Output Format", ["TXT", "JSON"], index=0)

    debug_mode = st.checkbox("🐞 Debug mode (show extraction excerpts)", value=False)

    st.divider()

    # Last run stats (if available)
    if st.session_state.last_results:
        st.subheader("📊 Last run stats")
        last = st.session_state.last_results
        st.metric("Files Processed", len(last))
        st.metric("Files with Content", sum(1 for r in last if r.get('has_content')))
        st.metric("Total Words", f"{sum(r.get('word_count',0) for r in last):,}")

# --- Processor initialization / re-init helper ---
def create_processor():
    tpath = st.session_state.tesseract_path if sys.platform == 'win32' else None
    try:
        return RobustDocumentProcessor(tesseract_path=tpath)
    except Exception as e:
        st.error(f"Error initializing processor: {e}")
        st.stop()

# (re)create processor if not present or if user supplied a path that wasn't applied previously
if st.session_state.processor is None:
    st.session_state.processor = create_processor()
else:
    # If on Windows and user entered a path after initial creation, re-create to pick it up
    if sys.platform == 'win32' and st.session_state.tesseract_path:
        p = st.session_state.processor
        # If current processor doesn't report tesseract available but a path exists, recreate
        if not getattr(p, 'tesseract_available', False):
            st.session_state.processor = create_processor()

processor = st.session_state.processor

# If user checked OCR but processor doesn't have tesseract, warn and disable OCR flag for processing
if use_ocr and not processor.tesseract_available:
    st.warning("⚠️ OCR requested but Tesseract not available. Processing will continue without OCR.")
    use_ocr = False

# --- Main area: file uploader ---
st.subheader("📤 Upload Documents")
uploaded_files = st.file_uploader(
    "Choose PDF or Word documents",
    type=['pdf', 'docx', 'doc'],
    accept_multiple_files=True,
    help="Supports: PDF (regular & scanned), Word (.docx, .doc)"
)

if uploaded_files:
    st.info(f"📁 Selected {len(uploaded_files)} file(s)")
    with st.expander("View uploaded files"):
        for f in uploaded_files:
            size_mb = len(f.getvalue()) / (1024*1024)
            st.text(f"• {f.name} ({size_mb:.2f} MB)")

    process_button = st.button("🚀 Process Documents", type="primary")

    if process_button:
        results = []
        # Use a temporary directory to store uploaded files (auto-cleaned)
        with tempfile.TemporaryDirectory() as temp_dir:
            st.info("📥 Saving uploaded files to temporary directory...")
            for uploaded_file in uploaded_files:
                dest = os.path.join(temp_dir, uploaded_file.name)
                with open(dest, "wb") as out_f:
                    out_f.write(uploaded_file.getbuffer())

            # Progress bar
            progress = st.progress(0)
            status = st.empty()
            result_container = st.container()

            for i, uploaded_file in enumerate(uploaded_files):
                filename = uploaded_file.name
                file_path = os.path.join(temp_dir, filename)
                status.info(f"⚙️ Processing {i+1}/{len(uploaded_files)}: {filename}")
                progress.progress(int(((i + 1) / len(uploaded_files)) * 100))

                try:
                    # Pass debug flag from UI
                    res = processor.process_document(file_path, use_ocr=use_ocr, ocr_quality=ocr_quality, debug=debug_mode)
                except Exception as e:
                    res = {
                        'filename': filename,
                        'filepath': file_path,
                        'filetype': os.path.splitext(filename)[1].lower(),
                        'file_size_mb': round(os.path.getsize(file_path) / (1024*1024), 2),
                        'content': '',
                        'content_length': 0,
                        'word_count': 0,
                        'has_content': False,
                        'error': str(e),
                        'extraction_method': 'failed'
                    }

                results.append(res)

                # Show per-file status immediately
                with result_container:
                    if res.get('has_content'):
                        st.success(f"✓ {filename} - {res.get('word_count',0)} words extracted")
                    elif res.get('error'):
                        st.error(f"✗ {filename} - Error: {res.get('error')}")
                    else:
                        st.warning(f"⚠ {filename} - No content extracted")

            status.empty()
            progress.empty()

            # Save results to session
            st.session_state.last_results = results

            # Persist results server-side: always save both a .txt (CSV-formatted) and a .json
            try:
                saved_txt = processor.save_results(results, 'csv')  # this writes CSV-formatted content into a .txt (per save_results behavior)
                saved_json = processor.save_results(results, 'json')
                st.info(f"Results saved server-side: {saved_txt}  |  {saved_json}")
            except Exception as e:
                st.error(f"Failed to save server-side results: {e}")

            # Display overall summary
            st.success(f"✅ Processing complete: {len(results)} file(s)")
            col1, col2, col3, col4 = st.columns(4)
            col1.metric("Total Files", len(results))
            col2.metric("Successful", sum(1 for r in results if r.get('has_content')))
            col3.metric("Total Words", f"{sum(r.get('word_count',0) for r in results):,}")
            success_rate = (sum(1 for r in results if r.get('has_content')) / len(results)) * 100
            col4.metric("Success Rate", f"{success_rate:.1f}%")

            # Prepare DataFrame for download / display
            df = pd.DataFrame(results)
            display_cols = [c for c in ['filename', 'filetype', 'content_length', 'word_count', 'ocr_used', 'extraction_method'] if c in df.columns]
            st.subheader("📋 Extraction Summary")
            st.dataframe(df[display_cols], use_container_width=True)

            # Export options
            st.subheader("💾 Download Results")
            if output_format == "TXT":
                # Build a human-readable text summary for download
                summary_lines = []
                for item in results:
                    summary_lines.append("----------------------------------------")
                    summary_lines.append(f"Filename: {item.get('filename')}")
                    summary_lines.append(f"Filetype: {item.get('filetype')}")
                    summary_lines.append(f"Size (MB): {item.get('file_size_mb')}")
                    summary_lines.append(f"Extraction method: {item.get('extraction_method')}")
                    summary_lines.append(f"OCR used: {item.get('ocr_used')}")
                    summary_lines.append("")
                    summary_lines.append("--- Extracted content start ---")
                    summary_lines.append(item.get('content', '') or '')
                    summary_lines.append("--- Extracted content end ---")
                    summary_lines.append("")
                txt_summary = "\n".join(summary_lines)
                st.download_button(
                    "📥 Download TXT",
                    data=txt_summary,
                    file_name=f"extracted_documents_{pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')}.txt",
                    mime="text/plain"
                )
            else:
                json_str = json.dumps(results, indent=2, ensure_ascii=False)
                st.download_button(
                    "📥 Download JSON",
                    data=json_str,
                    file_name=f"extracted_documents_{pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')}.json",
                    mime="application/json"
                )

            # Show content preview and debug excerpts
            st.subheader("📖 Extracted Content Preview")
            for r in results:
                fname = r.get('filename', 'unknown')
                wc = r.get('word_count', 0)
                with st.expander(f"📄 {fname} — {wc} words"):
                    if r.get('error'):
                        st.error(f"Error: {r.get('error')}")
                    content = r.get('content', '') or ''
                    if content:
                        preview_len = 2000
                        if len(content) > preview_len:
                            st.text_area("Content Preview", content[:preview_len] + "\n\n... (truncated)", height=300, key=f"preview_{fname}")
                            st.info(f"Showing first {preview_len} characters of {len(content)} total")
                        else:
                            st.text_area("Full Content", content, height=300, key=f"full_{fname}")
                        # per-file download
                        st.download_button(
                            label="📥 Download this file's extracted text",
                            data=content,
                            file_name=f"{Path(fname).stem}_extracted.txt",
                            mime="text/plain"
                        )
                    else:
                        st.warning("No content extracted from this file")

                    # show extraction method
                    if r.get('extraction_method'):
                        st.caption(f"Extraction method: {r.get('extraction_method')}")

                    # debug excerpt (if debug enabled)
                    if debug_mode and r.get('debug_excerpt'):
                        st.markdown("**Debug excerpt (first 2000 chars):**")
                        st.code(r.get('debug_excerpt'))

# Instructions & tips
st.divider()
with st.expander("📖 Instructions & Tips"):
    st.markdown("""
    **How to use**
    1. Upload PDF or Word documents (multiple allowed).  
    2. (Optional) Enable OCR for scanned PDFs and choose quality.  
    3. Click **Process Documents**.  
    4. Preview results, download per-file text or the CSV/JSON summary.

    **Important system dependencies**
    - For OCR: install **Tesseract** and optionally add its path in the sidebar (Windows).  
    - For pdf->image conversion used by OCR: install **Poppler** (and ensure `pdf2image` can find it).  
    - For `.doc` fallback: installing **pandoc** (for `pypandoc`) or `textract` helps.

    **Debugging tips**
    - If a PDF shows no text but you can select text in a PDF viewer, the extractor should work. If not, enable *Debug mode* to inspect excerpts returned by PyMuPDF/pdfplumber/OCR.
    - If OCR returns garbage, try switching OCR quality to *high* or check if the correct Tesseract language packs are installed.
    """)

st.divider()
st.caption("Built with Streamlit • Powered by PyMuPDF, pdfplumber, and Tesseract OCR")
