
import streamlit as st
import tempfile
from pathlib import Path
import code

def main():
    st.set_page_config(page_title="PDF to Word Converter", page_icon="📄")
    st.title("📄 Scanned PDF to Editable Word Converter")
    st.markdown("""
    **Instructions:**
    1. Upload a scanned PDF file.
    2. Wait for the conversion to finish (progress will be shown).
    3. Download the converted Word (.docx) file.
    """)

    uploaded_file = st.file_uploader("Choose a scanned PDF file", type=["pdf"])
    if uploaded_file is not None:
        st.info(f"Selected file: {uploaded_file.name}")
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_path = Path(tmpdir) / uploaded_file.name
            word_path = pdf_path.with_suffix(".docx")
            with open(pdf_path, "wb") as f:
                f.write(uploaded_file.read())
            progress = st.progress(0, text="Starting conversion...")
            try:
                # Patch code.py to allow progress callback if needed, else just show indeterminate progress
                progress.progress(10, text="Running OCR and converting...")
                code.convert_scanned_pdf_to_word(pdf_path, word_path)
                progress.progress(100, text="Conversion complete!")
                with open(word_path, "rb") as f:
                    st.success("Conversion successful! Click below to download the Word file.")
                    st.download_button(
                        label="Download Word file",
                        data=f.read(),
                        file_name=word_path.name,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )
            except Exception as e:
                st.error(f"Conversion failed: {e}")
            finally:
                progress.empty()

    st.markdown("---")
    st.caption("Made with ❤️ using Streamlit. Your files are processed securely and never stored.")

if __name__ == "__main__":
    main()
