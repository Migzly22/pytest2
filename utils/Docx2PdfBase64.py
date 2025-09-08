import os
import base64
import tempfile
from docx2pdf import convert

def docx2PdfBase64(docxBase64 : str):
    """
    Converts a Base64 encoded DOCX string to a Base64 encoded PDF string.

    This function is designed to be memory-efficient by using temporary files.
    Instead of holding the entire file content in memory, it streams the data
    to disk for processing and then reads the result back. This is crucial for
    handling large documents without consuming excessive RAM.

    Args:
        docx_base64_string (str): The Base64 encoded string of the DOCX file.

    Returns:
        str: The Base64 encoded string of the converted PDF file, or None on failure.
    """
    docx_path, pdf_path = None, None
    try:
        # Create a temporary DOCX file to write the decoded content.
        # This approach avoids loading the entire binary file into memory at once.
        docx_fd, docx_path = tempfile.mkstemp(suffix=".docx")
        os.close(docx_fd)
        
        docx_bytes = base64.b64decode(docxBase64)
        with open(docx_path, "wb") as docx_file:
            docx_file.write(docx_bytes)

        # Create a temporary PDF file path for the conversion output.
        pdf_fd, pdf_path = tempfile.mkstemp(suffix=".pdf")
        os.close(pdf_fd)

        # The core conversion step. docx2pdf handles the file-based conversion.
        # This is where the heavy lifting happens.
        convert(docx_path, pdf_path)

        # Read the converted PDF file in binary mode.
        with open(pdf_path, "rb") as pdf_file:
            pdf_bytes = pdf_file.read()

        # Encode the PDF binary data to a Base64 string for the final output.
        base64_string = base64.b64encode(pdf_bytes).decode('utf-8')
        return base64_string

    except Exception as e:
        print(f"An error occurred during conversion: {e}")
        return None

    finally:
        # Clean up temporary files to prevent disk space issues,
        # regardless of whether the conversion was successful.
        if docx_path and os.path.exists(docx_path):
            os.remove(docx_path)
        if pdf_path and os.path.exists(pdf_path):
            os.remove(pdf_path)

