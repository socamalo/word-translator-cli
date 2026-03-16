"""Optional .doc to .docx conversion (Windows + Microsoft Word only)."""

import logging
import os
import sys

logger = logging.getLogger(__name__)

# 16 = wdFormatDocumentDefault (.docx), 0 = wdFormatDocument (.doc)
WD_FORMAT_DOCUMENT_DEFAULT = 16
WD_FORMAT_DOCUMENT = 0


def _get_word_app():
    """Get Word COM application. Returns None if not available."""
    if sys.platform != "win32":
        return None
    try:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        return win32com.client.Dispatch("Word.Application")
    except ImportError:
        logger.debug("pywin32 not installed, .doc conversion unavailable")
        return None
    except Exception as e:
        logger.debug(f"Word COM not available: {e}")
        return None


def convert_doc_to_docx(doc_path: str) -> str | None:
    """
    Convert .doc file to .docx format using Word COM object.
    Requires Windows with Microsoft Word and pywin32 installed.
    Returns the path to the converted .docx file, or None on failure.
    """
    if sys.platform != "win32":
        return None
    try:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        word_app = win32com.client.Dispatch("Word.Application")
        word_app.Visible = False

        docx_path = os.path.splitext(doc_path)[0] + ".docx"
        try:
            doc = word_app.Documents.Open(os.path.abspath(doc_path))
            doc.SaveAs2(docx_path, WD_FORMAT_DOCUMENT_DEFAULT)
            doc.Close()
            logger.info(f"Converted {doc_path} to {docx_path}")
            return docx_path
        except Exception as e:
            logger.error(f"Error during .doc to .docx conversion: {str(e)}")
            raise
        finally:
            word_app.Quit()
            pythoncom.CoUninitialize()
    except ImportError:
        return None
    except Exception as e:
        logger.error(f"Failed to convert .doc to .docx: {str(e)}")
        return None


def convert_docx_to_doc(docx_path: str) -> str | None:
    """
    Convert .docx file to .doc format using Word COM object.
    Requires Windows with Microsoft Word and pywin32 installed.
    Returns the path to the converted .doc file, or None on failure.
    """
    if sys.platform != "win32":
        return None
    try:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        word_app = win32com.client.Dispatch("Word.Application")
        word_app.Visible = False

        doc_path = os.path.splitext(docx_path)[0] + ".doc"
        try:
            doc = word_app.Documents.Open(docx_path)
            doc.SaveAs(doc_path, WD_FORMAT_DOCUMENT)
            doc.Close()
            os.remove(docx_path)
            logger.info(f"Converted {docx_path} to {doc_path}")
            return doc_path
        except Exception as e:
            logger.error(f"Error during .docx to .doc conversion: {str(e)}")
            raise
        finally:
            word_app.Quit()
            pythoncom.CoUninitialize()
    except ImportError:
        return None
    except Exception as e:
        logger.error(f"Failed to convert .docx to .doc: {str(e)}")
        return None


def is_doc_conversion_available() -> bool:
    """Check if .doc conversion is available (Windows + Word + pywin32)."""
    app = _get_word_app()
    if app is None:
        return False
    try:
        app.Quit()
    except Exception:
        pass
    return True
