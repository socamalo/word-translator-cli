"""Apply translations to Word documents."""

import logging
import os
import shutil
from typing import Callable, Optional

from docx import Document
from docx.text.paragraph import Paragraph

logger = logging.getLogger(__name__)


def _update_paragraph_with_format(
    paragraph: Paragraph, original_text: str, translated_text: str
) -> bool:
    """Update paragraph text while preserving formatting. Returns True if updated."""
    try:
        if not paragraph or not original_text or not translated_text:
            return False

        original_clean = original_text.strip()
        para_clean = paragraph.text.strip()

        if original_clean != para_clean:
            original_normalized = original_clean.replace("\n", " ").replace("\r", "")
            para_normalized = para_clean.replace("\n", " ").replace("\r", "")
            if original_normalized != para_normalized:
                if (
                    len(original_normalized) > 100
                    and original_normalized in para_normalized
                ):
                    logger.debug("Found partial match for long paragraph")
                else:
                    return False

        for run in paragraph.runs:
            run.text = ""

        if paragraph.runs:
            paragraph.runs[0].text = translated_text
        else:
            paragraph.text = translated_text

        return True
    except Exception as e:
        logger.error(f"Error in update_paragraph_with_format: {str(e)}")
        return False


def _update_section_with_translations(section, to_translate: dict) -> int:
    """Update header and footer text in a section. Returns number of successful updates."""
    successful_updates = 0
    try:
        if section.header:
            for paragraph in section.header.paragraphs:
                text = paragraph.text.strip()
                if text in to_translate:
                    if _update_paragraph_with_format(
                        paragraph, text, to_translate[text]
                    ):
                        successful_updates += 1
            for table in section.header.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            text = paragraph.text.strip()
                            if text in to_translate:
                                if _update_paragraph_with_format(
                                    paragraph, text, to_translate[text]
                                ):
                                    successful_updates += 1
        if section.footer:
            for paragraph in section.footer.paragraphs:
                text = paragraph.text.strip()
                if text in to_translate:
                    if _update_paragraph_with_format(
                        paragraph, text, to_translate[text]
                    ):
                        successful_updates += 1
            for table in section.footer.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            text = paragraph.text.strip()
                            if text in to_translate:
                                if _update_paragraph_with_format(
                                    paragraph, text, to_translate[text]
                                ):
                                    successful_updates += 1
    except Exception as e:
        logger.error(f"Error updating section: {str(e)}")
    return successful_updates


def create_translated_document(
    original_path: str,
    target_language: str,
    output_path: Optional[str] = None,
) -> str:
    """
    Create a translated version of the document by copying to output path.
    Returns the path to the new file.
    """
    output_dir = os.path.dirname(original_path)
    filename = os.path.basename(original_path)
    name, ext = os.path.splitext(filename)

    if output_path:
        path = output_path
    else:
        base_name = name.replace(f"_{target_language}", "").rstrip("_")
        path = os.path.join(output_dir, f"{base_name}_{target_language}.docx")

    shutil.copy2(original_path, path)
    return path


def update_document_with_translations(
    docx_path: str,
    translations_json: str,
    target_language: str,
    on_progress: Optional[Callable[[str], None]] = None,
) -> bool:
    """
    Update a Word document with translated text while preserving formatting.
    Does not open the document in Word.
    """
    import json

    try:
        translations = json.loads(translations_json)
        to_translate = translations.get("toTranslate", {})
        logger.info(f"Number of translations to apply: {len(to_translate)}")

        if not to_translate:
            return False

        doc = Document(docx_path)
        successful_updates = 0
        total_elements_processed = 0

        for section_idx, section in enumerate(doc.sections):
            try:
                successful_updates += _update_section_with_translations(
                    section, to_translate
                )
            except Exception as e:
                logger.error(f"Error updating section {section_idx}: {str(e)}")

        for para_idx, paragraph in enumerate(doc.paragraphs):
            try:
                total_elements_processed += 1
                text = paragraph.text.strip()
                if text in to_translate:
                    if _update_paragraph_with_format(
                        paragraph, text, to_translate[text]
                    ):
                        successful_updates += 1
            except Exception as e:
                logger.error(f"Error updating paragraph {para_idx}: {str(e)}")

        for table_idx, table in enumerate(doc.tables):
            try:
                for row in table.rows:
                    for cell in row.cells:
                        total_elements_processed += 1
                        for paragraph in cell.paragraphs:
                            text = paragraph.text.strip()
                            if text in to_translate:
                                if _update_paragraph_with_format(
                                    paragraph, text, to_translate[text]
                                ):
                                    successful_updates += 1
            except Exception as e:
                logger.error(f"Error updating table {table_idx}: {str(e)}")

        if successful_updates > 0:
            doc.save(docx_path)
            if on_progress:
                on_progress(
                    f"Updated {successful_updates} elements out of {total_elements_processed} processed"
                )
            return True
        else:
            logger.warning(
                f"No updates made in {total_elements_processed} processed elements"
            )
            return False

    except Exception as e:
        logger.error(f"Error in update_document_with_translations: {str(e)}")
        return False
