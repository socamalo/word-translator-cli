"""Extract text from Word documents for translation."""

import json
import logging
from typing import Any, Dict, List

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph

logger = logging.getLogger(__name__)


def _extract_text_from_paragraph(paragraph: Paragraph) -> List[Dict[str, Any]]:
    """Extract text from a Word paragraph. Returns a list of text blocks."""
    text_blocks = []
    try:
        text = paragraph.text.strip()
        if text:
            if len(text) > 1000:
                sentences = (
                    text.replace("。", "。\n")
                    .replace("！", "！\n")
                    .replace("？", "？\n")
                    .split("\n")
                )
                for sentence in sentences:
                    if sentence.strip():
                        text_blocks.append(
                            {
                                "text": sentence.strip(),
                                "context": "Paragraph",
                                "style": paragraph.style.name if paragraph.style else "Normal",
                                "element_type": "paragraph",
                            }
                        )
            else:
                text_blocks.append(
                    {
                        "text": text,
                        "context": "Paragraph",
                        "style": paragraph.style.name if paragraph.style else "Normal",
                        "element_type": "paragraph",
                    }
                )
    except Exception as e:
        logger.error(f"Error extracting text from paragraph: {str(e)}")
    return text_blocks


def _extract_text_from_table_cell(cell) -> List[Dict[str, Any]]:
    """Extract text from a table cell. Returns a list of text blocks."""
    text_blocks = []
    try:
        for paragraph in cell.paragraphs:
            text = paragraph.text.strip()
            if text:
                text_blocks.append(
                    {
                        "text": text,
                        "context": "Table Cell",
                        "style": paragraph.style.name if paragraph.style else "Normal",
                        "element_type": "table_cell",
                    }
                )
    except Exception as e:
        logger.error(f"Error extracting text from table cell: {str(e)}")
    return text_blocks


def _extract_text_from_table(table: Table) -> List[Dict[str, Any]]:
    """Extract text from a Word table. Returns a list of text blocks."""
    text_blocks = []
    try:
        for row_idx, row in enumerate(table.rows):
            for col_idx, cell in enumerate(row.cells):
                cell_blocks = _extract_text_from_table_cell(cell)
                for block in cell_blocks:
                    block["row_index"] = row_idx
                    block["col_index"] = col_idx
                text_blocks.extend(cell_blocks)
    except Exception as e:
        logger.error(f"Error extracting text from table: {str(e)}")
    return text_blocks


def _extract_text_from_section(section) -> List[Dict[str, Any]]:
    """Extract text from header and footer in a section. Returns a list of text blocks."""
    text_blocks = []
    try:
        if section.header:
            for paragraph in section.header.paragraphs:
                text = paragraph.text.strip()
                if text:
                    text_blocks.append(
                        {
                            "text": text,
                            "context": "Header",
                            "style": paragraph.style.name if paragraph.style else "Normal",
                            "element_type": "header",
                        }
                    )
            for table in section.header.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            text = paragraph.text.strip()
                            if text:
                                text_blocks.append(
                                    {
                                        "text": text,
                                        "context": "Header Table",
                                        "style": paragraph.style.name if paragraph.style else "Normal",
                                        "element_type": "header_table",
                                    }
                                )
        if section.footer:
            for paragraph in section.footer.paragraphs:
                text = paragraph.text.strip()
                if text:
                    text_blocks.append(
                        {
                            "text": text,
                            "context": "Footer",
                            "style": paragraph.style.name if paragraph.style else "Normal",
                            "element_type": "footer",
                        }
                    )
            for table in section.footer.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            text = paragraph.text.strip()
                            if text:
                                text_blocks.append(
                                    {
                                        "text": text,
                                        "context": "Footer Table",
                                        "style": paragraph.style.name if paragraph.style else "Normal",
                                        "element_type": "footer_table",
                                    }
                                )
    except Exception as e:
        logger.error(f"Error extracting text from section: {str(e)}")
    return text_blocks


def extract_all_text(docx_path: str) -> List[Dict[str, Any]]:
    """
    Extract all text from a Word document (.docx).
    Returns a list of text blocks with their context.
    """
    text_blocks = []
    try:
        doc = Document(docx_path)

        for section in doc.sections:
            section_blocks = _extract_text_from_section(section)
            text_blocks.extend(section_blocks)

        for para_idx, paragraph in enumerate(doc.paragraphs):
            para_blocks = _extract_text_from_paragraph(paragraph)
            for block in para_blocks:
                block["paragraph_index"] = para_idx
            text_blocks.extend(para_blocks)

        for table_idx, table in enumerate(doc.tables):
            table_blocks = _extract_text_from_table(table)
            for block in table_blocks:
                block["table_index"] = table_idx
            text_blocks.extend(table_blocks)

        logger.info(f"Total text blocks extracted: {len(text_blocks)}")
    except Exception as e:
        logger.error(f"Error extracting text from document: {str(e)}")
        raise
    return text_blocks


def text_to_json(text_blocks: List[Dict[str, Any]]) -> str:
    """Convert text blocks to JSON format for translation."""
    to_translate = {}
    for block in text_blocks:
        if block["text"].strip():
            to_translate[block["text"].strip()] = "spaceholder"
    return json.dumps({"toTranslate": to_translate}, ensure_ascii=False, indent=2)


def get_batch_size(text_blocks: List[Dict[str, Any]], target_tokens: int = 6000) -> int:
    """
    Calculate appropriate batch size based on text length and target token count.
    """
    if not text_blocks:
        return 30
    total_chars = sum(len(block["text"]) for block in text_blocks)
    avg_chars_per_block = total_chars / len(text_blocks)
    avg_tokens_per_block = avg_chars_per_block * 2
    batch_size = int(target_tokens / (avg_tokens_per_block + 50))
    return max(10, min(batch_size, 50))
