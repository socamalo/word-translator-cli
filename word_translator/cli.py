"""CLI entry point for Word Translator."""

import asyncio
import json
import logging
import os
import sys
from typing import Any, Dict

import typer

from word_translator import __version__

try:
    _VERSION = __version__
except Exception:
    _VERSION = "0.1.0"

_HELP_EPILOG = """
VERSION:
  Use --version or -V to print version and exit.

EXAMPLES:
  word-translator input.docx
  word-translator input.docx --target zh
  word-translator input.docx -t ja -o output_ja.docx
  word-translator report.docx -t zh -l shorter
  word-translator input.docx -t en --verbose

SUPPORTED LANGUAGES:
  zh, en, ru, ja, ko, es, fr, de, it, pt

LENGTH MODES:
  same         Keep translation length similar to original (default)
  shorter      Make translation ~50% shorter
  extreme_short  Ultra condensed (~75% shorter)
  longer       Expand with richer details

ENVIRONMENT:
  DEEPSEEK_API_KEY  DeepSeek API key (required unless --api-key is used)

EXIT CODES:
  0  Success
  1  Error (missing API key, file not found, invalid input, translation failure)

INPUT/OUTPUT:
  Input must be a .docx file that exists. .doc is supported on Windows only
  when Microsoft Word and pywin32 are installed. Output path is auto-derived
  from input (e.g. input_en.docx) if --output is omitted.
"""

app = typer.Typer(
    name="word-translator",
    help="Translate Word documents using AI (DeepSeek). Usage: word-translator <input.docx> [OPTIONS]",
)


def _version_callback(value: bool) -> None:
    if value:
        typer.echo(f"word-translator {_VERSION}")
        raise typer.Exit(0)


def setup_logging(verbose: bool) -> None:
    """Configure logging based on verbosity."""
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(
        level=level,
        format="[%(asctime)s][%(levelname)s] %(message)s",
        datefmt="%H:%M:%S",
    )


async def translate_file(
    input_path: str,
    api_key: str,
    target_language: str = "en",
    source_language: str = "auto",
    text_length: str = "same",
    output_path: str | None = None,
    verbose: bool = False,
) -> Dict[str, Any]:
    """
    Translate a Word document file.
    Returns Dict with success, original_file, translated_file, error, etc.
    """
    from word_translator.doc_convert import convert_doc_to_docx, convert_docx_to_doc
    from word_translator.extract import extract_all_text, get_batch_size, text_to_json
    from word_translator.translate import translate_batch
    from word_translator.update import create_translated_document, update_document_with_translations

    def report(msg: str) -> None:
        if verbose:
            print(msg, file=sys.stderr)

    original_is_doc = input_path.lower().endswith(".doc")
    docx_path = input_path

    try:
        if original_is_doc:
            report("Converting .doc to .docx...")
            converted = convert_doc_to_docx(input_path)
            if not converted:
                return {
                    "success": False,
                    "error": ".doc conversion requires Windows with Microsoft Word and pywin32 installed. Install with: uv tool install .[doc]",
                }
            docx_path = converted
            report(f"Converted to {docx_path}")

        report(f"Starting translation: source={source_language}, target={target_language}, length={text_length}")

        translated_path = create_translated_document(
            docx_path, target_language, output_path
        )
        if not translated_path:
            return {"success": False, "error": "Failed to create output file"}

        report(f"Created output file: {translated_path}")

        report("Extracting text blocks...")
        text_blocks = extract_all_text(docx_path)
        report(f"Extraction complete: {len(text_blocks)} blocks")

        if not text_blocks:
            if os.path.exists(translated_path):
                os.remove(translated_path)
            return {
                "success": False,
                "error": "No translatable text found in document",
            }

        batch_size = get_batch_size(text_blocks)
        total_batches = (len(text_blocks) + batch_size - 1) // batch_size
        report(f"Processing {len(text_blocks)} blocks in {total_batches} batches")

        semaphore = asyncio.Semaphore(6)
        all_translations = {}

        for i in range(0, len(text_blocks), batch_size):
            batch = text_blocks[i : i + batch_size]
            batch_index = i // batch_size
            report(f"Translating batch {batch_index + 1}/{total_batches}")

            json_template = text_to_json(batch)
            translated_text = await translate_batch(
                json_template,
                api_key=api_key,
                source_language=source_language,
                target_language=target_language,
                text_length=text_length,
            )

            if translated_text:
                try:
                    translations = json.loads(translated_text).get("toTranslate", {})
                    all_translations.update(translations)
                except json.JSONDecodeError as e:
                    report(f"JSON parse error for batch {batch_index + 1}: {e}")

        if not all_translations:
            if os.path.exists(translated_path):
                os.remove(translated_path)
            return {"success": False, "error": "Translation failed"}

        final_translations = {"toTranslate": all_translations}
        final_json = json.dumps(final_translations, ensure_ascii=False, indent=2)

        report("Updating document with translations...")
        update_success = update_document_with_translations(
            translated_path,
            final_json,
            target_language,
            on_progress=report,
        )

        if not update_success:
            if os.path.exists(translated_path):
                os.remove(translated_path)
            return {
                "success": False,
                "error": "Failed to update document with translations",
            }

        final_path = translated_path
        if original_is_doc:
            report("Converting back to .doc format...")
            doc_path = convert_docx_to_doc(translated_path)
            if doc_path:
                final_path = doc_path
            else:
                report("Warning: Could not convert back to .doc, keeping .docx")

        return {
            "success": True,
            "original_file": input_path,
            "translated_file": final_path,
            "source_language": source_language,
            "target_language": target_language,
            "text_length": text_length,
            "total_blocks": len(text_blocks),
            "translated_blocks": len(all_translations),
        }

    except Exception as e:
        logging.exception("Translation failed")
        return {"success": False, "error": str(e)}


@app.command(epilog=_HELP_EPILOG)
def main(
    input: str = typer.Argument(
        ...,
        help="Path to the Word document (.docx or .doc on Windows). Must exist.",
    ),
    version: bool = typer.Option(
        False,
        "--version",
        "-V",
        help="Print version and exit.",
        callback=_version_callback,
        is_eager=True,
    ),
    target: str = typer.Option(
        "en",
        "--target",
        "-t",
        help="Target language code. Supported: zh, en, ru, ja, ko, es, fr, de, it, pt. Default: en.",
    ),
    source: str = typer.Option(
        "auto",
        "--source",
        "-s",
        help="Source language code. Use 'auto' for detection. Default: auto.",
    ),
    length: str = typer.Option(
        "same",
        "--length",
        "-l",
        help="Length mode: same | shorter | extreme_short | longer. Default: same.",
    ),
    output: str | None = typer.Option(
        None,
        "--output",
        "-o",
        help="Output file path. If omitted, derived from input (e.g. input_en.docx).",
    ),
    api_key: str | None = typer.Option(
        None,
        "--api-key",
        help="DeepSeek API key. Overrides DEEPSEEK_API_KEY env var.",
    ),
    verbose: bool = typer.Option(
        False,
        "--verbose",
        "-v",
        help="Enable verbose logging to stderr.",
    ),
) -> None:
    """Translate a Word document using DeepSeek AI.

    Requires DEEPSEEK_API_KEY or --api-key. Input must be a .docx file
    (or .doc on Windows with Word and pywin32). Extracts text from
    paragraphs, tables, headers, and footers; translates via DeepSeek API;
    saves a new file with preserved formatting.
    """
    setup_logging(verbose)

    key = api_key or os.environ.get("DEEPSEEK_API_KEY")
    if not key:
        typer.echo(
            "Error: API key required. Set DEEPSEEK_API_KEY environment variable "
            "or use --api-key",
            err=True,
        )
        raise typer.Exit(1)

    if not os.path.exists(input):
        typer.echo(f"Error: File not found: {input}", err=True)
        raise typer.Exit(1)

    if not input.lower().endswith((".docx", ".doc")):
        typer.echo("Error: Input must be a .docx or .doc file", err=True)
        raise typer.Exit(1)

    if input.lower().endswith(".doc") and sys.platform != "win32":
        typer.echo(
            "Error: .doc format is supported on Windows only. Use .docx for cross-platform.",
            err=True,
        )
        raise typer.Exit(1)

    valid_lengths = ("same", "shorter", "extreme_short", "longer")
    if length not in valid_lengths:
        typer.echo(
            f"Error: --length must be one of: {', '.join(valid_lengths)}",
            err=True,
        )
        raise typer.Exit(1)

    result = asyncio.run(
        translate_file(
            input_path=input,
            api_key=key,
            target_language=target,
            source_language=source,
            text_length=length,
            output_path=output,
            verbose=verbose,
        )
    )

    if result["success"]:
        typer.echo(f"Success! Translated file: {result['translated_file']}")
        typer.echo(
            f"Translated {result['translated_blocks']} blocks from {result['total_blocks']} total."
        )
    else:
        typer.echo(f"Error: {result['error']}", err=True)
        raise typer.Exit(1)


if __name__ == "__main__":
    app()
