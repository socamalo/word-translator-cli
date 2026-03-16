"""Translation logic using DeepSeek API."""

import json
import logging
from typing import List

from openai import AsyncOpenAI

logger = logging.getLogger(__name__)

LANGUAGE_NAMES = {
    "zh": "Chinese (Simplified)",
    "en": "English",
    "ru": "Russian",
    "ja": "Japanese",
    "ko": "Korean (한국어)",
    "es": "Spanish",
    "fr": "French",
    "de": "German",
    "it": "Italian",
    "pt": "Portuguese",
    "auto": "auto-detected",
}

LENGTH_CONTROL_DESC = {
    "same": "Maintain the original length while ensuring accurate translation",
    "shorter": """Make translation ~50% shorter by using concise language:
• Use precise, powerful words instead of lengthy phrases
• Remove descriptive modifiers while keeping core meaning
• Choose shorter synonyms that carry the same weight
• Transform verbose expressions into succinct ones
• Keep the same format and structure as original
• Focus on essential technical information""",
    "extreme_short": """Make translation ~75% shorter through advanced abstraction:
• Identify and keep only the most essential core concept
• Use the most concentrated form of expression
• Abstract specific details into higher-level concepts
• Eliminate all non-critical descriptive elements
• Maintain technical accuracy while being extremely concise
• Keep the same format and structure as original""",
    "longer": "Expand translation with richer technical details while maintaining the original structure",
}


async def translate_batch(
    content_json: str,
    api_key: str,
    source_language: str = "auto",
    target_language: str = "en",
    text_length: str = "same",
) -> str | None:
    """
    Translate a batch of text blocks using DeepSeek API.
    Returns JSON string with translations or None on failure.
    """
    try:
        json_data = json.loads(content_json)
        to_translate_count = len(json_data.get("toTranslate", {}))
    except json.JSONDecodeError as e:
        logger.error(f"Error parsing JSON: {str(e)}")
        return None
    except Exception as e:
        logger.error(f"Unexpected error processing JSON: {str(e)}")
        return None

    source_lang_name = LANGUAGE_NAMES.get(source_language, source_language)
    target_lang_name = LANGUAGE_NAMES.get(target_language, target_language)
    length_desc = LENGTH_CONTROL_DESC.get(
        text_length, "Maintain the original length while ensuring accurate translation"
    )

    system_message = f"""You are an expert translator specializing in technical and business document translation from {source_lang_name} to {target_lang_name}.

CRITICAL OUTPUT FORMAT AND LANGUAGE REQUIREMENT:
YOU TARGET TRANSLATION LANGUAGE IS {target_lang_name}.
YOU MUST RETURN ONLY A VALID JSON OBJECT WITH TRANSLATIONS IN {target_lang_name}.
YOU MUST NOT USE ENGLISH OR ANY OTHER LANGUAGE FOR TRANSLATIONS UNLESS IT IS TECHNICAL TERMS OR ABBREVIATIONS OR UNIT.
YOU MUST TRANSLATE ALL TEXT BLOCKS, DO NOT SKIP ANY.
DO NOT ADD ANY EXPLANATIONS, NOTES, OR CODE BLOCKS.
RETURN ONLY THE RAW JSON OBJECT.

CONTEXT UNDERSTANDING:
• Technical Word document with mixed content types (paragraphs, tables, headers, footers)
• Each text block may be from paragraphs, tables, or other elements
• Text blocks may be related and form complete concepts
• Pay special attention to technical terms and formatting

LENGTH CONTROL:
{length_desc}

TRANSLATION RULES:
1. STRUCTURE:
   - Return ONLY the "toTranslate" object
   - Original text as keys
   - Translations replace "spaceholder" with text in {target_lang_name}
   - MUST translate ALL {to_translate_count} items
   - MAINTAIN the same text format as original

2. PRESERVE EXACTLY:
   - Product names and technical terms
   - Numbers and measurements
   - Special formatting and symbols

3. FORMATTING:
   - Add appropriate spaces according to target language conventions
   - Ensure proper JSON escaping for special characters
   - Follow target language punctuation rules
   - Keep the same text structure as original

4. NEVER:
   - Skip any text block
   - Leave any text untranslated (except technical terms)
   - Add any text outside the JSON object
   - Use markdown formatting
   - Add comments or explanations
   - Modify technical terms or product names
   - Change numbers or measurements
   - Use English or other languages instead of {target_lang_name}
   - Mix languages in translations
   - Change text format or structure

Please translate the following JSON:
{content_json}
"""

    client = AsyncOpenAI(
        api_key=api_key,
        base_url="https://api.deepseek.com",
    )

    messages = [{"role": "system", "content": system_message}]

    try:
        response = await client.chat.completions.create(
            model="deepseek-chat",
            messages=messages,
            temperature=0.1,
            response_format={"type": "json_object"},
        )
        translated_text = response.choices[0].message.content

        try:
            translated_json = json.loads(translated_text)
            if (
                not isinstance(translated_json, dict)
                or "toTranslate" not in translated_json
            ):
                logger.error("Invalid translation format returned")
                return None

            original_blocks = json_data.get("toTranslate", {})
            translated_blocks = translated_json.get("toTranslate", {})
            if len(original_blocks) != len(translated_blocks):
                logger.error(
                    f"Not all blocks were translated: {len(translated_blocks)}/{len(original_blocks)}"
                )
                return None

            return translated_text
        except json.JSONDecodeError as e:
            logger.error(f"Invalid JSON in translation result: {str(e)}")
            return None

    except Exception as e:
        logger.error(f"Error during translation: {str(e)}")
        return None
