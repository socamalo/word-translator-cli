---
name: word-translator-cli
description: >-
  Translates Word documents (.docx) using the word-translator CLI and DeepSeek AI.
  Extracts text from paragraphs, tables, headers, and footers; preserves formatting.
  Use when translating Word documents, .docx files, or when the user mentions
  word translation, docx translation, or document translation.
---

# Word Translator CLI

Use the `word-translator` CLI to translate Word documents via DeepSeek AI. Preserves document structure and formatting.

## Scope

- **Input**: `.docx` files (`.doc` on Windows)
- **Output**: New file with `_<lang>.docx` suffix (e.g. `input_en.docx`) or custom path
- **Content**: Paragraphs, tables, headers, footers — formatting preserved

## Usage

```bash
# Translate to English (default)
word-translator input.docx

# Translate to Chinese
word-translator input.docx --target zh

# Custom output path
word-translator input.docx -t ja -o output_ja.docx

# Verbose logging
word-translator input.docx -t en --verbose
```

## Options

| Option | Short | Default | Description |
|--------|-------|---------|-------------|
| `--target` | `-t` | `en` | Target language |
| `--source` | `-s` | `auto` | Source language (auto-detect) |
| `--length` | `-l` | `same` | Length mode |
| `--output` | `-o` | (auto) | Output path |
| `--api-key` | | (env) | DeepSeek API key |
| `--verbose` | `-v` | | Verbose logging |

## Supported Languages

`zh`, `en`, `ru`, `ja`, `ko`, `es`, `fr`, `de`, `it`, `pt`

## Length Modes

| Mode | Effect |
|------|--------|
| `same` | Keep length similar (default) |
| `shorter` | ~50% shorter |
| `extreme_short` | ~75% shorter |
| `longer` | Expand with details |

```bash
# Condense for slides
word-translator report.docx -t zh -l shorter

# Ultra-compact titles
word-translator titles.docx -t ja -l extreme_short

# Expand for clarity
word-translator tutorial.docx -t en -l longer
```

## Environment

```bash
export DEEPSEEK_API_KEY=sk-your-api-key
```

Or pass inline: `word-translator input.docx --api-key sk-xxx`

## When to Use

- User provides a `.docx` path and asks for translation
- User mentions "translate this Word document", "docx translation", "word translation"
- Batch translation of meeting notes, reports, or presentations in Word format
