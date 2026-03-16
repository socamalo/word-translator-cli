# Word Translator CLI — Reference

## Project Scope

### What It Does

- Extracts text from Word documents (paragraphs, tables, headers, footers)
- Sends text to DeepSeek API for translation
- Writes translated text back into a new document, preserving formatting
- Supports length control (same, shorter, extreme_short, longer)

### What It Does Not Do

- Does not translate PDF, Excel, or PowerPoint
- Does not edit documents in-place (always creates a new file)
- Does not support custom glossaries or terminology

## Exit Codes

| Code | Meaning |
|------|---------|
| 0 | Success |
| 1 | Error (missing API key, file not found, invalid input, translation failure) |

## Output Naming

If `--output` is omitted, output is derived from input:

- `report.docx` → `report_en.docx` (target=en)

## Path Handling

- Use quoted paths for filenames with spaces or special characters (e.g. `&`)
- Example: `word-translator "report & summary.docx"`
- Relative and absolute paths both supported
