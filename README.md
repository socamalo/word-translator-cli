# Word Translator

Translate Word documents using AI (DeepSeek). Extracts text from paragraphs, tables, headers, and footers, translates via DeepSeek API, and saves a new file with preserved formatting.

**Length control** — Control translation length: keep it similar, make it shorter (~50% or ~75%), or expand with richer details. Ideal for fitting layouts, summaries, or detailed explanations.

## Installation

Requires [uv](https://docs.astral.sh/uv/guides/installation/).

**From local directory:**

```bash
uv tool install .
```

**From path:**

```bash
uv tool install /path/to/word-translator-cli
```

**From Git (after publishing):**

```bash
uv tool install git+https://github.com/your-org/word-translator-cli
```

**With .doc support on Windows** (requires Microsoft Word and pywin32):

```bash
uv tool install ".[doc]"
```

## Usage

### Basic

```bash
# Translate to English (default)
word-translator input.docx

# Translate to Chinese
word-translator input.docx --target zh

# Translate to Japanese with custom output
word-translator input.docx --target ja --output output_ja.docx
```

### Options

| Option | Short | Default | Description |
|--------|-------|---------|-------------|
| `--target` | `-t` | `en` | Target language code |
| `--source` | `-s` | `auto` | Source language (auto for detection) |
| `--length` | `-l` | `same` | **Length control** — see [Length Modes](#length-modes) below |
| `--output` | `-o` | (auto) | Output file path |
| `--api-key` | | (env) | DeepSeek API key |
| `--verbose` | `-v` | | Verbose logging |

### API Key

Set the DeepSeek API key via environment variable:

```bash
export DEEPSEEK_API_KEY=sk-your-api-key
word-translator input.docx --target en
```

Or pass it as an option:

```bash
word-translator input.docx --target en --api-key sk-your-api-key
```

### Supported Languages

- `zh` - Chinese (Simplified)
- `en` - English
- `ru` - Russian
- `ja` - Japanese
- `ko` - Korean
- `es` - Spanish
- `fr` - French
- `de` - German
- `it` - Italian
- `pt` - Portuguese

## Length Modes

| Mode | Effect | Typical use |
|------|--------|-------------|
| `same` | Keep length similar to original (default) | General translation, preserve layout |
| `shorter` | ~50% shorter | Dense documents, bullet-heavy content |
| `extreme_short` | ~75% shorter | Titles, labels, ultra-compact text |
| `longer` | Expand with richer details | Explanatory content, teaching materials |

```bash
# Condense for tight layouts
word-translator report.docx -t zh -l shorter

# Ultra-compact for titles
word-translator titles.docx -t ja -l extreme_short

# Expand for clarity
word-translator tutorial.docx -t en -l longer
```

## .doc Format Support

`.docx` is supported on all platforms. `.doc` conversion is supported on **Windows only** when:

1. Microsoft Word is installed
2. The optional `doc` extra is installed: `uv tool install ".[doc]"`

On macOS or Linux, use `.docx` files. Convert `.doc` to `.docx` using Word or another tool first.

## Examples

```bash
# Basic translation
word-translator input.docx -t zh

# Length control: condense for slides
word-translator report.docx -t zh -l shorter

# Auto-detect source, output to specific path
word-translator document.docx -t de -o document_de.docx

# Verbose output
word-translator input.docx -t en -v
```

## License

MIT
