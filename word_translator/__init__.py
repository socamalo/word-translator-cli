"""Word Translator - Translate Word documents using AI (DeepSeek)."""

from importlib.metadata import version

try:
    __version__ = version("word-translator")
except Exception:
    __version__ = "0.1.0"
