import os
import sys
import tempfile
import types
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

# Stub optional GUI/runtime dependencies when running unit tests headlessly
for mod_name in (
    "tkinter",
    "tkinter.filedialog",
    "tkinter.messagebox",
    "tkinter.scrolledtext",
    "tkinter.ttk",
    "docx",
    "mammoth",
    "pypandoc",
    "latex2mathml",
    "latex2mathml.converter",
):
    if mod_name not in sys.modules:
        sys.modules[mod_name] = types.ModuleType(mod_name)
if not hasattr(sys.modules["tkinter"], "filedialog"):
    sys.modules["tkinter"].filedialog = sys.modules["tkinter.filedialog"]
    sys.modules["tkinter"].messagebox = sys.modules["tkinter.messagebox"]
    sys.modules["tkinter"].scrolledtext = sys.modules["tkinter.scrolledtext"]
    sys.modules["tkinter"].ttk = sys.modules["tkinter.ttk"]
if not hasattr(sys.modules["docx"], "Document"):
    sys.modules["docx"].Document = MagicMock()
if not hasattr(sys.modules["pypandoc"], "get_pandoc_version"):
    sys.modules["pypandoc"].get_pandoc_version = MagicMock(return_value="3.1")
if not hasattr(sys.modules["pypandoc"], "convert_file"):
    sys.modules["pypandoc"].convert_file = MagicMock()

import word2md_enhanced


class TestRelativeImagePaths(unittest.TestCase):
    def test_pandoc_conversion_rewrites_absolute_image_paths_to_relative(self):
        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp) / "notes"
            out_dir.mkdir()
            docx_path = str(out_dir / "sample.docx")
            output_path = str(out_dir / "sample.md")
            abs_img = (out_dir / "sample_media" / "media" / "image1.png").resolve()
            fake_md = (
                f"Intro\n\n"
                f"![fig1]({abs_img})\n"
                f'<img src="{abs_img}" width="100" />\n'
                f"![remote](https://example.com/pic.png)\n"
            )

            converter = word2md_enhanced.EnhancedWordToMarkdownConverter()
            converter.pandoc_available = True
            with patch.object(word2md_enhanced.pypandoc, "convert_file", return_value=fake_md):
                md, _ = converter.convert_with_pandoc(
                    docx_path, output_path, relative_image_paths=True
                )

            self.assertIn("![fig1](sample_media/media/image1.png)", md)
            self.assertIn('src="sample_media/media/image1.png"', md)
            self.assertIn("![remote](https://example.com/pic.png)", md)
            self.assertNotIn(str(out_dir), md)

    def test_pandoc_conversion_preserves_absolute_paths_when_disabled(self):
        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp) / "notes"
            out_dir.mkdir()
            docx_path = str(out_dir / "sample.docx")
            output_path = str(out_dir / "sample.md")
            abs_img = (out_dir / "sample_media" / "media" / "image1.png").resolve()
            fake_md = f"![fig1]({abs_img})\n"

            converter = word2md_enhanced.EnhancedWordToMarkdownConverter()
            converter.pandoc_available = True
            with patch.object(word2md_enhanced.pypandoc, "convert_file", return_value=fake_md):
                md, _ = converter.convert_with_pandoc(
                    docx_path, output_path, relative_image_paths=False
                )

            self.assertIn(str(abs_img), md)

    def test_convert_forwards_relative_image_paths_option(self):
        with tempfile.TemporaryDirectory() as tmp:
            docx_path = Path(tmp) / "a.docx"
            docx_path.write_bytes(b"dummy")
            output_path = str(Path(tmp) / "a.md")

            converter = word2md_enhanced.EnhancedWordToMarkdownConverter()
            converter.pandoc_available = True
            with patch.object(converter, "convert_with_pandoc", return_value=("ok", [])) as mock_pandoc:
                converter.convert(str(docx_path), output_path, use_pandoc=True, relative_image_paths=True)
                mock_pandoc.assert_called_once_with(
                    str(docx_path), output_path, relative_image_paths=True
                )


if __name__ == "__main__":
    unittest.main()
