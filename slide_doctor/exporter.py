"""Export helpers for Slide Doctor."""
from __future__ import annotations

import difflib
import shutil
import subprocess
from pathlib import Path
from typing import List

from pptx import Presentation


class DeckExporter:
    """Handles clean export of decks and diff reporting."""

    def __init__(self, deck_path: str):
        self.deck_path = Path(deck_path)
        self.before_text = self._collect_text(self.deck_path)

    def _collect_text(self, deck_path: Path) -> str:
        presentation = Presentation(deck_path)
        chunks: List[str] = []
        for idx, slide in enumerate(presentation.slides):
            title = slide.shapes.title.text if slide.shapes.title else ""
            chunks.append(f"Slide {idx + 1} title: {title}")
            for shape in slide.shapes:
                if not shape.has_text_frame:
                    continue
                text = shape.text_frame.text.strip()
                if text:
                    chunks.append(text)
        return "\n".join(chunks)

    def export_pdf(self, output_pdf: str) -> bool:
        if not shutil.which("libreoffice"):
            raise RuntimeError("LibreOffice is required to export PDFs but was not found in PATH.")
        output_dir = Path(output_pdf).parent.resolve()
        output_dir.mkdir(parents=True, exist_ok=True)
        command = [
            "libreoffice",
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(output_dir),
            str(self.deck_path),
        ]
        subprocess.run(command, check=True)
        generated_pdf = output_dir / f"{self.deck_path.stem}.pdf"
        if generated_pdf == Path(output_pdf):
            return True
        generated_pdf.replace(output_pdf)
        return True

    def compress_pdf(self, pdf_path: str, compressed_path: str) -> bool:
        if not shutil.which("gs"):
            raise RuntimeError("Ghostscript (gs) is required for PDF compression but was not found.")
        command = [
            "gs",
            "-sDEVICE=pdfwrite",
            "-dCompatibilityLevel=1.4",
            "-dPDFSETTINGS=/ebook",
            "-dNOPAUSE",
            "-dBATCH",
            "-sOutputFile=" + str(Path(compressed_path).resolve()),
            str(Path(pdf_path).resolve()),
        ]
        subprocess.run(command, check=True)
        return True

    def diff_report(self, after_path: str, report_path: str) -> None:
        after_text = self._collect_text(Path(after_path))
        diff = difflib.unified_diff(
            self.before_text.splitlines(),
            after_text.splitlines(),
            fromfile="before",
            tofile="after",
            lineterm="",
        )
        content = "\n".join(diff)
        report_file = Path(report_path)
        report_file.parent.mkdir(parents=True, exist_ok=True)
        if not content.strip():
            content = "No textual differences detected."
        report_file.write_text(content, encoding="utf-8")

    def summary(self) -> str:
        return "Clean export completed."
