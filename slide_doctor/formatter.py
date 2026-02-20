"""Formatter utilities for the Slide Doctor toolkit."""
from __future__ import annotations

from typing import List

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Inches, Pt


class Formatter:
    """Detects and fixes common formatting issues in PowerPoint decks."""

    TARGET_FONT = "Verdana"
    GRID_EMU = Inches(0.05)
    FONT_ALIASES = {"helvetica", "arial", "calibri", "sans serif"}

    def __init__(self, deck_path: str):
        self.deck_path = deck_path
        self.presentation = Presentation(deck_path)
        self.changes: List[str] = []

    @staticmethod
    def _snap_to_grid(value: int) -> int:
        grid = int(Formatter.GRID_EMU)
        if grid == 0:
            return value
        return int(round(value / grid) * grid)

    def _log(self, slide_idx: int, message: str) -> None:
        entry = f"Slide {slide_idx + 1}: {message}"
        self.changes.append(entry)

    def fix_fonts(self) -> None:
        for slide_idx, slide in enumerate(self.presentation.slides):
            for shape in slide.shapes:
                if not shape.has_text_frame:
                    continue
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        font_name = (run.font.name or "").strip()
                        if not font_name:
                            continue
                        normalized = font_name.lower()
                        if any(alias in normalized for alias in self.FONT_ALIASES) and "verdana" not in normalized:
                            run.font.name = self.TARGET_FONT
                            self._log(slide_idx, f"Font fixed ({font_name} → {self.TARGET_FONT})")

    def fix_alignment(self) -> None:
        for slide_idx, slide in enumerate(self.presentation.slides):
            for shape in slide.shapes:
                if shape.shape_type in (MSO_SHAPE_TYPE.GROUP, MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.PICTURE):
                    target_left = self._snap_to_grid(shape.left)
                    target_top = self._snap_to_grid(shape.top)
                    if target_left != shape.left or target_top != shape.top:
                        shape.left = target_left
                        shape.top = target_top
                        self._log(slide_idx, f"Alignment snapped to grid ({target_left}, {target_top})")

    def normalize_text_sizes(self) -> None:
        for slide_idx, slide in enumerate(self.presentation.slides):
            for shape in slide.shapes:
                if not shape.has_text_frame:
                    continue
                font_sizes: List[float] = []
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        size = run.font.size
                        if size is not None:
                            font_sizes.append(size.pt)
                if not font_sizes:
                    continue
                target_size = sum(font_sizes) / len(font_sizes)
                changed = False
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.font.size is None or run.font.size.pt == target_size:
                            continue
                        run.font.size = Pt(target_size)
                        changed = True
                if changed:
                    self._log(slide_idx, f"Normalized text size to {round(target_size, 1)} pt")

    def fix_image_aspect_ratios(self) -> None:
        for slide_idx, slide in enumerate(self.presentation.slides):
            for shape in slide.shapes:
                if shape.shape_type != MSO_SHAPE_TYPE.PICTURE:
                    continue
                image = getattr(shape, "image", None)
                if not image or not hasattr(image, "size"):
                    continue
                orig_w, orig_h = image.size
                if orig_w == 0 or orig_h == 0:
                    continue
                ratio = orig_w / orig_h
                desired_height = int(shape.width / ratio)
                tolerance = int(Inches(0.01))
                if abs(desired_height - shape.height) > tolerance:
                    shape.height = desired_height
                    self._log(slide_idx, f"Enforced image ratio {ratio:.2f} → height {desired_height}")

    def fix(self) -> None:
        self.fix_fonts()
        self.fix_alignment()
        self.normalize_text_sizes()
        self.fix_image_aspect_ratios()

    def audit(self) -> List[str]:
        self.changes = []
        self.fix()
        return self.changes

    def save(self, output_path: str) -> None:
        self.presentation.save(output_path)

    def summary(self) -> str:
        if not self.changes:
            return "No formatting issues detected."
        return "\n".join(self.changes)
