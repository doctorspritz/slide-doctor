"""Formatter utilities for the Slide Doctor toolkit."""
from __future__ import annotations

from typing import List, Optional

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt


class Formatter:
    """Detects and fixes common formatting issues in PowerPoint decks.

    Designed specifically to handle the pattern where PowerPoint replaces
    theme font references (+mj-lt/+mn-lt) with explicit font names when
    users edit slides, causing font inconsistencies.
    """

    # These are the fonts that should map back to theme references
    MAJOR_FONT_ALIASES = {"verdana"}  # Theme major = Verdana in H&T deck
    MINOR_FONT_ALIASES = {"helvetica", "helvetica neue"}  # Theme minor = Helvetica
    # Fonts that indicate corruption (should be theme refs, not explicit)
    FONT_RESET_TO_THEME = {"helvetica", "helvetica neue", "arial", "calibri", "sans serif", "verdana"}
    GRID_EMU = Inches(0.05)

    def __init__(self, deck_path: str):
        self.deck_path = deck_path
        self.presentation = Presentation(deck_path)
        self.changes: List[str] = []
        self._theme_major: Optional[str] = None
        self._theme_minor: Optional[str] = None
        self._detect_theme_fonts()

    def _detect_theme_fonts(self) -> None:
        """Extract theme major/minor fonts from the deck's theme XML."""
        import zipfile
        import lxml.etree as ET

        with zipfile.ZipFile(self.deck_path) as z:
            for name in z.namelist():
                if 'theme' in name.lower() and name.endswith('.xml'):
                    tree = ET.parse(z.open(name))
                    major = tree.find('.//' + qn('a:majorFont'))
                    minor = tree.find('.//' + qn('a:minorFont'))
                    if major is not None:
                        latin = major.find(qn('a:latin'))
                        if latin is not None:
                            self._theme_major = latin.get('typeface')
                    if minor is not None:
                        latin = minor.find(qn('a:latin'))
                        if latin is not None:
                            self._theme_minor = latin.get('typeface')
                    break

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
        """Fix font substitutions by resetting explicit fonts back to theme refs.

        When users edit slides in PowerPoint, the app often replaces theme font
        references (+mj-lt, +mn-lt) with explicit font names like Helvetica or
        Arial. This causes inconsistencies when the deck is opened on systems
        with different font availability.

        This method detects explicit font names that should be theme references
        and resets them back to the proper theme reference.
        """
        for slide_idx, slide in enumerate(self.presentation.slides):
            for shape in slide.shapes:
                if not shape.has_text_frame:
                    continue
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        font_name = (run.font.name or "").strip()
                        if not font_name or font_name.startswith('+'):
                            continue  # Already a theme reference, skip

                        normalized = font_name.lower()

                        # Check if this font should be reset to theme major ref
                        if normalized in self.MAJOR_FONT_ALIASES:
                            self._reset_to_theme_font(run, '+mj-lt', '+mj-ea')
                            self._log(slide_idx,
                                      f"Font reset to theme major ({font_name} → +mj-lt/Verdana)")
                            continue

                        # Check if this font should be reset to theme minor ref
                        if normalized in self.MINOR_FONT_ALIASES:
                            self._reset_to_theme_font(run, '+mn-lt', '+mn-ea')
                            self._log(slide_idx,
                                      f"Font reset to theme minor ({font_name} → +mn-lt/Helvetica)")
                            continue

                        # Generic substitution fonts that shouldn't be explicit
                        if any(alias in normalized for alias in self.FONT_RESET_TO_THEME):
                            self._reset_to_theme_font(run, '+mj-lt', '+mj-ea')
                            self._log(slide_idx,
                                      f"Font reset to theme ({font_name} → +mj-lt)")

    def _reset_to_theme_font(self, run, latin_ref: str, ea_ref: str) -> None:
        """Reset a run's font to use theme references instead of explicit names."""
        rPr = run._r.find(qn('a:rPr'))
        if rPr is None:
            return

        # Remove explicit latin font and set theme reference
        latin = rPr.find(qn('a:latin'))
        if latin is not None:
            latin.set('typeface', latin_ref)
        else:
            from lxml import etree
            latin = etree.SubElement(rPr, qn('a:latin'))
            latin.set('typeface', latin_ref)

        # Also fix East Asian font ref if present
        ea = rPr.find(qn('a:ea'))
        if ea is not None:
            ea.set('typeface', ea_ref)

    def fix_alignment(self) -> None:
        """Snap shapes to grid to fix minor alignment drift."""
        for slide_idx, slide in enumerate(self.presentation.slides):
            for shape in slide.shapes:
                if shape.shape_type in (MSO_SHAPE_TYPE.GROUP, MSO_SHAPE_TYPE.AUTO_SHAPE,
                                        MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.PICTURE):
                    target_left = self._snap_to_grid(shape.left)
                    target_top = self._snap_to_grid(shape.top)
                    if target_left != shape.left or target_top != shape.top:
                        shape.left = target_left
                        shape.top = target_top
                        self._log(slide_idx,
                                  f"Alignment snapped ({shape.name})")

    def normalize_text_sizes(self) -> None:
        """Normalize inconsistent text sizes within a single text frame."""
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

                # Only normalize if sizes are very close (within 1pt) -
                # intentional size differences should be preserved
                target_size = max(set(font_sizes), key=font_sizes.count)  # mode
                changed = False
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.font.size is None:
                            continue
                        diff = abs(run.font.size.pt - target_size)
                        if 0 < diff <= 1.0:  # Only fix small drifts
                            run.font.size = Pt(target_size)
                            changed = True
                if changed:
                    self._log(slide_idx,
                              f"Normalized text size to {round(target_size, 1)}pt in '{shape.name}'")

    def fix_image_aspect_ratios(self) -> None:
        """Fix stretched/squished images by restoring original aspect ratios."""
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
                tolerance = int(Inches(0.02))
                if abs(desired_height - shape.height) > tolerance:
                    shape.height = desired_height
                    self._log(slide_idx,
                              f"Fixed image aspect ratio ({shape.name})")

    def fix(self) -> None:
        """Run all formatting fixes."""
        self.fix_fonts()
        self.fix_alignment()
        self.normalize_text_sizes()
        self.fix_image_aspect_ratios()

    def audit(self) -> List[str]:
        """Run all checks without saving. Returns list of issues found."""
        self.changes = []
        self.fix()
        return self.changes

    def save(self, output_path: str) -> None:
        """Save the fixed presentation."""
        self.presentation.save(output_path)

    def summary(self) -> str:
        if not self.changes:
            return "✅ No formatting issues detected."
        return f"Found {len(self.changes)} issues:\n" + "\n".join(self.changes)

    @property
    def theme_info(self) -> str:
        return (f"Theme major font: {self._theme_major or 'unknown'}\n"
                f"Theme minor font: {self._theme_minor or 'unknown'}")
