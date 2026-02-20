"""Smart detection engine for Slide Doctor.

Detects alignment issues, text overflow, bounding box overlaps,
and section inconsistencies by analyzing shape positions and text metrics.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import List, Dict, Tuple, Optional
from collections import defaultdict
import statistics

from pptx import Presentation
from pptx.util import Emu, Pt, Inches
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn


# --- Data classes ---

@dataclass
class ShapeInfo:
    """Extracted shape metadata for analysis."""
    slide_idx: int
    shape_name: str
    shape_type: int
    left: int
    top: int
    width: int
    height: int
    right: int = 0
    bottom: int = 0
    text: str = ""
    font_size_pt: float = 0.0
    line_count: int = 1
    line_spacing: float = 1.0
    has_text: bool = False

    def __post_init__(self):
        self.right = self.left + self.width
        self.bottom = self.top + self.height


@dataclass
class Issue:
    """A detected formatting issue."""
    slide_idx: int
    severity: str  # "error", "warning", "info"
    category: str  # "alignment", "overlap", "overflow", "font", "spacing"
    message: str
    shapes: List[str] = field(default_factory=list)
    fix_data: Optional[Dict] = None  # Data needed to auto-fix

    def __str__(self):
        prefix = {"error": "❌", "warning": "⚠️", "info": "ℹ️"}.get(self.severity, "•")
        return f"{prefix} Slide {self.slide_idx + 1} [{self.category}]: {self.message}"


class Detector:
    """Analyzes a PowerPoint deck and detects formatting issues."""

    # Tolerance for considering shapes "meant to be aligned" (in EMUs)
    # 1 inch = 914400 EMUs; 3px ≈ 27432 EMUs at 96dpi
    ALIGNMENT_TOLERANCE = 30000  # ~3px
    OVERLAP_MIN = 10000  # minimum overlap to flag (ignore sub-pixel)
    SPACING_TOLERANCE = 15000  # ~1.5px tolerance for row/col spacing

    def __init__(self, deck_path: str):
        self.deck_path = deck_path
        self.presentation = Presentation(deck_path)
        self.issues: List[Issue] = []
        self._shapes_by_slide: Dict[int, List[ShapeInfo]] = defaultdict(list)
        self._extract_shapes()

    def _get_effective_font_size(self, shape) -> float:
        """Get the effective font size for a shape's text, in points."""
        if not shape.has_text_frame:
            return 0.0
        sizes = []
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                if run.font.size is not None:
                    sizes.append(run.font.size.pt)
        if sizes:
            return statistics.median(sizes)
        # Default PowerPoint font size when not specified
        return 18.0

    def _count_visual_lines(self, shape) -> int:
        """Estimate number of visual lines accounting for text wrapping."""
        if not shape.has_text_frame:
            return 0
        total_lines = 0
        font_size_pt = self._get_effective_font_size(shape)
        if font_size_pt == 0:
            return 0
        # Approximate character width: font_size * 0.6 for proportional fonts
        char_width_emu = int(Pt(font_size_pt) * 0.55)
        if char_width_emu == 0:
            return 1
        box_width = shape.width
        # Account for internal margins (default ~0.1 inch each side)
        usable_width = box_width - int(Inches(0.2))
        if usable_width <= 0:
            usable_width = box_width
        chars_per_line = max(1, usable_width // char_width_emu)

        for para in shape.text_frame.paragraphs:
            text = para.text
            if not text.strip():
                total_lines += 1  # empty paragraph = 1 line
                continue
            # Account for wrapping
            lines = max(1, -(-len(text) // chars_per_line))  # ceiling division
            total_lines += lines
        return max(1, total_lines)

    def _get_line_spacing_factor(self, shape) -> float:
        """Get line spacing multiplier from paragraph properties."""
        if not shape.has_text_frame:
            return 1.0
        for para in shape.text_frame.paragraphs:
            pPr = para._pPr
            if pPr is not None:
                lnSpc = pPr.find(qn('a:lnSpc'))
                if lnSpc is not None:
                    spcPct = lnSpc.find(qn('a:spcPct'))
                    if spcPct is not None:
                        val = spcPct.get('val')
                        if val:
                            return int(val) / 100000.0
        return 1.15  # PowerPoint default

    def _extract_shapes(self) -> None:
        """Extract all shape metadata from the presentation."""
        for slide_idx, slide in enumerate(self.presentation.slides):
            for shape in slide.shapes:
                info = ShapeInfo(
                    slide_idx=slide_idx,
                    shape_name=shape.name,
                    shape_type=shape.shape_type,
                    left=shape.left,
                    top=shape.top,
                    width=shape.width,
                    height=shape.height,
                )
                if shape.has_text_frame:
                    info.has_text = True
                    info.text = shape.text_frame.text
                    info.font_size_pt = self._get_effective_font_size(shape)
                    info.line_count = self._count_visual_lines(shape)
                    info.line_spacing = self._get_line_spacing_factor(shape)

                self._shapes_by_slide[slide_idx].append(info)

    def detect_all(self) -> List[Issue]:
        """Run all detection passes."""
        self.issues = []
        for slide_idx in range(len(self.presentation.slides)):
            shapes = self._shapes_by_slide[slide_idx]
            if not shapes:
                continue
            self._detect_column_misalignment(slide_idx, shapes)
            self._detect_row_misalignment(slide_idx, shapes)
            self._detect_text_overflow(slide_idx, shapes)
            self._detect_overlaps(slide_idx, shapes)
            self._detect_spacing_inconsistency(slide_idx, shapes)
        return self.issues

    def _detect_column_misalignment(self, slide_idx: int, shapes: List[ShapeInfo]) -> None:
        """Detect shapes that are almost but not quite vertically aligned.

        Groups shapes by left-edge proximity, then flags outliers within each group.
        """
        if len(shapes) < 3:
            return

        # Cluster left edges
        left_edges = sorted([(s.left, s) for s in shapes], key=lambda x: x[0])
        clusters: List[List[ShapeInfo]] = []
        current_cluster: List[ShapeInfo] = [left_edges[0][1]]

        for i in range(1, len(left_edges)):
            if left_edges[i][0] - left_edges[i - 1][0] <= self.ALIGNMENT_TOLERANCE:
                current_cluster.append(left_edges[i][1])
            else:
                if len(current_cluster) >= 3:
                    clusters.append(current_cluster)
                current_cluster = [left_edges[i][1]]
        if len(current_cluster) >= 3:
            clusters.append(current_cluster)

        # Check each cluster for misalignment
        for cluster in clusters:
            lefts = [s.left for s in cluster]
            median_left = int(statistics.median(lefts))
            for s in cluster:
                drift = abs(s.left - median_left)
                if 0 < drift <= self.ALIGNMENT_TOLERANCE:
                    self.issues.append(Issue(
                        slide_idx=slide_idx,
                        severity="warning",
                        category="alignment",
                        message=f'"{s.shape_name}" left edge off by {drift} EMUs '
                                f'(~{drift/914400*96:.1f}px) from column median',
                        shapes=[s.shape_name],
                        fix_data={"shape_name": s.shape_name, "attr": "left",
                                  "current": s.left, "target": median_left}
                    ))

    def _detect_row_misalignment(self, slide_idx: int, shapes: List[ShapeInfo]) -> None:
        """Detect shapes that should be on the same row but have slightly different tops."""
        if len(shapes) < 3:
            return

        top_edges = sorted([(s.top, s) for s in shapes], key=lambda x: x[0])
        clusters: List[List[ShapeInfo]] = []
        current_cluster: List[ShapeInfo] = [top_edges[0][1]]

        for i in range(1, len(top_edges)):
            if top_edges[i][0] - top_edges[i - 1][0] <= self.ALIGNMENT_TOLERANCE:
                current_cluster.append(top_edges[i][1])
            else:
                if len(current_cluster) >= 2:
                    clusters.append(current_cluster)
                current_cluster = [top_edges[i][1]]
        if len(current_cluster) >= 2:
            clusters.append(current_cluster)

        for cluster in clusters:
            tops = [s.top for s in cluster]
            median_top = int(statistics.median(tops))
            for s in cluster:
                drift = abs(s.top - median_top)
                if 0 < drift <= self.ALIGNMENT_TOLERANCE:
                    self.issues.append(Issue(
                        slide_idx=slide_idx,
                        severity="warning",
                        category="alignment",
                        message=f'"{s.shape_name}" top edge off by {drift} EMUs '
                                f'from row median',
                        shapes=[s.shape_name],
                        fix_data={"shape_name": s.shape_name, "attr": "top",
                                  "current": s.top, "target": median_top}
                    ))

    def _detect_text_overflow(self, slide_idx: int, shapes: List[ShapeInfo]) -> None:
        """Detect text that likely overflows its containing shape."""
        for s in shapes:
            if not s.has_text or not s.text.strip():
                continue
            if s.font_size_pt <= 0:
                continue

            # Calculate estimated text height
            line_height_emu = int(Pt(s.font_size_pt) * s.line_spacing)
            estimated_text_height = s.line_count * line_height_emu

            # Add padding for paragraph spacing
            estimated_text_height += int(Inches(0.05))  # small buffer

            overflow = estimated_text_height - s.height
            if overflow > int(Inches(0.1)):  # more than 0.1" overflow
                overflow_inches = overflow / 914400
                self.issues.append(Issue(
                    slide_idx=slide_idx,
                    severity="error",
                    category="overflow",
                    message=f'Text in "{s.shape_name}" overflows by ~{overflow_inches:.2f}" '
                            f'({s.line_count} lines at {s.font_size_pt}pt, '
                            f'box height {s.height/914400:.2f}")',
                    shapes=[s.shape_name],
                    fix_data={"shape_name": s.shape_name,
                              "current_height": s.height,
                              "needed_height": estimated_text_height}
                ))

            # Check text width overflow (single-line text wider than box)
            if s.line_count == 1 and s.text.strip():
                char_width_emu = int(Pt(s.font_size_pt) * 0.55)
                text_width = len(s.text.strip()) * char_width_emu
                usable_width = s.width - int(Inches(0.2))
                width_overflow = text_width - usable_width
                if width_overflow > int(Inches(0.2)):
                    self.issues.append(Issue(
                        slide_idx=slide_idx,
                        severity="warning",
                        category="overflow",
                        message=f'Text "{s.text.strip()[:30]}..." in "{s.shape_name}" '
                                f'may overflow horizontally',
                        shapes=[s.shape_name]
                    ))

    def _detect_overlaps(self, slide_idx: int, shapes: List[ShapeInfo]) -> None:
        """Detect shapes whose bounding boxes overlap."""
        # Filter out background/decorative shapes:
        # - Shapes covering >80% of slide area are backgrounds
        # - Shapes with no text and generic names (Rectangle, Line, etc.) are decorative
        slide_area = 24384000 * 13716000  # standard 16:9
        check_shapes = []
        for s in shapes:
            shape_area = s.width * s.height
            # Skip full-slide backgrounds
            if shape_area > slide_area * 0.6:
                continue
            # Skip decorative shapes (no text, generic names)
            if not s.has_text and s.shape_type not in (
                MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.TABLE
            ):
                continue
            # Skip tiny shapes (dots, lines, icons)
            if s.width < 50000 and s.height < 50000:
                continue
            check_shapes.append(s)

        for i in range(len(check_shapes)):
            for j in range(i + 1, len(check_shapes)):
                a = check_shapes[i]
                b = check_shapes[j]

                # Calculate overlap
                overlap_left = max(a.left, b.left)
                overlap_top = max(a.top, b.top)
                overlap_right = min(a.right, b.right)
                overlap_bottom = min(a.bottom, b.bottom)

                if overlap_left < overlap_right and overlap_top < overlap_bottom:
                    overlap_w = overlap_right - overlap_left
                    overlap_h = overlap_bottom - overlap_top

                    if overlap_w > self.OVERLAP_MIN and overlap_h > self.OVERLAP_MIN:
                        # Calculate overlap area as percentage of smaller shape
                        overlap_area = overlap_w * overlap_h
                        smaller_area = min(a.width * a.height, b.width * b.height)
                        if smaller_area > 0:
                            pct = (overlap_area / smaller_area) * 100
                        else:
                            pct = 0

                        # Skip if one shape is likely a container for the other
                        # (non-text shape fully containing a smaller shape)
                        if pct > 90 and not a.has_text and b.has_text:
                            continue
                        if pct > 90 and not b.has_text and a.has_text:
                            continue
                        # Skip if both are images (layered graphics)
                        if (a.shape_type == MSO_SHAPE_TYPE.PICTURE and
                                b.shape_type == MSO_SHAPE_TYPE.PICTURE):
                            continue

                        if pct > 5:  # more than 5% overlap
                            severity = "error" if pct > 25 else "warning"
                            self.issues.append(Issue(
                                slide_idx=slide_idx,
                                severity=severity,
                                category="overlap",
                                message=f'"{a.shape_name}" overlaps "{b.shape_name}" '
                                        f'by {pct:.0f}% of smaller shape',
                                shapes=[a.shape_name, b.shape_name]
                            ))

    def _detect_spacing_inconsistency(self, slide_idx: int, shapes: List[ShapeInfo]) -> None:
        """Detect inconsistent vertical spacing between repeating rows.

        Looks for groups of shapes that form a repeating pattern (like portfolio rows)
        and flags inconsistent gaps.
        """
        if len(shapes) < 6:
            return

        # Get unique Y positions (cluster tops)
        tops = sorted(set(s.top for s in shapes))
        if len(tops) < 4:
            return

        # Cluster Y positions
        y_clusters: List[int] = []
        current_y = tops[0]
        cluster_values = [tops[0]]

        for i in range(1, len(tops)):
            if tops[i] - tops[i - 1] <= self.ALIGNMENT_TOLERANCE * 2:
                cluster_values.append(tops[i])
            else:
                y_clusters.append(int(statistics.median(cluster_values)))
                cluster_values = [tops[i]]
        y_clusters.append(int(statistics.median(cluster_values)))

        if len(y_clusters) < 4:
            return

        # Calculate gaps between consecutive clusters
        gaps = [y_clusters[i + 1] - y_clusters[i] for i in range(len(y_clusters) - 1)]

        # Find the most common gap (mode-ish)
        # Group similar gaps
        gap_groups: Dict[int, List[int]] = defaultdict(list)
        for g in gaps:
            # Round to nearest 50000 EMUs for grouping
            key = round(g / 50000) * 50000
            gap_groups[key].append(g)

        if not gap_groups:
            return

        # Find the largest group (most repeated spacing)
        main_gap_key = max(gap_groups, key=lambda k: len(gap_groups[k]))
        main_gaps = gap_groups[main_gap_key]
        if len(main_gaps) < 3:
            return

        expected_gap = int(statistics.median(main_gaps))

        for idx, gap in enumerate(gaps):
            if abs(gap - expected_gap) < expected_gap * 0.5:  # within 50% of expected
                diff = abs(gap - expected_gap)
                if diff > self.SPACING_TOLERANCE:
                    self.issues.append(Issue(
                        slide_idx=slide_idx,
                        severity="info",
                        category="spacing",
                        message=f'Row gap {idx + 1}→{idx + 2} is {gap} EMUs, '
                                f'expected ~{expected_gap} (off by {diff})',
                        shapes=[]
                    ))

    def summary(self) -> str:
        """Generate a human-readable summary of all issues."""
        if not self.issues:
            return "✅ No issues detected."

        by_category = defaultdict(list)
        for issue in self.issues:
            by_category[issue.category].append(issue)

        lines = [f"Found {len(self.issues)} issues:\n"]
        for cat in ["overlap", "overflow", "alignment", "spacing", "font"]:
            issues = by_category.get(cat, [])
            if issues:
                errors = sum(1 for i in issues if i.severity == "error")
                warnings = sum(1 for i in issues if i.severity == "warning")
                infos = sum(1 for i in issues if i.severity == "info")
                lines.append(f"\n  {cat.upper()} ({len(issues)} issues: "
                             f"{errors} errors, {warnings} warnings, {infos} info)")
                # Show first 5 per category
                for issue in issues[:5]:
                    lines.append(f"    {issue}")
                if len(issues) > 5:
                    lines.append(f"    ... and {len(issues) - 5} more")

        return "\n".join(lines)

    def get_fixable_issues(self) -> List[Issue]:
        """Return only issues that have auto-fix data."""
        return [i for i in self.issues if i.fix_data is not None]
