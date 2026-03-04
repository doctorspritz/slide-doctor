"""Targeted fixer for specific layouts (icons, profile pictures, icon+text combos)."""
from __future__ import annotations

import statistics
from typing import Iterable

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Inches

PROFILE_PIC_RATIO_TOLERANCE = 0.3
PROFILE_PIC_MIN_SIZE = Inches(0.8)
PROFILE_PIC_MAX_SIZE = Inches(2.4)
ICON_GAP_MAX = Inches(0.6)
ICON_GAP_TARGET = Inches(0.22)


def is_profile_picture(shape) -> bool:
    if shape.shape_type != MSO_SHAPE_TYPE.PICTURE:
        return False
    if not (PROFILE_PIC_MIN_SIZE <= shape.width <= PROFILE_PIC_MAX_SIZE):
        return False
    if not (PROFILE_PIC_MIN_SIZE <= shape.height <= PROFILE_PIC_MAX_SIZE):
        return False
    aspect = shape.width / shape.height if shape.height else 1
    return abs(aspect - 1) <= PROFILE_PIC_RATIO_TOLERANCE


def icon_text_candidates(shapes: Iterable) -> Iterable[tuple]:
    icons = [s for s in shapes if is_profile_picture(s)]
    texts = [s for s in shapes if getattr(s, "has_text_frame", False) and s.text.strip()]
    for icon in icons:
        for text in texts:
            # text should sit to the right of the icon
            if text.left <= icon.left:
                continue
            gap = text.left - (icon.left + icon.width)
            if 0 < gap <= ICON_GAP_MAX:
                yield icon, text, gap


def align_profiles(slide, fixes):
    icons = [shape for shape in slide.shapes if is_profile_picture(shape)]
    if len(icons) < 2:
        return
    target_left = int(statistics.median([icon.left for icon in icons]))
    for icon in icons:
        if abs(icon.left - target_left) > 2000:
            icon.left = target_left
            fixes.append(f"Aligned profile icon '{icon.name}' to {target_left}")
        size = min(icon.width, icon.height)
        if abs(icon.width - size) > 2000 or abs(icon.height - size) > 2000:
            icon.width = icon.height = size
            fixes.append(f"Squared '{icon.name}' to {size}")


def align_icon_text(slide, fixes):
    for icon, text, gap in icon_text_candidates(slide.shapes):
        desired_left = int(icon.left + icon.width + ICON_GAP_TARGET)
        if abs(text.left - desired_left) > 2000:
            old_left = text.left
            text.left = desired_left
            fixes.append(
                f"Moved text '{text.name}' right to {desired_left} (was {old_left})"
            )
        if text.text_frame.text.count('\n') == 0:
            center_top = icon.top + (icon.height - text.height) // 2
            if abs(text.top - center_top) > 2000:
                text.top = center_top
                fixes.append(f"Vertically centered '{text.name}' alongside {icon.name}")
        else:
            if abs(text.top - icon.top) > 2000:
                text.top = icon.top
                fixes.append(f"Aligned multi-line '{text.name}' to icon top" )


def run_targeted_fix(deck_path: str, output_path: str) -> list:
    prs = Presentation(deck_path)
    fixes = []
    # Score target slides by index (team slide 3, portfolio 14) as heuristics
    for slide_idx in (2, 13):
        slide = prs.slides[slide_idx]
        align_profiles(slide, fixes)
        align_icon_text(slide, fixes)
    prs.save(output_path)
    return fixes


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Targeted fixes for icon layouts.")
    parser.add_argument("deck", help="Source PPTX")
    parser.add_argument("output", help="Destination PPTX")
    args = parser.parse_args()
    summary = run_targeted_fix(args.deck, args.output)
    if summary:
        print("Applied targeted fixes:")
        for line in summary:
            print(f"- {line}")
    else:
        print("No targeted fixes applied.")
