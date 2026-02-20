"""Updater logic for Slide Doctor."""
from __future__ import annotations

import csv
import re
from pathlib import Path
from typing import Dict, List, Optional

from pptx import Presentation
from pptx.chart.data import ChartData


class DeckUpdater:
    """Updates slide content based on CSV inputs."""

    def __init__(self, deck_path: str, metrics_path: Optional[str] = None, fund_path: Optional[str] = None):
        self.deck_path = deck_path
        self.presentation = Presentation(deck_path)
        self.company_metrics: Dict[str, Dict[str, str]] = {}
        self.fund_metrics: Dict[str, str] = {}
        self.changes: List[str] = []
        if metrics_path:
            self.load_company_metrics(metrics_path)
        if fund_path:
            self.load_fund_metrics(fund_path)

    @staticmethod
    def _normalize_key(key: str) -> str:
        return key.strip().lower().replace(" ", "_")

    def load_company_metrics(self, metrics_path: str) -> None:
        path = Path(metrics_path)
        with path.open(newline="", encoding="utf-8") as csvfile:
            reader = csv.DictReader(csvfile)
            for row in reader:
                company = row.get("company_name") or row.get("Company Name")
                if not company:
                    continue
                company_key = company.strip().lower()
                self.company_metrics[company_key] = {
                    self._normalize_key(k): v.strip()
                    for k, v in row.items()
                    if k and v and k.strip().lower() != "company_name"
                }

    def load_fund_metrics(self, fund_path: str) -> None:
        path = Path(fund_path)
        with path.open(newline="", encoding="utf-8") as csvfile:
            reader = csv.DictReader(csvfile)
            for row in reader:
                for key, value in row.items():
                    if not key or not value:
                        continue
                    self.fund_metrics[self._normalize_key(key)] = value.strip()

    @staticmethod
    def _metric_variants(key: str) -> List[str]:
        base = key.replace("_", " ")
        variants = {base, base.title(), base.upper(), key.replace("_", ""), key}
        return list({v.strip() for v in variants if v.strip()})

    def _replace_metrics_in_text(self, text: str, metrics: Dict[str, str]) -> (str, bool):
        if not metrics or not text:
            return text, False
        original = text
        for key, value in metrics.items():
            if not value:
                continue
            for variant in self._metric_variants(key):
                escaped_variant = re.escape(variant)
                placeholder = re.compile(fr"{{{{\s*{escaped_variant}\s*}}}}", re.I)
                if placeholder.search(text):
                    text = placeholder.sub(value, text)
                colon = re.compile(fr"({escaped_variant})\s*[:\-]\s*[^\n\r,]+", re.I)
                text = colon.sub(lambda match: f"{match.group(1)}: {value}", text)
        return text, text != original

    def _parse_series(self, raw: str) -> List[float]:
        if not raw:
            return []
        values: List[float] = []
        tokens = re.split(r"[|,;]", raw)
        for token in tokens:
            candidate = token.strip()
            if not candidate:
                continue
            sanitized = candidate.replace("$", "").replace(",", "")
            multiplier = 1.0
            if sanitized.lower().endswith("m"):
                multiplier = 1_000_000
                sanitized = sanitized[:-1]
            elif sanitized.lower().endswith("k"):
                multiplier = 1_000
                sanitized = sanitized[:-1]
            try:
                parsed = float(sanitized)
            except ValueError:
                continue
            values.append(parsed * multiplier)
        return values

    def _slide_text(self, slide) -> str:
        text_runs = []
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            text_runs.append(shape.text_frame.text)
        title_shape = getattr(slide.shapes.title, "text", "") if slide.shapes.title else ""
        return f"{title_shape}\n" + "\n".join(text_runs)

    def _match_company(self, company_key: str, slide_text: str) -> bool:
        return company_key in slide_text.lower()

    def _apply_company_metrics(self) -> None:
        for slide_idx, slide in enumerate(self.presentation.slides):
            text_snapshot = self._slide_text(slide).lower()
            if not self.company_metrics:
                break
            for company_key, metrics in self.company_metrics.items():
                if not self._match_company(company_key, text_snapshot):
                    continue
                updated = False
                for shape in slide.shapes:
                    if not shape.has_text_frame:
                        continue
                    for paragraph in shape.text_frame.paragraphs:
                        for run in paragraph.runs:
                            original = run.text
                            new_text, changed = self._replace_metrics_in_text(original, metrics)
                            if changed:
                                run.text = new_text
                                updated = True
                if updated:
                    self.changes.append(f"Updated metrics for {company_key.title()} on slide {slide_idx + 1}")
                arr_series = self._parse_series(metrics.get("arr_ramp_values", ""))
                if arr_series:
                    self._update_arr_chart(slide, company_key, arr_series)

    def _update_arr_chart(self, slide, company_key: str, arr_values: List[float]) -> None:
        for shape in slide.shapes:
            if not getattr(shape, "has_chart", False):
                continue
            chart_title = ""
            if shape.chart.has_title and shape.chart.chart_title.text_frame is not None:
                chart_title = shape.chart.chart_title.text_frame.text or ""
            title_lower = chart_title.lower()
            if company_key not in title_lower and "arr" not in title_lower:
                continue
            chart_data = ChartData()
            categories = [f"Year {i + 1}" for i in range(len(arr_values))]
            chart_data.categories = categories
            chart_data.add_series("ARR", arr_values)
            shape.chart.replace_data(chart_data)
            self.changes.append(f"Updated ARR ramp chart for {company_key.title()}")

    def _apply_fund_metrics(self) -> None:
        if not self.fund_metrics:
            return
        for slide_idx, slide in enumerate(self.presentation.slides):
            for shape in slide.shapes:
                if not shape.has_text_frame:
                    continue
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        original = run.text
                        new_text, changed = self._replace_metrics_in_text(original, self.fund_metrics)
                        if changed:
                            run.text = new_text
                            self.changes.append(f"Updated fund overview content on slide {slide_idx + 1}")

    def update(self) -> None:
        self._apply_company_metrics()
        self._apply_fund_metrics()

    def save(self, output_path: str) -> None:
        self.presentation.save(output_path)

    def summary(self) -> str:
        if not self.changes:
            return "No metric updates applied."
        return "\n".join(self.changes)
