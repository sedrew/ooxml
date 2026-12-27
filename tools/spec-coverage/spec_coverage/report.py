"""Write the single-file HTML report: the template with the data embedded as JSON."""

from __future__ import annotations

import json
from pathlib import Path

TEMPLATE = Path(__file__).with_name("report.html")
COMPARE_TEMPLATE = Path(__file__).with_name("compare.html")


def _fill(template: Path, data: dict) -> str:
	payload = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
	return template.read_text(encoding="utf-8").replace("/*__DATA__*/null", payload, 1)


def render(data: dict) -> str:
	return _fill(TEMPLATE, data)


def render_compare(data: dict) -> str:
	return _fill(COMPARE_TEMPLATE, data)
