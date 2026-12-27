"""Compare two coverage runs (two branches, two releases): what the second one gained or lost."""

from __future__ import annotations

from collections import defaultdict

from .config import FORMATS, default_formats
from .match import count, summarise

CHANGED = ("status", "api", "files", "attributes", "attributesLost", "values", "valuesLost", "apiValues", "apiValuesLost")
RANK = {"none": 0, "seen": 1, "ro": 2, "wo": 2, "rw": 3, "kept": 3}
KEYS = ["found", "api", "files", "attributesFound", "valuesFound", "valuesApi"]


def _index(data: dict) -> dict[str, tuple[dict, dict]]:
	return {f"{ns['prefix']}:{e['n']}": (e, ns) for ns in data["namespaces"] for e in ns["elements"]}


def compare(before: dict, after: dict) -> dict:
	"""Per-element changes and their totals, overall and per area."""
	old, new = _index(before), _index(after)
	changes = []
	for name in sorted(old.keys() & new.keys()):
		(a, _), (b, ns) = old[name], new[name]
		old_values = {(x[0], v) for x in a["enum"] for v in x[1]}
		new_values = {(x[0], v) for x in b["enum"] for v in x[1]}
		old_offered = {(x[0], v) for x in a["enum"] for v in x[3]}
		new_offered = {(x[0], v) for x in b["enum"] for v in x[3]}
		change = {
			"name": name,
			"area": ns["area"],
			"office": ns["office"],
			"status": [a["s"], b["s"]] if a["s"] != b["s"] else None,
			"api": [a["api"], b["api"]] if a["api"] != b["api"] else None,
			"files": b["files"] - a["files"],
			"attributes": sorted(set(b["ok"]) - set(a["ok"])),
			"attributesLost": sorted(set(a["ok"]) - set(b["ok"])),
			"values": sorted(f"{attr}={v}" for attr, v in new_values - old_values),
			"valuesLost": sorted(f"{attr}={v}" for attr, v in old_values - new_values),
			"apiValues": sorted(f"{attr}={v}" for attr, v in new_offered - old_offered),
			"apiValuesLost": sorted(f"{attr}={v}" for attr, v in old_offered - new_offered),
			"at": b["at"],
		}
		if any(change[k] for k in CHANGED):
			changes.append(change)

	def totals(rows: list[dict]) -> dict:
		return {
			"elements": len(rows),
			"statusUp": sum(bool(c["status"]) and RANK[c["status"][1]] > RANK[c["status"][0]] for c in rows),
			"statusDown": sum(bool(c["status"]) and RANK[c["status"][1]] < RANK[c["status"][0]] for c in rows),
			"apiGained": sum(c["api"] == [False, True] for c in rows),
			"apiLost": sum(c["api"] == [True, False] for c in rows),
			"files": sum(c["files"] for c in rows),
			"attributes": sum(len(c["attributes"]) for c in rows),
			"attributesLost": sum(len(c["attributesLost"]) for c in rows),
			"values": sum(len(c["values"]) for c in rows),
			"valuesLost": sum(len(c["valuesLost"]) for c in rows),
			"apiValues": sum(len(c["apiValues"]) for c in rows),
			"apiValuesLost": sum(len(c["apiValuesLost"]) for c in rows),
		}

	by_area: dict[str, list[dict]] = defaultdict(list)
	for change in changes:
		by_area[change["area"]].append(change)
	cells: dict[str, dict[str, list[int]]] = defaultdict(dict)
	for side, data in enumerate((before, after)):
		for area, row in data["summary"]["cells"].items():
			for office, cell in row.items():
				slot = cells[area].setdefault(office, [0, 0, 0, 0])
				slot[side * 2 : side * 2 + 2] = [cell["found"], cell["elements"]]
	in_a = {name for name, (e, _) in old.items() if e["s"] != "none"}
	in_b = {name for name, (e, _) in new.items() if e["s"] != "none"}
	formats = after.get("formats") or before.get("formats") or {}

	def view(wanted: str | None) -> dict:
		"""The totals, overlap and cells of both runs, narrowed to one format's areas."""

		def keep(data: dict) -> list[dict]:
			return [
				ns for ns in data["namespaces"]
				if wanted is None or wanted in formats.get(ns["area"], default_formats(ns["area"]))
			]

		a, b = keep(before), keep(after)
		names_a = {f"{ns['prefix']}:{e['n']}" for ns in a for e in ns["elements"] if e["s"] != "none"}
		names_b = {f"{ns['prefix']}:{e['n']}" for ns in b for e in ns["elements"] if e["s"] != "none"}
		everything = {f"{ns['prefix']}:{e['n']}" for ns in a + b for e in ns["elements"]}
		grid: dict[str, dict[str, list[int]]] = defaultdict(dict)
		for side, records in enumerate((a, b)):
			for area, row in summarise(records)["cells"].items():
				for office, cell in row.items():
					slot = grid[area].setdefault(office, [0, 0, 0, 0])
					slot[side * 2 : side * 2 + 2] = [cell["found"], cell["elements"]]
		return {
			"before": count(a),
			"after": count(b),
			"overlap": {
				"onlyBefore": len(names_a - names_b),
				"both": len(names_a & names_b),
				"onlyAfter": len(names_b - names_a),
				"neither": len(everything - names_a - names_b),
			},
			"cells": grid,
		}

	return {
		"formats": formats,
		"views": {"all": view(None)} | {name: view(name) for name in FORMATS},
		# How the two sets of mentioned elements overlap, out of every element in the schemas.
		"overlap": {
			"onlyBefore": len(in_a - in_b),
			"both": len(in_a & in_b),
			"onlyAfter": len(in_b - in_a),
			"neither": len(new.keys() | old.keys()) - len(in_a | in_b),
		},
		"offices": after["offices"],
		"cells": cells,
		"before": {k: before[k] for k in ("project", "commit", "files")} | {"total": before["summary"]["total"]},
		"after": {k: after[k] for k in ("project", "commit", "files")} | {"total": after["summary"]["total"]},
		"total": totals(changes),
		"areas": {area: totals(rows) for area, rows in by_area.items()},
		"changes": changes,
	}


def text(result: dict) -> str:
	a, b, t = result["before"], result["after"], result["total"]
	lines = [f"{a['project']}  ->  {b['project']}", ""]
	labels = {
		"found": "elements mentioned",
		"api": "elements the API creates",
		"files": "element mentions (files)",
		"attributesFound": "attributes",
		"valuesFound": "enum values",
		"valuesApi": "enum values the API offers",
	}
	for key in KEYS:
		delta = b["total"][key] - a["total"][key]
		lines.append(f"{labels[key]:28}{a['total'][key]:>7} -> {b['total'][key]:<7} {delta:+d}")
	lines += [
		"",
		f"elements changed: {t['elements']}  (status up {t['statusUp']}, down {t['statusDown']}; "
		f"API gained {t['apiGained']}, lost {t['apiLost']})",
		f"attributes gained {t['attributes']}, lost {t['attributesLost']}; "
		f"enum values gained {t['values']}, lost {t['valuesLost']}; "
		f"offered by the API gained {t['apiValues']}, lost {t['apiValuesLost']}",
		"",
	]
	for area, row in sorted(result["areas"].items(), key=lambda r: -r[1]["elements"]):
		lines.append(
			f"{area:20} elements {row['elements']:>4}  API +{row['apiGained']:<3} files {row['files']:+4d}  "
			f"attributes +{row['attributes']:<3} values +{row['values']:<3} API values +{row['apiValues']}"
		)
	return "\n".join(lines)
