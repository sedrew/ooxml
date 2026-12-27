"""What real documents use, and whether a library covers it.

A `.pptx`, `.docx` or `.xlsx` is read part by part and every element, attribute and enumeration
value in it is counted by its namespace URI, so nothing here is a guess. `needs` then looks each of
them up in a coverage run: the answer to "does this library know everything my files contain?".
"""

from __future__ import annotations

import zipfile
from collections import defaultdict
from pathlib import Path
from xml.etree import ElementTree

from .inventory import Namespace

OOXML_SUFFIXES = {".pptx", ".docx", ".xlsx", ".potx", ".dotx", ".xltx", ".pptm", ".docm", ".xlsm"}
MAX_PART_BYTES = 64 * 1024 * 1024


def document_files(paths: list[Path]) -> list[Path]:
	files: list[Path] = []
	for path in paths:
		if path.is_dir():
			files += sorted(p for p in path.rglob("*") if p.suffix.lower() in OOXML_SUFFIXES)
		else:
			files.append(path)
	return files


def _split(tag: str) -> tuple[str, str]:
	uri, closing, local = tag[1:].partition("}") if tag.startswith("{") else ("", "", tag)
	return (uri, local) if closing else ("", tag)


def scan_documents(paths: list[Path], inventory: dict[str, Namespace]) -> dict:
	"""Elements and attributes the documents use: `{"p:sld": {"count": 3, "attrs": {"show": ["0"]}}}`.

	Names in namespaces the schemas do not describe (package relationships, document properties)
	are counted under `outside` and not looked up.
	"""
	by_uri = {namespace.uri: namespace.prefix for namespace in inventory.values()}
	used: dict[str, dict] = {}
	outside: dict[str, int] = defaultdict(int)
	parts = 0
	unreadable: list[str] = []
	for document in document_files(paths):
		# An encrypted or damaged document is not a zip package; it is reported, not guessed at.
		if not zipfile.is_zipfile(document):
			unreadable.append(document.name)
			continue
		with zipfile.ZipFile(document) as package:
			for info in package.infolist():
				if not info.filename.lower().endswith((".xml", ".vml")) or info.file_size > MAX_PART_BYTES:
					continue
				data = package.read(info)
				# A document type declaration has no place in an OOXML part and can be abused.
				if b"<!DOCTYPE" in data[:4096] or b"<!ENTITY" in data[:4096]:
					continue
				try:
					root = ElementTree.fromstring(data)
				except ElementTree.ParseError:
					continue
				parts += 1
				for node in root.iter():
					uri, local = _split(node.tag)
					prefix = by_uri.get(uri)
					if prefix is None:
						outside[f"{{{uri}}}{local}" if uri else local] += 1
						continue
					entry = used.setdefault(f"{prefix}:{local}", {"count": 0, "attrs": {}})
					entry["count"] += 1
					for name, value in node.attrib.items():
						a_uri, a_local = _split(name)
						if a_uri and a_uri not in by_uri:
							continue  # xml:space, mc:Ignorable and other markup of no schema here
						attribute = f"{by_uri[a_uri]}:{a_local}" if a_uri else a_local
						values = entry["attrs"].setdefault(attribute, [])
						if value not in values and len(values) < 200:
							values.append(value)
	return {
		"documents": len(document_files(paths)) - len(unreadable),
		"unreadable": unreadable,
		"parts": parts,
		"used": used,
		"outside": dict(outside),
	}


def needs(coverage: dict, usage: dict) -> dict:
	"""Look up everything the documents use in a coverage run; lists what the library does not mention."""
	known = {f"{ns['prefix']}:{e['n']}": e for ns in coverage["namespaces"] for e in ns["elements"]}
	result = {
		"project": coverage["project"],
		"documents": usage["documents"],
		"parts": usage["parts"],
		"elements": {"used": 0, "found": 0, "written": 0, "missing": []},
		"attributes": {"used": 0, "found": 0, "missing": []},
		"values": {"used": 0, "found": 0, "missing": []},
		"unknown": [],
		"outside": len(usage["outside"]),
		"unreadable": usage.get("unreadable", []),
	}
	for name, entry in sorted(usage["used"].items()):
		element = known.get(name)
		if element is None:
			result["unknown"].append(name)
			continue
		result["elements"]["used"] += 1
		if element["s"] == "none":
			result["elements"]["missing"].append({"name": name, "count": entry["count"]})
		else:
			result["elements"]["found"] += 1
			result["elements"]["written"] += element["s"] in ("rw", "wo")
		enums = {attribute: (set(found), set(missing)) for attribute, found, missing, *_ in element["enum"]}
		for attribute, values in sorted(entry["attrs"].items()):
			if attribute not in element["ok"] and attribute not in element["miss"]:
				continue  # not an attribute the schema declares for this element
			result["attributes"]["used"] += 1
			if attribute in element["ok"]:
				result["attributes"]["found"] += 1
			else:
				result["attributes"]["missing"].append(f"{name}@{attribute}")
			if attribute in enums:
				found, missing = enums[attribute]
				for value in values:
					if value in found or value in missing:
						result["values"]["used"] += 1
						if value in found:
							result["values"]["found"] += 1
						else:
							result["values"]["missing"].append(f"{name}@{attribute}={value}")
	return result


def needs_text(result: dict) -> str:
	lines = [
		f"{result['project']}: {result['documents']} documents, {result['parts']} XML parts",
		"",
	]
	for key, label in (("elements", "elements"), ("attributes", "attributes"), ("values", "enum values")):
		part = result[key]
		share = f"{round(100 * part['found'] / part['used'])}%" if part["used"] else "-"
		lines.append(f"{label:12} {part['found']:>5} / {part['used']:<5} {share}")
	lines.append(f"elements the library writes: {result['elements']['written']} / {result['elements']['used']}")
	for key, label in (("elements", "elements"), ("attributes", "attributes"), ("values", "enum values")):
		missing = result[key]["missing"]
		if missing:
			names = [m["name"] if isinstance(m, dict) else m for m in missing]
			lines += ["", f"not mentioned, {label} ({len(names)}):", "  " + ", ".join(names[:60])]
			if len(names) > 60:
				lines.append(f"  ... and {len(names) - 60} more (see needs.json)")
	if result["unknown"]:
		lines += ["", f"in a known namespace but not in the schema data ({len(result['unknown'])}): "
			+ ", ".join(result["unknown"][:20])]
	lines += ["", f"names outside the schemas (package plumbing, properties): {result['outside']}"]
	if result["unreadable"]:
		lines.append(f"not a zip package, skipped (encrypted or damaged): {len(result['unreadable'])}")
	return "\n".join(lines)
