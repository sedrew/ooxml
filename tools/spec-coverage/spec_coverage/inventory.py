"""The spec inventory: every element and attribute the schemas declare, by namespace."""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path

BASE_OFFICE = "Office2007"
_YEAR = re.compile(r"(?<!\d)(20\d\d)(?!\d)")
_ENUM = re.compile(r"EnumValue<(?:[\w.]+\.)?(\w+)>")


@dataclass
class Element:
	local: str
	# Attribute names as written in a document (`val` when unqualified, `r:id` when qualified),
	# each with the values its enumeration allows (empty when the attribute is not an enumeration).
	attributes: dict[str, set[str]] = field(default_factory=dict)


@dataclass
class Namespace:
	prefix: str
	uri: str
	office: str
	year: int | None
	elements: dict[str, Element] = field(default_factory=dict)


def uri_year(uri: str) -> int | None:
	match = _YEAR.search(uri)
	return int(match.group(1)) if match else None


def load_inventory(spec_dir: Path) -> dict[str, Namespace]:
	"""Read the Open XML SDK schema data; returns the namespaces that declare elements, by prefix."""
	namespaces: dict[str, Namespace] = {}
	for entry in json.loads((spec_dir / "namespaces.json").read_text(encoding="utf-8-sig")):
		prefix = entry.get("Prefix")
		if prefix:
			uri = entry["Uri"]
			namespaces[prefix] = Namespace(prefix, uri, entry.get("Version", BASE_OFFICE), uri_year(uri))

	schemas = [
		json.loads(path.read_text(encoding="utf-8-sig"))
		for path in sorted((spec_dir / "schemas").glob("*.json"))
	]
	# An attribute names its enumeration by class name only. The same name can exist in two
	# schemas, so the schema's own enumeration wins and a name shared by others is left out.
	shared: dict[str, list[set[str]]] = {}
	for schema in schemas:
		for enum in schema.get("Enums", []):
			shared.setdefault(enum["Name"], []).append({f["Value"] for f in enum.get("Facets", [])})

	for schema in schemas:
		local_enums = {
			enum["Name"]: {f["Value"] for f in enum.get("Facets", [])}
			for enum in schema.get("Enums", [])
		}
		# An abstract type ("a:CT_TextCharacterProperties/") holds the attributes its derived
		# elements (a:rPr, a:defRPr) share; a derived type names it in `BaseClass`.
		abstract = {t["ClassName"]: t for t in schema.get("Types", []) if t["Name"].endswith("/")}

		def attributes_of(declared: dict) -> list[dict]:
			own = list(declared.get("Attributes", []))
			base = abstract.get(declared.get("BaseClass", "")) if declared.get("IsDerived") else None
			seen = {declared["ClassName"]}
			while base is not None and base["ClassName"] not in seen:
				seen.add(base["ClassName"])
				own += base.get("Attributes", [])
				base = abstract.get(base.get("BaseClass", "")) if base.get("IsDerived") else None
			return own

		for declared in schema.get("Types", []):
			# "cx:CT_ChartSpace/cx:chartSpace": the type, then the element. Abstract types have none.
			qname = declared["Name"].partition("/")[2]
			prefix, _, local = qname.partition(":")
			namespace = namespaces.get(prefix)
			if not local or namespace is None:
				continue
			element = namespace.elements.setdefault(local, Element(local))
			for attribute in attributes_of(declared):
				values = element.attributes.setdefault(attribute["QName"].removeprefix(":"), set())
				enum = _ENUM.search(attribute.get("Type", ""))
				if enum:
					name = enum.group(1)
					candidates = shared.get(name, [])
					if name in local_enums:
						values |= local_enums[name]
					elif len(candidates) == 1:
						values |= candidates[0]
	return {prefix: ns for prefix, ns in namespaces.items() if ns.elements}


def known_names(inventory: dict[str, Namespace]) -> tuple[frozenset[str], frozenset[str]]:
	"""The prefixes and the bare names worth keeping from a scan."""
	prefixes = set(inventory)
	names: set[str] = set()
	for namespace in inventory.values():
		for element in namespace.elements.values():
			names.add(element.local)
			for attribute, values in element.attributes.items():
				names |= values
				prefix, colon, local = attribute.partition(":")
				names.add(local if colon else attribute)
				if colon:
					prefixes.add(prefix)
	return frozenset(prefixes), frozenset(names)
