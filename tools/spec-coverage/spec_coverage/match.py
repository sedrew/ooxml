"""Match the scanned names against the spec inventory and give each element a status.

Statuses, strongest first:
  kept  listed in the config as preserved verbatim (a scan cannot see that)
  rw    mentioned in a file that reads and in a file that writes
  ro    mentioned only where the project reads
  wo    mentioned only where the project writes
  seen  mentioned, in files whose role the config does not say
  none  not mentioned

Beside the status an element records whether a file of the `create` role mentions it (the public
API can build it, not only load and save it) and in how many files it is mentioned at all, so two
runs can be compared even when no status moves.

Three rules keep the result exact:
- A bare name (`numDim`) only counts for a namespace the project shows it handles: it spells the
  namespace URI or uses its prefix somewhere. A presentation library is not credited with Word
  elements because a word happens to match.
- A name written as markup in a string (`<a:r>`) is evidence of writing, whatever its file is called.
- An attribute with a distinctive name counts when the project mentions it in any file, so a
  shared helper that writes the attributes of several elements is not missed.

An attribute or an enum value otherwise belongs to an element only through a shared file: one that mentions
the element, or one of its area that names a field after it (`{ dispBlanksAs: 'zero' }`). Field
names never make the element itself covered.

"Mentioned" is all a scan can show. It is not evidence that the element behaves as in Office.
"""

from __future__ import annotations

import os
from collections import defaultdict
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

from .config import Config, matches
from .inventory import Namespace, known_names
from .scan import EXTENSIONS, FileNames, scan_file

OFFICES = [
	"Office2007",
	"Office2010",
	"Office2013",
	"Office2016",
	"Office2019",
	"Office2021",
	"Microsoft365",
]
# A bare name this short matches by accident (`t`, `v`, `r`), so it is flagged in the report.
# So is a bare name that several namespaces of one area declare (`marker` in `c` and `c16`):
# the scan cannot tell which of them the code means.
SHORT_NAME = 2
# An attribute name this few elements declare is distinctive enough to count project-wide.
DISTINCTIVE_OWNERS = 16


def source_files(config: Config) -> list[tuple[str, str]]:
	"""(absolute, relative) for every file of a supported language the config selects."""
	files = []
	for folder, folders, names in os.walk(config.root):
		folders[:] = sorted(d for d in folders if d not in {"node_modules", ".git", "target", ".venv"})
		for name in sorted(names):
			if Path(name).suffix not in EXTENSIONS:
				continue
			absolute = os.path.join(folder, name)
			relative = Path(absolute).relative_to(config.root).as_posix()
			if matches(relative, config.include) and not matches(relative, config.exclude):
				files.append((absolute, relative))
	return files


def scan_project(config: Config, inventory: dict[str, Namespace]) -> dict[str, FileNames]:
	prefixes, names = known_names(inventory)
	for aliases in config.aliases.values():
		prefixes |= set(aliases)
	uris = frozenset(namespace.uri for namespace in inventory.values())
	jobs = [(a, r, prefixes, names, config.identifiers, uris) for a, r in source_files(config)]
	if len(jobs) < 64:
		return dict(map(scan_file, jobs))
	with ProcessPoolExecutor() as pool:
		return dict(pool.map(scan_file, jobs, chunksize=32))


def _status(roles: set[str]) -> str:
	if {"read", "write"} <= roles:
		return "rw"
	if "read" in roles:
		return "ro"
	if "write" in roles:
		return "wo"
	return "seen"


def evaluate(
	config: Config, inventory: dict[str, Namespace], scans: dict[str, FileNames]
) -> list[dict]:
	"""One record per namespace: each element's status, its attributes and their enum values."""
	prefixed: dict[tuple[str, str], list[tuple[str, int]]] = defaultdict(list)
	bare: dict[str, list[tuple[str, int]]] = defaultdict(list)
	for path in sorted(scans):
		for key, line in scans[path].prefixed.items():
			prefixed[key].append((path, line))
		for name, line in scans[path].bare.items():
			bare[name].append((path, line))
	roles = {path: config.roles_of(path) for path in scans}
	creating = {path for path, found in roles.items() if "create" in found}

	owners_of: dict[tuple[str, str], int] = defaultdict(int)
	attribute_owners: dict[str, int] = defaultdict(int)
	for namespace in inventory.values():
		for local, element in namespace.elements.items():
			owners_of[(config.area_of(namespace.uri).name, local)] += 1
			for attribute in element.attributes:
				attribute_owners[attribute] += 1

	# The namespaces the project shows it handles. With no such signal at all (a project that
	# never spells a URI or a prefix) every namespace stays eligible.
	spelled = set().union(*(scan.uris for scan in scans.values())) if scans else set()
	used_prefixes = {prefix for prefix, _ in prefixed}
	handled = {
		namespace.prefix
		for namespace in inventory.values()
		if namespace.uri in spelled
		or used_prefixes & {namespace.prefix, *config.aliases.get(namespace.prefix, [])}
	}
	mentioned_anywhere = set(bare) | {name for scan in scans.values() for name in scan.keys}

	result = []
	for namespace in inventory.values():
		area = config.area_of(namespace.uri)
		prefixes = [namespace.prefix, *config.aliases.get(namespace.prefix, [])]
		in_area = {path for path in scans if matches(path, area.paths)}
		elements = []
		for local in sorted(namespace.elements):
			strong = [hit for p in prefixes for hit in prefixed.get((p, local), [])]
			eligible = not handled or namespace.prefix in handled
			weak = [hit for hit in bare.get(local, []) if hit[0] in in_area] if eligible else []
			hits = strong + weak
			files = {path for path, _ in hits}
			found_roles = set().union(*(roles[path] for path in files)) if files else set()
			if any(
				any(f"{p}:{local}" in scans[path].tagged for p in prefixes)
				or (eligible and path in in_area and local in scans[path].tagged)
				for path in files
			):
				found_roles.add("write")
			status = _status(found_roles) if hits else "none"
			if f"{namespace.prefix}:{local}" in config.kept:
				status = "kept"

			ok, missing, far, enums = [], [], [], []
			# Files that work on this element: they mention it, or name a field after it.
			near = (files | {path for path in in_area if local in scans[path].keys}) if hits else set()
			for attribute, values in sorted(namespace.elements[local].attributes.items()):
				a_prefix, colon, a_local = attribute.partition(":")
				owners = [a_prefix, *config.aliases.get(a_prefix, [])] if colon else prefixes
				keys = [(p, a_local if colon else attribute) for p in owners]
				name = a_local if colon else attribute
				seen = any(
					name in scans[path].bare
					or name in scans[path].keys
					or any(key in scans[path].prefixed for key in keys)
					for path in files
				)
				if not seen and hits and len(name) > SHORT_NAME:
					# A shared helper may write this attribute in another file.
					if attribute_owners[attribute] <= DISTINCTIVE_OWNERS and (
						name in mentioned_anywhere or any(key in prefixed for key in keys)
					):
						seen = True
						far.append(attribute)
				(ok if seen else missing).append(attribute)
				if values:
					found = sorted(v for v in values if any(h[0] in near for h in bare.get(v, [])))
					# The fourth list: the found values a `create` file mentions (the API offers them).
					offered = [
						v for v in found
						if any(h[0] in creating and h[0] in near for h in bare.get(v, []))
					]
					enums.append([attribute, found, sorted(values - set(found)), offered])

			# Show the most telling place: a prefixed hit first, then a reader, then by path.
			where = min(hits, key=lambda h: (h not in strong, "read" not in roles[h[0]], h)) if hits else None
			elements.append(
				{
					"n": local,
					"s": status,
					"api": bool(near & creating),
					"files": len(files),
					"low": bool(hits)
					and not strong
					and (len(local) <= SHORT_NAME or owners_of[(area.name, local)] > 1),
					"at": f"{where[0]}:{where[1]}" if where else "",
					"ok": ok,
					"far": far,
					"miss": missing,
					"enum": enums,
				}
			)
		result.append(
			{
				"prefix": namespace.prefix,
				"uri": namespace.uri,
				"office": namespace.office,
				"year": namespace.year,
				"area": area.name,
				"elements": elements,
			}
		)
	result.sort(key=lambda ns: (OFFICES.index(ns["office"]) if ns["office"] in OFFICES else 99, ns["prefix"]))
	return result


def count(records: list[dict]) -> dict:
	elements = [e for ns in records for e in ns["elements"]]
	by_status: dict[str, int] = defaultdict(int)
	for element in elements:
		by_status[element["s"]] += 1
	return {
		"elements": len(elements),
		"found": len(elements) - by_status["none"],
		"status": dict(by_status),
		"api": sum(e["api"] for e in elements),
		"files": sum(e["files"] for e in elements),
		"attributes": sum(len(e["ok"]) + len(e["miss"]) for e in elements),
		"attributesFound": sum(len(e["ok"]) for e in elements),
		"attributesFar": sum(len(e["far"]) for e in elements),
		"values": sum(len(x[1]) + len(x[2]) for e in elements for x in e["enum"]),
		"valuesFound": sum(len(x[1]) for e in elements for x in e["enum"]),
		"valuesApi": sum(len(x[3]) for e in elements for x in e["enum"]),
		"low": sum(e["low"] for e in elements),
	}


def summarise(namespaces: list[dict]) -> dict:
	"""Totals for the whole project and per area and Office version."""
	cells: dict[str, dict[str, dict]] = {}
	for area in dict.fromkeys(ns["area"] for ns in namespaces):
		cells[area] = {}
		for office in OFFICES:
			records = [ns for ns in namespaces if ns["area"] == area and ns["office"] == office]
			if records:
				cells[area][office] = count(records)
	return {"total": count(namespaces), "cells": cells}
