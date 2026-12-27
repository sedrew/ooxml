"""Find the XML names a source file mentions, using tree-sitter so every language is read the same way.

Only string literals count as a mention (and identifiers, when a project opts in): comments never
do. Field names (object keys, declared fields, keyword arguments) are collected separately: they do
not make an element covered, but they tie an attribute or an enum value to the element a file
works on. A language is one entry in `LANGUAGES`: its file extensions, its grammar and its queries.
"""

from __future__ import annotations

import importlib
import re
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path

from tree_sitter import Language, Parser, Query, QueryCursor


@dataclass(frozen=True)
class LanguageSpec:
	extensions: tuple[str, ...]
	module: str
	factory: str
	strings: str
	identifiers: str
	# Names a file gives to fields: `{ val: 1 }`, `val?: string`, `val=1`, `val: 1` in a struct.
	keys: str
	# Children of a string node that hold code, not text (`${...}`, f-string fields).
	holes: frozenset[str] = frozenset()
	# A string whose parent has this type is documentation, not data.
	doc_parent: str | None = None


_TS_STRINGS = "[(string) (template_string)] @s"
_TS_KEYS = (
	"[(pair key: (property_identifier) @k) (shorthand_property_identifier) @k"
	" (property_signature name: (property_identifier) @k)"
	" (public_field_definition name: (property_identifier) @k)]"
)
_TS_IDENTIFIERS = (
	"[(identifier) (property_identifier) (shorthand_property_identifier) (type_identifier)] @i"
)

LANGUAGES: dict[str, LanguageSpec] = {
	"typescript": LanguageSpec(
		(".ts", ".mts", ".cts", ".js", ".mjs", ".cjs"),
		"tree_sitter_typescript",
		"language_typescript",
		_TS_STRINGS,
		_TS_IDENTIFIERS,
		_TS_KEYS,
		frozenset({"template_substitution"}),
	),
	"tsx": LanguageSpec(
		(".tsx", ".jsx"),
		"tree_sitter_typescript",
		"language_tsx",
		_TS_STRINGS,
		_TS_IDENTIFIERS,
		_TS_KEYS,
		frozenset({"template_substitution"}),
	),
	"python": LanguageSpec(
		(".py",),
		"tree_sitter_python",
		"language",
		"(string) @s",
		"(identifier) @i",
		"[(keyword_argument name: (identifier) @k) (assignment left: (identifier) @k)]",
		frozenset({"interpolation"}),
		"expression_statement",
	),
	"rust": LanguageSpec(
		(".rs",),
		"tree_sitter_rust",
		"language",
		"[(string_literal) (raw_string_literal)] @s",
		"[(identifier) (field_identifier) (type_identifier)] @i",
		"[(field_initializer field: (field_identifier) @k) (field_declaration name: (field_identifier) @k)"
		" (shorthand_field_initializer (identifier) @k)]",
	),
}

EXTENSIONS: dict[str, str] = {
	extension: name for name, spec in LANGUAGES.items() for extension in spec.extensions
}

_OPEN = re.compile(r"^[A-Za-z]*#*(\"\"\"|'''|\"|'|`)")
_CLOSE = re.compile(r"(\"\"\"|'''|\"|'|`)#*$")
_ESCAPE = re.compile(r"\\[ntr]")
_PREFIXED = re.compile(r"(?<![\w.:-])([A-Za-z][A-Za-z0-9]*):([A-Za-z_][\w.-]*)")
_BARE = re.compile(r"[A-Za-z_][\w.-]*")
_TAG = re.compile(r"</?([A-Za-z_][\w.-]*)(?=[\s/>]|$)")
_ATTRIBUTE = re.compile(r"(?<![\w:.-])([A-Za-z_][\w.-]*)=(?=[\"'\\\s]|$)")
_PREFIXED_TAG = re.compile(r"</?([A-Za-z][A-Za-z0-9]*):([A-Za-z_][\w.-]*)")
_URI = re.compile(r"(?:https?://|urn:)[^\s\"'<>)]+")
# XML-to-object mappers mark attribute keys: `@_val` (fast-xml-parser), `@val`, `$val`; the Open
# XML SDK data writes an attribute of no namespace as `:val`.
_ATTRIBUTE_MARK = re.compile(r"^(?:@_?|\$|:)(?=[A-Za-z])")


@dataclass
class FileNames:
	"""Names found in one file, each with the first line it appears on."""

	prefixed: dict[tuple[str, str], int]
	bare: dict[str, int]
	keys: set[str] = field(default_factory=set)
	# Names written as markup inside a string (`<a:r>`, `</a:r>`, `<r>`): the file builds XML
	# text, so this is evidence of writing whatever the file is called. `a:r` or bare `r`.
	tagged: set[str] = field(default_factory=set)
	# Namespace URIs the file spells out: the project handles that namespace.
	uris: set[str] = field(default_factory=set)


@lru_cache(maxsize=None)
def _tools(name: str) -> tuple[Parser, Query, Query, Query, LanguageSpec]:
	spec = LANGUAGES[name]
	language = Language(getattr(importlib.import_module(spec.module), spec.factory)())
	queries = (Query(language, q) for q in (spec.strings, spec.identifiers, spec.keys))
	return Parser(language), *queries, spec


def literal_text(node, source: bytes, holes: frozenset[str]) -> str:
	"""The text of a string node without its quotes and without embedded code."""
	parts = []
	start = node.start_byte
	for child in node.children:
		if child.type in holes:
			parts.append(source[start : child.start_byte])
			start = child.end_byte
	parts.append(source[start : node.end_byte])
	text = b"".join(parts).decode("utf-8", "replace")
	text = _CLOSE.sub("", _OPEN.sub("", text, count=1), count=1)
	return _ESCAPE.sub(" ", text).replace('\\"', '"').replace("\\'", "'")


def names_in_literal(text: str) -> tuple[list[tuple[str, str]], list[str], list[str]]:
	"""Prefixed names (`cx:numDim`), bare names (`numDim`, `<numDim`, `layoutId=`, `@_val`) and
	the names written as markup (`<cx:numDim`, `<numDim`) in a literal."""
	text = _ATTRIBUTE_MARK.sub("", text, count=1)
	prefixed = [(m.group(1), m.group(2).rstrip(".-")) for m in _PREFIXED.finditer(text)]
	bare, tagged = [], []
	if _BARE.fullmatch(text):
		bare.append(text)
	elif "<" in text or "=" in text:
		tags = [m.group(1) for m in _TAG.finditer(text)]
		bare.extend(tags)
		tagged.extend(tags)
		tagged.extend(f"{m.group(1)}:{m.group(2).rstrip('.-')}" for m in _PREFIXED_TAG.finditer(text))
		bare.extend(m.group(1) for m in _ATTRIBUTE.finditer(text))
	return prefixed, bare, tagged


def scan_source(
	source: bytes,
	language: str,
	prefixes: frozenset[str],
	names: frozenset[str],
	identifiers: bool = False,
	uris: frozenset[str] = frozenset(),
) -> FileNames:
	parser, strings, idents, keys, spec = _tools(language)
	root = parser.parse(source).root_node
	found = FileNames({}, {})
	for node in QueryCursor(strings).captures(root).get("s", []):
		if spec.doc_parent and node.parent is not None and node.parent.type == spec.doc_parent:
			continue
		line = node.start_point[0] + 1
		text = literal_text(node, source, spec.holes)
		if uris and ("://" in text or "urn:" in text):
			found.uris.update(m.group(0) for m in _URI.finditer(text) if m.group(0) in uris)
		prefixed, bare, tagged = names_in_literal(text)
		found.tagged.update(t for t in tagged if t.rpartition(":")[2] in names)
		for prefix, local in prefixed:
			if prefix in prefixes and local in names:
				key = (prefix, local)
				found.prefixed[key] = min(line, found.prefixed.get(key, line))
		for name in bare:
			if name in names:
				found.bare[name] = min(line, found.bare.get(name, line))
	for node in QueryCursor(keys).captures(root).get("k", []):
		name = source[node.start_byte : node.end_byte].decode("utf-8", "replace")
		if name in names:
			found.keys.add(name)
	if identifiers:
		for node in QueryCursor(idents).captures(root).get("i", []):
			name = source[node.start_byte : node.end_byte].decode("utf-8", "replace")
			if name in names:
				line = node.start_point[0] + 1
				found.bare[name] = min(line, found.bare.get(name, line))
	return found


def scan_file(args: tuple) -> tuple[str, FileNames]:
	"""Worker entry: (absolute path, relative path, prefixes, names, identifiers, uris)."""
	absolute, relative, prefixes, names, identifiers, uris = args
	language = EXTENSIONS[Path(absolute).suffix]
	source = Path(absolute).read_bytes()
	return relative, scan_source(source, language, prefixes, names, identifiers, uris)
