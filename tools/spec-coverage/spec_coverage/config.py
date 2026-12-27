"""Project configuration: what to scan, which files read or write, which area owns a namespace."""

from __future__ import annotations

import re
import tomllib
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path

OTHER_AREA = "Прочее"
# The file formats a report can be narrowed to. An area that every format uses (DrawingML,
# charts, SmartArt) belongs to all of them; a format's own markup belongs to it alone.
FORMATS = ["pptx", "docx", "xlsx"]
OWN_FORMAT = {"PresentationML": ["pptx"], "WordprocessingML": ["docx"], "SpreadsheetML": ["xlsx"]}


def default_formats(area: str) -> list[str]:
	return OWN_FORMAT.get(area, FORMATS)

# Defaults for a project that gives no config: common file naming, and every area in every path.
DEFAULT_READ = [
	"**/parse*", "**/*-parse*", "**/*_parse*", "**/*parser*",
	"**/read/**", "**/reader/**", "**/read-*", "**/read_*", "**/*-read*", "**/*_read*", "**/*reader*",
	"**/load/**", "**/load-*", "**/load_*", "**/*loader*", "**/*deserial*",
]
DEFAULT_WRITE = [
	"**/write/**", "**/writer/**", "**/write*", "**/*-write*", "**/*_write*", "**/*writer*",
	"**/save*", "**/*-save*", "**/*_save*", "**/*serial*",
]
DEFAULT_CREATE = ["**/builder*/**", "**/*builder*", "**/sdk/**", "**/create*", "**/*-create*", "**/*_create*"]
DEFAULT_AREAS = [
	("Диаграммы", ["chart"]),
	("WordprocessingML", ["wordprocessing", "/word"]),
	("SpreadsheetML", ["spreadsheet", "/excel"]),
	("PresentationML", ["presentationml", "/powerpoint"]),
	("SmartArt", ["diagram"]),
	("Формулы", ["officeDocument/2006/math"]),
	("DrawingML", ["drawing", "/office/thememl", "svg"]),
	("VML", ["urn:schemas-microsoft-com"]),
]


@lru_cache(maxsize=None)
def _glob(pattern: str) -> re.Pattern[str]:
	"""`**` crosses directories, `*` stays inside one; a leading `**/` also matches the root."""
	out = ""
	i = 0
	while i < len(pattern):
		if pattern.startswith("**/", i):
			out += "(?:.*/)?"
			i += 3
		elif pattern.startswith("**", i):
			out += ".*"
			i += 2
		elif pattern[i] == "*":
			out += "[^/]*"
			i += 1
		else:
			out += re.escape(pattern[i])
			i += 1
	return re.compile(out + r"\Z")


def matches(path: str, patterns: list[str]) -> bool:
	return any(_glob(pattern).match(path) for pattern in patterns)


@dataclass
class Area:
	name: str
	uri: list[str]
	paths: list[str]
	formats: list[str] = field(default_factory=lambda: list(FORMATS))


@dataclass
class Config:
	name: str = "project"
	root: Path = Path(".")
	include: list[str] = field(default_factory=lambda: ["**"])
	exclude: list[str] = field(default_factory=list)
	identifiers: bool = False
	read: list[str] = field(default_factory=list)
	write: list[str] = field(default_factory=list)
	create: list[str] = field(default_factory=list)
	aliases: dict[str, list[str]] = field(default_factory=dict)
	kept: set[str] = field(default_factory=set)
	areas: list[Area] = field(default_factory=list)

	def area_of(self, uri: str) -> Area:
		for area in self.areas:
			if any(part in uri for part in area.uri):
				return area
		return Area(OTHER_AREA, [], ["**"])

	def formats(self) -> dict[str, list[str]]:
		"""The formats each area belongs to, for the report's format tabs."""
		return {area.name: area.formats for area in self.areas} | {OTHER_AREA: list(FORMATS)}

	def roles_of(self, path: str) -> frozenset[str]:
		roles = set()
		if matches(path, self.read):
			roles.add("read")
		if matches(path, self.write):
			roles.add("write")
		if matches(path, self.create):
			roles.add("create")
		return frozenset(roles)


def default_config(root: Path, name: str | None = None) -> Config:
	"""The configuration used when a project has none: scan everything under `root`."""
	return Config(
		name=name or root.resolve().name,
		root=root.resolve(),
		exclude=[
			"**/*.test.*", "**/*.spec.*", "**/*.d.ts", "**/test_*.py", "**/*_test.py",
			"**/tests/**", "**/test/**", "**/__tests__/**", "**/__fixtures__/**",
			"**/benches/**", "**/examples/**", "**/dist/**", "**/build/**",
		],
		read=DEFAULT_READ,
		write=DEFAULT_WRITE,
		create=DEFAULT_CREATE,
		areas=[Area(area, uri, ["**"], default_formats(area)) for area, uri in DEFAULT_AREAS],
	)


def load_config(path: Path) -> Config:
	raw = tomllib.loads(path.read_text(encoding="utf-8"))
	project = raw.get("project", {})
	roles = raw.get("roles", {})
	return Config(
		name=project.get("name", path.parent.name),
		root=(path.parent / project.get("root", ".")).resolve(),
		include=project.get("include", ["**"]),
		exclude=project.get("exclude", []),
		identifiers=project.get("identifiers", False),
		read=roles.get("read", DEFAULT_READ),
		write=roles.get("write", DEFAULT_WRITE),
		create=roles.get("create", DEFAULT_CREATE),
		aliases=raw.get("aliases", {}),
		kept=set(raw.get("kept", {}).get("elements", [])),
		areas=[
			Area(a["name"], a["uri"], a.get("paths", ["**"]), a.get("formats", default_formats(a["name"])))
			for a in raw.get("area", [])
		]
		or [Area(area, uri, ["**"], default_formats(area)) for area, uri in DEFAULT_AREAS],
	)
