"""Command line: `python -m spec_coverage report --config spec-coverage.toml`."""

from __future__ import annotations

import argparse
import datetime
import json
import subprocess
import sys
from pathlib import Path

from .compare import compare, text
from .config import default_config, load_config
from .documents import needs, needs_text, scan_documents
from .fetch import PINNED_REF, fetch_schemas
from .inventory import load_inventory
from .match import OFFICES, evaluate, scan_project, summarise
from .report import render, render_compare

TOOL_DIR = Path(__file__).resolve().parent.parent
DEFAULT_SPECS = TOOL_DIR / "specs" / "open-xml-sdk"


def _commit(root: Path) -> str:
	try:
		out = subprocess.run(
			["git", "-C", str(root), "rev-parse", "--short", "HEAD"],
			capture_output=True,
			text=True,
			check=True,
		)
		return out.stdout.strip()
	except (OSError, subprocess.CalledProcessError):
		return ""


def _percent(found: int, total: int) -> str:
	return f"{round(100 * found / total):3d}%" if total else "   -"


def build(config_path: Path | None, specs: Path, root: Path | None = None, name: str | None = None) -> dict:
	"""Scan one project. With `root` and no config the generic defaults apply (any library)."""
	if root is not None and config_path is None:
		config = default_config(root, name)
	else:
		config = load_config(config_path or TOOL_DIR / "spec-coverage.toml")
		if root is not None:
			config.root = root.resolve()
		if name:
			config.name = name
	inventory = load_inventory(specs)
	scans = scan_project(config, inventory)
	namespaces = evaluate(config, inventory, scans)
	ref = specs / "REF"
	return {
		"project": config.name,
		"generated": datetime.date.today().isoformat(),
		"commit": _commit(config.root),
		"specRef": ref.read_text().strip() if ref.exists() else "",
		"files": len(scans),
		"offices": OFFICES,
		"areas": [area.name for area in config.areas],
		"formats": config.formats(),
		"summary": summarise(namespaces),
		"namespaces": namespaces,
	}


def print_summary(data: dict) -> None:
	total = data["summary"]["total"]
	print(f"{data['project']}: {data['files']} files scanned")
	print(
		f"elements   {total['found']} / {total['elements']}  {_percent(total['found'], total['elements'])}"
		f"   (bare-name matches that are ambiguous: {total['low']})"
	)
	print(
		f"attributes {total['attributesFound']} / {total['attributes']}  "
		f"{_percent(total['attributesFound'], total['attributes'])}"
	)
	print(
		f"enum values {total['valuesFound']} / {total['values']}  "
		f"{_percent(total['valuesFound'], total['values'])}"
	)
	print(f"elements the API creates: {total['api']}")
	print()
	print(f"{'':20}" + "".join(f"{office.replace('Office', '').replace('Microsoft', 'M'):>8}" for office in data["offices"]))
	order = {name: i for i, name in enumerate(data["areas"])}
	for area, cells in sorted(data["summary"]["cells"].items(), key=lambda c: order.get(c[0], 99)):
		row = "".join(
			f"{_percent(cells[o]['found'], cells[o]['elements']):>8}" if o in cells else f"{'·':>8}"
			for o in data["offices"]
		)
		print(f"{area:20}{row}")


def main(argv: list[str] | None = None) -> int:
	parser = argparse.ArgumentParser(prog="spec_coverage", description=__doc__)
	commands = parser.add_subparsers(dest="command", required=True)

	fetch = commands.add_parser("fetch", help="download the Open XML SDK schema data")
	fetch.add_argument("--ref", default=PINNED_REF)
	fetch.add_argument("--specs", type=Path, default=DEFAULT_SPECS)

	report = commands.add_parser("report", help="scan a project and write the report")
	report.add_argument("--config", type=Path, help="default: spec-coverage.toml, unless --root is given")
	report.add_argument("--root", type=Path, help="source folder of any library; generic defaults apply")
	report.add_argument("--name", help="project name shown in the report")
	report.add_argument("--specs", type=Path, default=DEFAULT_SPECS)
	report.add_argument("--out", type=Path, default=TOOL_DIR / "out")
	report.add_argument("--min", type=float, help="fail when element coverage is below this percent")

	diff = commands.add_parser("compare", help="compare two coverage.json files (branches or libraries)")
	diff.add_argument("before", type=Path)
	diff.add_argument("after", type=Path)
	diff.add_argument("--out", type=Path, default=TOOL_DIR / "out" / "compare")

	need = commands.add_parser("needs", help="check a coverage run against what real documents use")
	need.add_argument("coverage", type=Path, help="a coverage.json")
	need.add_argument("documents", type=Path, nargs="+", help=".pptx, .docx, .xlsx files or folders")
	need.add_argument("--specs", type=Path, default=DEFAULT_SPECS)
	need.add_argument("--out", type=Path, help="folder for needs.json")

	args = parser.parse_args(argv)
	if args.command == "needs":
		usage = scan_documents(args.documents, load_inventory(args.specs))
		result = needs(json.loads(args.coverage.read_text(encoding="utf-8")), usage)
		if args.out:
			args.out.mkdir(parents=True, exist_ok=True)
			(args.out / "needs.json").write_text(json.dumps(result, ensure_ascii=False, indent=1), encoding="utf-8")
		print(needs_text(result))
		return 0
	if args.command == "fetch":
		print(f"{fetch_schemas(args.specs, args.ref)} schema files in {args.specs}")
		return 0
	if args.command == "compare":
		result = compare(
			json.loads(args.before.read_text(encoding="utf-8")),
			json.loads(args.after.read_text(encoding="utf-8")),
		)
		args.out.mkdir(parents=True, exist_ok=True)
		(args.out / "compare.json").write_text(json.dumps(result, ensure_ascii=False), encoding="utf-8")
		(args.out / "index.html").write_text(render_compare(result), encoding="utf-8")
		print(text(result))
		print(f"\nreport: {args.out / 'index.html'}")
		return 0

	data = build(args.config, args.specs, args.root, args.name)
	args.out.mkdir(parents=True, exist_ok=True)
	(args.out / "coverage.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
	(args.out / "index.html").write_text(render(data), encoding="utf-8")
	print_summary(data)
	print(f"\nreport: {args.out / 'index.html'}")
	total = data["summary"]["total"]
	if args.min is not None and 100 * total["found"] / max(total["elements"], 1) < args.min:
		print(f"element coverage is below {args.min}%", file=sys.stderr)
		return 1
	return 0


if __name__ == "__main__":
	raise SystemExit(main())
