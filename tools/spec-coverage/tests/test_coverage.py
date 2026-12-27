"""Scanner, matching and report tests. The scanner tests run the same checks in every language."""

from __future__ import annotations

from pathlib import Path

import pytest

from spec_coverage.cli import DEFAULT_SPECS, build
from spec_coverage.config import Area, Config, matches
from spec_coverage.inventory import Element, Namespace, known_names, load_inventory, uri_year
from spec_coverage.match import evaluate, scan_project, summarise
from spec_coverage.report import render
from spec_coverage.scan import FileNames, scan_source


def inventory() -> dict[str, Namespace]:
	cx = Namespace("cx", "http://schemas.microsoft.com/office/drawing/2014/chartex", "Office2016", 2014)
	cx.elements = {
		"series": Element("series", {"layoutId": {"funnel", "treemap"}, "hidden": set(), "r:id": set()}),
		"numDim": Element("numDim", {"type": set()}),
		"geography": Element("geography"),
		"v": Element("v"),
	}
	w = Namespace("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "Office2007", 2006)
	w.elements = {"p": Element("p", {"w:rsidR": set()}), "tbl": Element("tbl")}
	return {"cx": cx, "w": w}


SAMPLES = {
	"typescript": b"""// 'cx:geography' is only a comment
const a = el.localName === 'numDim';
const b = `<cx:series layoutId="${id}">${`<w:p>`}</cx:series>`;
""",
	"python": b'''def read(el):
    """Reads cx:geography (documentation only)."""
    a = el.tag == 'numDim'
    return f"<cx:series layoutId='{a}'>" + "<w:p>"
''',
	"rust": b'''fn read() {
    // "cx:geography" is only a comment
    let a = "numDim";
    let b = r#"<cx:series layoutId="1">"#;
    let c = b"w:p";
}
''',
}


@pytest.mark.parametrize("language", sorted(SAMPLES))
def test_scanner_reads_literals_and_skips_comments(language: str) -> None:
	prefixes, names = known_names(inventory())
	found = scan_source(SAMPLES[language], language, prefixes, names)
	assert set(found.prefixed) == {("cx", "series"), ("w", "p")}
	assert set(found.bare) == {"numDim", "layoutId"}
	assert found.bare["numDim"] == 3 if language == "python" else found.bare["numDim"] in (2, 3)


def test_identifiers_only_count_when_asked() -> None:
	prefixes, names = known_names(inventory())
	source = b"const numDim = node.geography;"
	assert scan_source(source, "typescript", prefixes, names).bare == {}
	assert set(scan_source(source, "typescript", prefixes, names, True).bare) == {"numDim", "geography"}


KEY_SAMPLES = {
	"typescript": b"interface In { layoutId?: string }\nconst a = { numDim: 1, series };\nconst b = x.geography;",
	"python": b"class S:\n    layoutId = Integer()\nf(numDim=1, series=series)\nb = x.geography",
	"rust": b"struct S { layoutId: u8 }\nfn f() { let a = S2 { numDim: 1, series }; let b = x.geography; }",
}


@pytest.mark.parametrize("language", sorted(KEY_SAMPLES))
def test_field_names_are_collected_apart_from_mentions(language: str) -> None:
	prefixes, names = known_names(inventory())
	found = scan_source(KEY_SAMPLES[language], language, prefixes, names)
	assert found.keys == {"layoutId", "numDim", "series"}
	assert found.bare == {} and found.prefixed == {}


def test_attribute_named_as_a_field_counts_in_the_element_file() -> None:
	found = statuses({"chart/write.ts": FileNames({("cx", "series"): 1}, {}, {"layoutId"})})
	assert found["cx:series"]["ok"] == ["layoutId"]


def test_glob_matching() -> None:
	assert matches("chart/ex/parse.ts", ["**/parse*"])
	assert matches("parse.ts", ["**/parse*"])
	assert not matches("chart/ex/sparse.ts", ["**/parse*"])
	assert matches("xlsx/read/a/b.ts", ["**/read/**"])
	assert not matches("chart/a.ts", ["*.ts"])


def test_uri_year() -> None:
	assert uri_year("http://schemas.microsoft.com/office/drawing/2014/chartex") == 2014
	assert uri_year("urn:schemas-microsoft-com:vml") is None


def config(**changes) -> Config:
	base = Config(
		read=["**/parse*"],
		write=["**/write*"],
		areas=[Area("Charts", ["chart"], ["chart/**"]), Area("Word", ["wordprocessing"], ["docx/**"])],
	)
	for key, value in changes.items():
		setattr(base, key, value)
	return base


def statuses(scans: dict[str, FileNames], cfg: Config | None = None) -> dict[str, dict]:
	records = evaluate(cfg or config(), inventory(), scans)
	return {f"{ns['prefix']}:{e['n']}": e for ns in records for e in ns["elements"]}


def test_status_follows_the_role_of_the_files() -> None:
	found = statuses(
		{
			"chart/parse.ts": FileNames({("cx", "series"): 4}, {"numDim": 9, "layoutId": 4}),
			"chart/write.ts": FileNames({("cx", "series"): 2}, {}),
			"chart/model.ts": FileNames({}, {"v": 1}),
		}
	)
	assert found["cx:series"]["s"] == "rw"
	assert found["cx:series"]["at"] == "chart/parse.ts:4"
	assert found["cx:numDim"]["s"] == "ro"
	assert found["cx:v"]["s"] == "seen" and found["cx:v"]["low"]
	assert found["cx:geography"]["s"] == "none" and found["cx:geography"]["at"] == ""


def test_bare_name_counts_only_inside_its_area() -> None:
	found = statuses({"docx/parse.ts": FileNames({}, {"numDim": 1, "tbl": 2})})
	assert found["cx:numDim"]["s"] == "none"
	assert found["w:tbl"]["s"] == "ro"


def test_attribute_needs_the_same_file_as_its_element() -> None:
	found = statuses(
		{
			"chart/parse.ts": FileNames({("cx", "series"): 1, ("r", "id"): 3}, {"hidden": 2}),
			"chart/other.ts": FileNames({}, {"layoutId": 1, "type": 1}),
		}
	)
	# `layoutId` is distinctive (few elements declare it), so another file of the project counts.
	assert found["cx:series"]["ok"] == ["hidden", "layoutId", "r:id"]
	assert found["cx:series"]["far"] == ["layoutId"]
	assert found["cx:numDim"]["miss"] == ["type"]


def test_common_attribute_still_needs_the_element_file() -> None:
	spec = inventory()
	for i in range(20):
		spec["cx"].elements[f"e{i}"] = Element(f"e{i}", {"hidden": set()})
	scans = {
		"chart/parse.ts": FileNames({("cx", "series"): 1}, {}),
		"chart/other.ts": FileNames({}, {"hidden": 1}),
	}
	found = {f"{ns['prefix']}:{e['n']}": e for ns in evaluate(config(), spec, scans) for e in ns["elements"]}
	assert "hidden" in found["cx:series"]["miss"]


def test_bare_name_needs_a_namespace_the_project_handles() -> None:
	# The project spells only the chart namespace: a bare `tbl` is not credited to Word.
	chart_uri = inventory()["cx"].uri
	scans = {
		"docx/parse.ts": FileNames({}, {"tbl": 1}),
		"chart/parse.ts": FileNames({}, {"numDim": 1}, uris={chart_uri}),
	}
	found = statuses(scans)
	assert found["cx:numDim"]["s"] == "ro" and found["w:tbl"]["s"] == "none"
	# Using the prefix anywhere is the same signal.
	scans["docx/other.ts"] = FileNames({("w", "p"): 1}, {})
	assert statuses(scans)["w:tbl"]["s"] == "ro"


def test_markup_in_a_string_is_write_evidence() -> None:
	found = statuses(
		{
			"chart/model.ts": FileNames({("cx", "series"): 1}, {"numDim": 2}, tagged={"cx:series", "numDim"}),
			"chart/parse.ts": FileNames({("cx", "series"): 1}, {}),
		}
	)
	assert found["cx:series"]["s"] == "rw" and found["cx:numDim"]["s"] == "wo"


def test_scanner_reads_markup_uris_and_attribute_marks() -> None:
	prefixes, names = known_names(inventory())
	uri = inventory()["cx"].uri
	source = (
		b"const a = `<cx:series layoutId=\"1\"><numDim/></cx:series>`;\n"
		b"const b = node['@_hidden'];\n"
		b"const d = ':layoutId';\n"
		b"const NS = '" + uri.encode() + b"';\n"
		b"const c = 'cx:geography';"
	)
	found = scan_source(source, "typescript", prefixes, names, False, frozenset({uri}))
	assert found.tagged == {"cx:series", "numDim"}
	assert found.uris == {uri}
	assert "hidden" in found.bare and ("cx", "geography") in found.prefixed
	assert "layoutId" in found.bare


def test_alias_prefix_and_kept_override() -> None:
	cfg = config(aliases={"w": ["wd"]}, kept={"cx:geography"})
	found = statuses({"lib/write.ts": FileNames({("wd", "p"): 1, ("wd", "rsidR"): 1}, {})}, cfg)
	assert found["w:p"]["s"] == "wo" and found["w:p"]["ok"] == ["w:rsidR"]
	assert found["cx:geography"]["s"] == "kept"


def test_bare_name_shared_by_two_namespaces_is_flagged() -> None:
	spec = inventory()
	c = Namespace("c", "http://schemas.openxmlformats.org/drawingml/2006/chart", "Office2007", 2006)
	c.elements = {"series": Element("series"), "legend": Element("legend")}
	spec["c"] = c
	scans = {"chart/parse.ts": FileNames({}, {"series": 1, "legend": 2, "numDim": 3})}
	found = {f"{ns['prefix']}:{e['n']}": e for ns in evaluate(config(), spec, scans) for e in ns["elements"]}
	assert found["c:series"]["low"] and found["cx:series"]["low"]
	assert not found["c:legend"]["low"] and not found["cx:numDim"]["low"]


def test_enum_values_and_api_flag() -> None:
	cfg = config(create=["**/builders/**"])
	found = statuses(
		{
			"chart/parse.ts": FileNames({("cx", "series"): 1}, {"layoutId": 1, "funnel": 2}),
			"pptx/builders/chart-input.ts": FileNames({("cx", "numDim"): 5}, {}),
			"docx/other.ts": FileNames({}, {"treemap": 1}),
			"chart/builders/input.ts": FileNames({}, {"hidden": 1}, {"series"}),
		},
		cfg,
	)
	assert found["cx:series"]["api"] and found["cx:series"]["s"] == "ro"
	assert found["cx:series"]["enum"] == [["layoutId", ["funnel"], ["treemap"], []]]
	assert found["cx:series"]["files"] == 1
	assert found["cx:numDim"]["api"] and found["cx:numDim"]["s"] == "seen"


def test_compare_reports_what_the_second_run_gained() -> None:
	from spec_coverage.compare import compare, text

	def run(scans: dict[str, FileNames]) -> dict:
		records = evaluate(config(create=["**/builders/**"]), inventory(), scans)
		return {"project": "p", "commit": "", "files": len(scans), "offices": ["Office2007", "Office2016"],
			"formats": {"Charts": ["pptx", "docx", "xlsx"], "Word": ["docx"]},
			"summary": summarise(records), "namespaces": records}

	before = run({"chart/parse.ts": FileNames({("cx", "series"): 1}, {})})
	after = run(
		{
			"chart/parse.ts": FileNames({("cx", "series"): 1}, {"layoutId": 1, "funnel": 1}),
			"chart/builders/new.ts": FileNames({("cx", "series"): 1, ("cx", "numDim"): 2}, {"funnel": 3}),
		}
	)
	result = compare(before, after)
	by_name = {c["name"]: c for c in result["changes"]}
	assert by_name["cx:series"]["api"] == [False, True] and by_name["cx:series"]["files"] == 1
	assert by_name["cx:series"]["attributes"] == ["layoutId"]
	assert by_name["cx:series"]["values"] == ["layoutId=funnel"]
	assert by_name["cx:series"]["apiValues"] == ["layoutId=funnel"]
	assert by_name["cx:numDim"]["status"] == ["none", "seen"]
	assert result["total"]["statusUp"] == 1 and result["total"]["apiGained"] == 2
	assert result["cells"]["Charts"]["Office2016"] == [1, 4, 2, 4]
	assert result["overlap"] == {"onlyBefore": 0, "both": 1, "onlyAfter": 1, "neither": 4}
	# Charts belong to every format, Word's own markup only to docx.
	assert result["views"]["all"]["overlap"] == result["overlap"]
	assert result["views"]["pptx"]["after"]["elements"] == 4
	assert result["views"]["docx"]["after"]["elements"] == 6
	assert result["views"]["docx"]["cells"]["Word"]["Office2007"] == [0, 2, 0, 2]
	assert "elements mentioned" in text(result)
	assert compare(after, after)["changes"] == []


def test_default_config_scans_any_library(tmp_path: Path) -> None:
	(tmp_path / "reader.py").write_text("TAG = 'w:tbl'\n")
	(tmp_path / "writer.rs").write_text('fn f() { let _ = "w:tbl"; }\n')
	data = build(None, DEFAULT_SPECS, tmp_path, "lib")
	w = {e["n"]: e["s"] for ns in data["namespaces"] if ns["prefix"] == "w" for e in ns["elements"]}
	assert data["project"] == "lib" and w["tbl"] == "rw"


def test_summary_counts() -> None:
	records = evaluate(config(), inventory(), {"chart/parse.ts": FileNames({("cx", "series"): 1}, {})})
	total = summarise(records)["total"]
	assert (total["elements"], total["found"], total["attributes"]) == (6, 1, 5)
	assert summarise(records)["cells"]["Charts"]["Office2016"]["found"] == 1


def test_bundled_schemas_load() -> None:
	spec = load_inventory(DEFAULT_SPECS)
	assert spec["cx"].year == 2014 and spec["cx"].office == "Office2016"
	assert "chartSpace" in spec["cx"].elements
	assert spec["cx"].elements["series"].attributes.keys() >= {"layoutId", "hidden"}
	assert "treemap" in spec["cx"].elements["series"].attributes["layoutId"]
	assert spec["c"].elements["barDir"].attributes["val"] == {"bar", "col"}
	assert spec["w"].office == "Office2007"
	# Attributes declared on an abstract base type reach the elements derived from it.
	assert spec["a"].elements["defRPr"].attributes.keys() >= {"sz", "b", "lang"}
	assert "sng" in spec["a"].elements["rPr"].attributes["u"]


def test_end_to_end_on_a_small_project(tmp_path: Path) -> None:
	(tmp_path / "src").mkdir()
	(tmp_path / "src" / "parse.ts").write_text("const a = 'cx:chartSpace';\n")
	(tmp_path / "src" / "write.py").write_text("X = '<cx:chartSpace>'\n")
	(tmp_path / "src" / "lib.rs").write_text('fn f() { let _ = "cx:chart"; }\n')
	(tmp_path / "src" / "parse.test.ts").write_text("const a = 'cx:plotArea';\n")
	(tmp_path / "cfg.toml").write_text(
		'[project]\nname = "demo"\nroot = "src"\nexclude = ["**/*.test.ts"]\n'
		'[roles]\nread = ["**/parse*"]\nwrite = ["**/write*"]\n'
	)
	data = build(tmp_path / "cfg.toml", DEFAULT_SPECS)
	cx = {e["n"]: e["s"] for ns in data["namespaces"] if ns["prefix"] == "cx" for e in ns["elements"]}
	assert data["files"] == 3
	assert (cx["chartSpace"], cx["chart"], cx["plotArea"]) == ("rw", "seen", "none")
	html = render(data)
	assert "/*__DATA__*/null" not in html and '"project":"demo"' in html


def test_scan_project_uses_config_filters(tmp_path: Path) -> None:
	(tmp_path / "a.ts").write_text("const a = 'cx:series';")
	(tmp_path / "b.txt").write_text("'cx:numDim'")
	scans = scan_project(Config(root=tmp_path), inventory())
	assert list(scans) == ["a.ts"]


def test_documents_are_checked_against_a_coverage_run(tmp_path: Path) -> None:
	import zipfile

	from spec_coverage.documents import needs, scan_documents

	spec = load_inventory(DEFAULT_SPECS)
	c = spec["c"].uri
	deck = tmp_path / "deck.pptx"
	with zipfile.ZipFile(deck, "w") as package:
		package.writestr(
			"ppt/charts/chart1.xml",
			f'<c:chartSpace xmlns:c="{c}"><c:barChart><c:barDir val="col"/><c:grouping val="stacked"/>'
			f"</c:barChart></c:chartSpace>",
		)
		package.writestr("[Content_Types].xml", '<Types xmlns="http://example.test/ct"><Default/></Types>')
		package.writestr("ppt/evil.xml", '<!DOCTYPE x [<!ENTITY a "b">]><x/>')
	usage = scan_documents([tmp_path], spec)
	assert usage["documents"] == 1 and usage["parts"] == 2
	assert usage["used"]["c:barDir"] == {"count": 1, "attrs": {"val": ["col"]}}
	assert len(usage["outside"]) == 2

	(tmp_path / "src").mkdir()
	(tmp_path / "src" / "write.ts").write_text("const a = `<c:chartSpace><c:barChart><c:barDir val=\"${'col'}\"/>`;")
	result = needs(build(None, DEFAULT_SPECS, tmp_path / "src", "lib"), usage)
	assert result["elements"]["used"] == 4 and result["elements"]["found"] == 3
	assert [m["name"] for m in result["elements"]["missing"]] == ["c:grouping"]
	assert result["elements"]["written"] == 3
	assert result["attributes"]["missing"] == ["c:grouping@val"]
	assert result["values"]["found"] == 1 and result["values"]["missing"] == ["c:grouping@val=stacked"]
