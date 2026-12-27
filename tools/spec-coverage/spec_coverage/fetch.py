"""Download the machine-readable OOXML schema data of the Open XML SDK (MIT).

The data is one JSON file per namespace under `data/schemas/` plus `data/namespaces.json`
(prefix, URI, the Office version that introduced the namespace). The commit is pinned so a
report is reproducible; pass `--ref` to move it deliberately.
"""

from __future__ import annotations

import json
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

REPO = "dotnet/Open-XML-SDK"
PINNED_REF = "431ab05cf160248cc3885a4a766026d4f8243792"
USER_AGENT = "spec-coverage"


def _get(url: str) -> bytes:
	request = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
	with urllib.request.urlopen(request, timeout=60) as response:
		return response.read()


def fetch_schemas(target: Path, ref: str = PINNED_REF) -> int:
	"""Download the schema data into `target`; returns the number of schema files."""
	stamp = target / "REF"
	if stamp.exists() and stamp.read_text().strip() == ref:
		return len(list((target / "schemas").glob("*.json")))

	tree = json.loads(_get(f"https://api.github.com/repos/{REPO}/git/trees/{ref}?recursive=1"))
	if tree.get("truncated"):
		raise RuntimeError("GitHub returned a truncated tree; cannot list the schema files")
	wanted = [
		entry["path"]
		for entry in tree["tree"]
		if entry["type"] == "blob"
		and (entry["path"] == "data/namespaces.json" or entry["path"].startswith("data/schemas/"))
		and entry["path"].endswith(".json")
	]
	(target / "schemas").mkdir(parents=True, exist_ok=True)

	def download(path: str) -> None:
		data = _get(f"https://raw.githubusercontent.com/{REPO}/{ref}/{path}")
		json.loads(data)  # refuse anything that is not JSON
		(target / path.removeprefix("data/")).write_bytes(data)

	with ThreadPoolExecutor(max_workers=8) as pool:
		list(pool.map(download, wanted))
	stamp.write_text(ref + "\n")
	return len(wanted) - 1
