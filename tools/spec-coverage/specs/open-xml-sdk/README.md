# Open XML SDK schema data

A verbatim copy of `data/namespaces.json` and `data/schemas/*.json` from
[dotnet/Open-XML-SDK](https://github.com/dotnet/Open-XML-SDK), at the commit named in `REF`.
MIT licensed, see `LICENSE`. The files describe every element and attribute of ECMA-376 and of
the Microsoft Office extensions, with the Office version that introduced each namespace.

Do not edit these files. Refresh them with `uv run python -m spec_coverage fetch --ref <commit>`.
