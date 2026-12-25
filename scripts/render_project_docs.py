#!/usr/bin/env python3
"""Deterministically render reviewed repository documents from a single manifest."""
import argparse
import json
import os
import re
import sys
import tempfile
from pathlib import Path, PurePosixPath

KEY = re.compile(r"[A-Za-z][A-Za-z0-9_.-]*\Z")
TOKEN = re.compile(r"(?<!\$)\{\{([A-Za-z][A-Za-z0-9_.-]*)\}\}")
PATH = re.compile(r"[A-Za-z0-9_.-]+(?:/[A-Za-z0-9_.-]+)*\Z")


def unique_object(items):
    result = {}
    for key, value in items:
        if key in result:
            raise ValueError(f"duplicate JSON key: {key}")
        result[key] = value
    return result


def safe_path(root, raw):
    if not isinstance(raw, str) or not PATH.fullmatch(raw):
        raise ValueError(f"invalid relative path {raw!r}")
    parts = PurePosixPath(raw).parts
    if any(p in (".", "..") for p in raw.split("/")):
        raise ValueError(f"unsafe path {raw!r}")
    path = root
    for part in parts:
        path = path / part
        if path.is_symlink():
            raise ValueError(f"symlink not allowed: {raw}")
    if not path.resolve().is_relative_to(root):
        raise ValueError(f"path escapes repository: {raw}")
    return path


def output_allowed(path):
    return bool(
        re.fullmatch(r"README(?:[._-][A-Za-z0-9_.-]+)?\.md", path)
        or (path.startswith("docs/generated/") and path.endswith(".md"))
        or path == "hf-space/README.md"
        or re.fullmatch(r"hf-models/[A-Za-z0-9_.-]+/README\.md", path)
    )


def read_utf8(path):
    return path.read_bytes().decode("utf-8")


def prepare(root):
    manifest = safe_path(root, "docs/project-docs.json")
    config = json.loads(read_utf8(manifest), object_pairs_hook=unique_object)
    if not isinstance(config, dict) or config.get("schema") != 1 or set(config) != {"schema", "values", "outputs"}:
        raise ValueError("expected manifest schema 1 with values and outputs")
    values = config["values"]
    if not isinstance(values, dict) or any(not KEY.fullmatch(k) or not isinstance(v, str) for k, v in values.items()):
        raise ValueError("values must be a string-keyed object of string values")
    outputs = config["outputs"]
    if not isinstance(outputs, list) or not outputs:
        raise ValueError("outputs must be a nonempty list")
    result = {}
    for entry in outputs:
        if not isinstance(entry, dict) or set(entry) != {"template", "output"}:
            raise ValueError("each output must specify template and output")
        template, destination = entry["template"], entry["output"]
        if not isinstance(template, str) or not template.startswith("docs/readme-templates/") or not template.endswith(".md.in"):
            raise ValueError(f"invalid template path: {template!r}")
        if not isinstance(destination, str) or not output_allowed(destination):
            raise ValueError(f"output outside generated document namespace: {destination!r}")
        source = safe_path(root, template)
        target = safe_path(root, destination)
        if destination in result:
            raise ValueError(f"duplicate output: {destination}")

        def substitute(match):
            key = match.group(1)
            if key not in values:
                raise ValueError(f"{template}: unknown placeholder {{{{{key}}}}}")
            return values[key]

        rendered = TOKEN.sub(substitute, read_utf8(source)).encode("utf-8")
        result[destination] = (target, rendered)
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    group = parser.add_mutually_exclusive_group()
    group.add_argument("--check", action="store_true", help="fail if a generated file is missing or differs; do not write")
    group.add_argument("--list-outputs", action="store_true", help="print approved output paths, one per line")
    args = parser.parse_args()
    root = Path(__file__).resolve().parent.parent
    try:
        docs = prepare(root)
        if args.list_outputs:
            print("\n".join(docs))
            return 0
        stale = []
        for name, (target, rendered) in docs.items():
            if target.is_file() and target.read_bytes() == rendered:
                continue
            stale.append(name)
            if not args.check:
                # Recheck paths at write time; no creation outside the approved namespace.
                safe_path(root, name)
                target.parent.mkdir(parents=True, exist_ok=True)
                # Replace rather than truncate so a hard-linked file cannot
                # modify material outside this output's path.
                fd, temporary = tempfile.mkstemp(prefix=".render-doc-", dir=target.parent)
                try:
                    with os.fdopen(fd, "wb") as stream:
                        stream.write(rendered)
                    os.chmod(temporary, 0o644)
                    safe_path(root, name)
                    os.replace(temporary, target)
                finally:
                    if os.path.exists(temporary):
                        os.unlink(temporary)
        if args.check and stale:
            print("Generated documents are out of date:", *stale, sep="\n", file=sys.stderr)
            return 1
        print(f"{'Checked' if args.check else 'Rendered'} {len(docs)} document(s); {len(stale)} changed")
        return 0
    except (ValueError, OSError, TypeError) as exc:
        print(f"Document generation failed: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
