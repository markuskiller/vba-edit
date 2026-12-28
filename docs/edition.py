"""Validate the Read the Docs source ref independently of its public URL alias."""

import re


def resolve_edition(ref: str, alias: str) -> str:
    if alias == "latest" and ref == "dev":
        return "dev"
    if alias == "stable" and re.fullmatch(r"v\d+\.\d+\.\d+", ref):
        return ref[1:]
    raise ValueError(f"Unexpected documentation source {ref!r} for {alias!r}")
