"""Validate the Read the Docs source ref independently of its public URL alias."""

import re


def is_prerelease(edition: str) -> bool:
    return bool(re.fullmatch(r"[0-9]+\.[0-9]+\.[0-9]+(?:a|b|rc)[0-9]+", edition))


def resolve_edition(ref: str, alias: str) -> str:
    if alias == "latest" and ref.startswith("v") and is_prerelease(ref[1:]):
        return ref[1:]
    if alias in ("stable", ref) and re.fullmatch(r"v[0-9]+\.[0-9]+\.[0-9]+", ref):
        return ref[1:]
    raise ValueError(f"Unexpected documentation source {ref!r} for {alias!r}")
