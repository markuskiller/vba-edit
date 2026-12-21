"""Validate the Read the Docs source ref independently of its public URL alias."""

import re


def resolve_edition(ref: str, project_version: str) -> str:
    if ref == "dev":
        return "dev"
    if ref == "prerelease":
        if re.fullmatch(r"\d+\.\d+\.\d+(?:a|b|rc)\d+", project_version):
            return project_version
        raise ValueError(f"Expected a pre-release package version, got {project_version!r}")
    if tag := re.fullmatch(r"v?(\d+\.\d+\.\d+(?:(?:a|b|rc)\d+)?)", ref):
        return tag[1]
    raise ValueError(f"Unrecognised documentation source ref: {ref!r}")
