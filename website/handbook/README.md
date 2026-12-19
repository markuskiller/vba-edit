# Frozen 0.5.1 documentation

This branch is based on the 0.5.1 code on main (55cbed0a); no code, package,
or release tags have been changed. The English handbook was extracted from
`website/versions/0.5.1/` on dev (5e138a7); the Swiss Standard German
translation matches this frozen edition, including its known limitations.
Both languages share the same page names and explicit link targets.

Read the Docs uses this branch as the 0.5.1 version in the English project
`vba-edit` and the attached German project `vba-edit-de`.
Set the default version to 0.5.1 until 0.6.0 has been published and verified
in both languages. Leave this branch activated after that release. The
historic release tag v0.5.1 has no RTD configuration; do not move it.

The build uses the checked-in MyST pages, not a live checkout of dev or main.
To reproduce both builds (Python with the requirements installed):

```sh
python -m pip install -r website/handbook/requirements.txt
READTHEDOCS_LANGUAGE=en READTHEDOCS_VERSION=0.5.1 READTHEDOCS_OUTPUT="$PWD/build/rtd-en" python website/handbook/build_rtd.py
READTHEDOCS_LANGUAGE=de READTHEDOCS_VERSION=0.5.1 READTHEDOCS_OUTPUT="$PWD/build/rtd-de" python website/handbook/build_rtd.py
```

Both builds treat Sphinx warnings as errors and verify local links, page parity,
language links and Swiss spelling. Read the Docs supplies its native version
selector.
