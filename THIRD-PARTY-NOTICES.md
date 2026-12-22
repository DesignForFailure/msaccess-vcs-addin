# Third-party notices

This repository is a fork of the msaccess-vcs-addin project. Its own licence is in
[LICENSE.txt](LICENSE.txt) (ISC permission text; copyright 2012 Brendan Kidwell et al).
The full text of every other licence named here is in [LICENSES/](LICENSES/).

## Prebuilt binaries committed to the repository

These four DLLs are committed as binaries. This fork did not build them, and the
repository does not record which source revision or build recipe produced them.

| File | What it is | Licence as recorded in the repository |
|---|---|---|
| `Hook/Build/MSAccessVCSHook_win32.dll`, `Hook/Build/MSAccessVCSHook_win64.dll` | Export-on-save hook library | LGPL-2.1 per `Hook/README.txt`, which names the source repository [`bclothier/AccessAppHook`](https://github.com/bclothier/AccessAppHook) on GitHub (the repository exists and GitHub detects its licence as LGPL-2.1; its DLL builds cannot yet be traced to a commit). The README does not say "only" or "or later"; [LICENSES/LGPL-2.1-only.txt](LICENSES/LGPL-2.1-only.txt) is the text. |
| `Ribbon/Build/MSAccessVCSLib_win32.dll`, `Ribbon/Build/MSAccessVCSLib_win64.dll` | Ribbon COM add-in built with twinBASIC from `Ribbon/` | MIT per the project setting in `Ribbon/Source/Settings`; no copyright holder is recorded. Text: [LICENSES/MIT.txt](LICENSES/MIT.txt). |

LGPL-2.1 source offer: the corresponding source of the hook library is the
repository named above. Open question for the owner or upstream: the exact source
commit of each DLL and a reproducible build. Until that is known, the binaries cannot
be traced to a build, and anyone who needs a verified binary should build it from
source themselves.

## Source code included in the add-in

| Component | Where | Licence |
|---|---|---|
| VBA-JSON v2.3.1, (c) Tim Hall, <https://github.com/VBA-tools/VBA-JSON> | `Version Control.accda.src/modules/Lib/modJsonConverter.bas`, `Ribbon/Source/Sources/JsonConverter.twin` | MIT ([LICENSES/MIT.txt](LICENSES/MIT.txt)); the files name MIT in the header but did not reproduce the permission text, which is given here by reference to that file. Copyright line: Tim Hall. |
| JSONLib (vba-json), Copyright (c) 2013 Ryo Yokoyama | same two files, which are based on it | BSD-3-Clause; the full text is reproduced in the file header and in [LICENSES/BSD-3-Clause.txt](LICENSES/BSD-3-Clause.txt). |

## Files of unrecorded origin

The Microsoft Office theme files (`*.thmx`) and a few images and templates used as test
fixtures or templates came without a recorded author or licence. They are marked
`LicenseRef-Provenance-Unrecorded` in [REUSE.toml](REUSE.toml). Their terms are unknown.
