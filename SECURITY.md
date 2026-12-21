# Security

This repository is a fork. It publishes no releases and no installable add-in
(`.accda`); obtain the add-in from the upstream project's releases or build it
from the source here.

## Reporting a problem

- A problem in this fork's own changes (the files in `Standalone/`, `REUSE.toml`,
  and this documentation): open a private vulnerability report on this repository if
  that option is enabled, otherwise open an issue that does not include the
  sensitive details and ask for a private channel.
- A problem in the upstream add-in itself: report it to the upstream project, not here.

## Things to know before using the source

- A source folder is code. Importing it (`BuildFromSource`, `MergeFromSource`,
  `ImportObject`, or the add-in's build) loads VBA modules, form code, macros and
  queries into a database. Only import source you trust.
- Exported source files can contain data from your database. See the
  "Connection strings" note in `Standalone/README.md`.
- The Standalone modules have not been compiled or run by this fork's maintainer on
  every Access version; compile them (Debug > Compile) and try them on a copy first.
