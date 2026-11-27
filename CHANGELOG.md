# Changelog

All notable changes to this project are documented here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project uses
[Semantic Versioning](https://semver.org/).

## [1.0.0] - 2026-11-26

First public release.

### Added
- Search a list of tags across every sheet of one or more very large `.xlsx` workbooks (streamed, so multi-GB files do not have to fit in RAM).
- Base tags (e.g. `11FC001`) are expanded to their `.PV`, `.SV`, `.MV` and `.MODE` siblings.
- Choose which found tags to extract (all, or by name / partial name), with Remove / Restore.
- Extract to one Excel workbook (one column per tag), optionally limited to a time range; repeated timestamps go to `Dup N - <tag>` sheets.
- Merge several workbooks into one search/extraction; numbers stored as text are converted to numbers.
- Live view of progress, problems and notes; search report and extraction summary workbooks.

### Changed (from the development version)
- `--port` / `--no-browser` options; a packaged Windows build can open its file dialogs.
- Added the missing sample workbook used by the three-way overlap test.

