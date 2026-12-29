# Changelog

## 1.4.1 - 2026-12-29

### Changed
- Updated DocumentFormat.OpenXml to 3.5.1.

## 1.4.0 - 2026-02-03
### Added
- No functionality added

### Changed
- Upgraded Demo and Test projects to .NET 10.0
- Removed the PR pipeline's trigger (previously master).
- Added all existing pipeline and documentation files to `Solution Items/`
- Upgrade all nuget packages to their latest versions.
- Replaced `xunit` with `xunit.v3` in the Test project.

### Fixed
- No functionality fixed

## 1.3.0 - 2025-12-09
### Added
- Added ability to merge cells.
- Added ability to align text within a cell.
- Added ability to hide columns.

### Changed
- No functionality changed

### Fixed
- No functionality fixed

## 1.2.5 - 2025-07-09
### Added
- No functionality added

### Changed
- No functionality changed

### Fixed
- Boolean string parsing error

## 1.2.4 - 2025-06-25
### Added
- No functionality added

### Changed
- No functionality changed

### Fixed
- Negative integer parsing error (introduced in 1.2.3)

## 1.2.3 - 2025-06-24
### Added
- No functionality added

### Changed
- No functionality changed

### Fixed
- Floating point error when parsing a spreadsheet containing decimals

## 1.2.2 - 2024-10-29
### Added
- No functionality added

### Changed
- No functionality changed

### Fixed
- NullReference exception when uploading Spreadsheet with colour filled cells

## 1.2.1 - 2024-09-30
### Added
- No functionality added

### Changed
- No functionality changed

### Fixed
- Sequence Containing No Matching Elements error thrown when parsing Spreadsheet with Columns but no Rows

## 1.2.0 - 2024-07-25
### Added
- No new functionality added

### Changed
- Open-sourced the library under the MIT license

### Fixed
- No bug fixes

## 1.1.22077 - 2023-07-26
### Added
- Added optional parameter for ignoring specified sheets when importing

### Changed
- No functionality changed

### Fixed
- No bug fixes
