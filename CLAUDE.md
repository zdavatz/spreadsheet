# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

Ruby gem for reading and writing Microsoft Excel XLS files (BIFF5/BIFF8 binary format). Does **not** support XLSX. Runtime dependencies: `ruby-ole`, `logger`, `bigdecimal`.

## Common Commands

```bash
# Install dependencies
bundle install

# Run tests
bundle exec ruby test/suite.rb

# Lint (StandardRB)
bundle exec rake standard

# Auto-fix lint issues
bundle exec standardrb --fix

# Build gem
bundle exec rake build
```

`test/suite.rb` recursively requires every `*.rb` under `test/` (and starts SimpleCov). Each test file also adds `lib/` to the load path itself, so a single file or test can be run directly:

```bash
bundle exec ruby test/excel/row.rb               # one file
bundle exec ruby test/excel/row.rb -n test_date  # one test (Test::Unit name filter; also accepts /regex/)
```

## Architecture

**Three-tier data model**: `Workbook` → `Worksheet` → `Row`

- **`lib/spreadsheet.rb`** — Entry point. `Spreadsheet.open(path)` reads a file, `Spreadsheet.writer(path)` creates a writer. Global `client_encoding` setting (default UTF-8).
- **`lib/spreadsheet/workbook.rb`** — Container for worksheets, formats, fonts, and color palette.
- **`lib/spreadsheet/worksheet.rb`** — Container for rows/columns. Includes `Enumerable`. Access cells via `worksheet[row][col]` or `worksheet.cell(row, col)`.
- **`lib/spreadsheet/row.rb`** — Extends `Array`. Each cell is an element. Tracks per-cell formats and notifies its worksheet of changes via `updater` DSL.
- **`lib/spreadsheet/format.rb`** / **`font.rb`** — Cell styling (borders, colors, alignment, fonts). Attributes defined via the `Datatypes` metaprogramming DSL (`boolean`, `enum`, `colors` macros in `datatypes.rb`).

**Excel binary layer** (`lib/spreadsheet/excel/`):

- `reader.rb` + `reader/biff8.rb` / `biff5.rb` — Binary XLS parser. Decodes opcodes, RK values, Shared String Table (SST), codepages.
- `writer/workbook.rb` + `writer/worksheet.rb` + `writer/biff8.rb` — Binary XLS generator (BIFF8 only; BIFF5 files can be read but are always written as BIFF8). `writer/n_worksheet.rb` is not required anywhere.
- `internals/biff8.rb` / `biff5.rb` — Opcode constants and record definitions.
- `Excel::Row` overrides `Row#[]` to convert Excel date serial numbers to Ruby `Date`/`DateTime`.

**Reading and modifying opened files** (behaviour that spans reader, `Excel::Worksheet` and writer):

- Rows are read lazily. `read_worksheet` only records each row's address (`row_addresses`); `Excel::Worksheet#row` reads a row on first access. Methods that renumber rows (`insert_row`, `delete_row`, `<<`) first call `load_rows`, which reads everything and clears the addresses.
- A row block in the file ends with a DBCELL record (`0x00D7`); `read_row` stops there.
- Saving: an unchanged workbook (`workbook.changes` empty) is copied byte for byte; any change makes the writer rewrite the whole workbook from the in-memory model, so anything the reader skips (e.g. embedded charts) is dropped on save.
- `Excel::Writer::Workbook#write` checks the XLS limits (65,536 rows, 256 columns) of new and changed sheets and raises `RangeError` before the destination is opened.
- The writer stores empty-string cells (`""`) as blank cells, so they read back as `nil`.

When comparing a sheet before and after a save, compare rows by index (`sheet.row(i)` for `i` in `0...dimensions[1]`), not by position in `each`: `Worksheet#each` starts at `dimensions[0]` (the first used row), so writing to a previously empty row above the data (e.g. `sheet[0, 0] = ...`) shifts every position by one.

**Legacy**: `lib/parseexcel/` provides backward compatibility with the old ParseExcel API.

## Testing

- Framework: **Test::Unit** (not RSpec)
- Test files in `test/` mirror the lib structure
- `test/integration.rb` is the main integration test suite (~1800 lines)
- Test data (sample XLS files) in `test/data/`
- SimpleCov enabled for coverage (requires >= 0.22 for Ruby 3.3+ compatibility)

## Code Style

- **StandardRB** — configured via `.standard.yml` (ignores `bin/`, `pkg/`, `vendor/`). Run `bundle exec rake standard` to check.
- Ruby 2.6+ minimum (uses `[x..]` syntax). Ruby 3.3.0 in `.ruby-version`.
- CI tests against Ruby 2.6 through 3.4, JRuby, and ruby-head (JRuby/head failures are non-blocking). CI does **not** run StandardRB, so run `bundle exec rake standard` locally before committing or releasing.

## Releases

Version lives in `lib/spreadsheet/version.rb`; changelog entries go at the top of `History.md` (`### X.Y.Z DD.MM.YYYY`, author, bullets; note user-visible behaviour changes). The gem packages only `bin/`, `lib/` and `*.txt`; the test files are not included.

Release steps: tests and StandardRB pass → bump version + `History.md` → commit `Bump version to X.Y.Z` → tag `vX.Y.Z` → push commit and tag to GitHub (zdavatz/spreadsheet) → `gem build spreadsheet.gemspec` → `gem push spreadsheet-X.Y.Z.gem --otp <code>`. The RubyGems account has MFA, so every push needs a fresh one-time code from the maintainer. The tag must point at exactly the code that was pushed to RubyGems.
