# Changelog

All notable changes to this project are documented in this file.
The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

## [Unreleased]

## [0.3.0] - 2026-12-28

### Added
- Database paths with the extension .accda (Access add-in files) are accepted by all tools.
- `aclib_find` also searches the recipes of the catalog (`_codelib/recipes`, title, English and German
  keywords, imports) and returns matching recipes before the modules; the best recipe comes with its text
  if at least two search words (one for a one-word query) are whole words of its title or keywords.
- MCP tool `aclib_read`: read a file listed in the catalog (recipe, test, example, module) from the same
  source as `aclib_find`, without file access of the client. Modules are returned as documentation extract
  by default (header, public members with their comments, enums); `content="code"` returns the complete
  source.
- `aclib_read` parameters `members` (code of single procedures with their comment block, also private
  ones; unknown names are reported with the member names of the file) and `search` (lines of one VBA file
  matching a regular expression, with line number and enclosing procedure).
- `aclib_find` searches and returns the summaries of public members (catalog format version 2); catalogs
  in the previous format keep working.

### Changed
- Skill `aclib-import`: recipes in discovery and usage (recipe, then examples/tests, then module
  documentation via `aclib_read`); ACLib modules are used as they are, a bug or a missing feature of
  general use is fixed in the module (after describing it to the user) instead of building code around it,
  and the change is sent back to the CodeLib.

## [0.2.0] - 2026-11-18

### Added
- MCP tool `aclib_find`: search the module catalog by keywords and return only the matching modules
  (path, description, dependencies, variants, tests/examples, public members) instead of reading the whole
  catalog. Search words are OR-combined and ranked by matched words; without a match (or with
  `overview=true`) a compact list of all modules is returned so that the caller can choose by meaning.
- Server instructions and tool descriptions point to the skill `aclib-import`, to catalog-only file paths
  and to approval before `aclib_import` / `aclib_compile`.
- Skill `aclib-import`: find suitable modules for a task in the ACLib catalog
  (`_codelib/catalog/catalog.md` / `catalog.json`, local repository or GitHub) before resolving the import.
- Skill `aclib-import`: read the tests and examples listed in the catalog as usage reference when it is
  unclear how a module is meant to be used (no import required).

## [0.1.0] - 2026-10-12

### Added
- MCP tools `aclib_get_version`, `aclib_get_config`, `aclib_list_installed`, `aclib_resolve`,
  `aclib_import` and `aclib_compile` for the ACLib Import Wizard automation API.
- Reuse of a running Access instance with the target database; otherwise an own hidden instance that is
  closed after each call.
- Serialized calls on one COM thread and a named mutex per database (no parallel changes).
- Detection of modal Access dialogs, reported after `ACLIB_DIALOG_TIMEOUT` (never answered automatically).
- Configuration via `ACLIB_ADDIN_PATH`, `ACLIB_CALL_TIMEOUT` and `ACLIB_DIALOG_TIMEOUT`.
- Skill `skills/aclib-import` for agents.
- Requires ACLib Import Wizard 1.5.0 or later (automation API 1).
