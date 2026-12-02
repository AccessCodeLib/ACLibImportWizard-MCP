---
name: aclib-import
description: Find, choose and import AccessCodeLib (ACLib) modules for a Microsoft Access database via the aclib-import MCP server. Load this skill as soon as ACLib might help with a task (e.g. filter or search forms, dynamic SQL criteria, text and collection helpers) - before planning the solution, choosing modules or asking the user which modules to use. ACLib recipes show which modules to combine for a task and how the authors mean them to be used; start with them. Also use it to import or update modules, read module documentation, tests or examples, and list installed modules.
---

# ACLib import via the aclib-import MCP server

Imports modules from the AccessCodeLib (local repository or GitHub) into an Access database,
including `<use>` dependencies, `<ref>` references and the license module, without the wizard UI.
Only the tools of the `aclib-import` MCP server are used.

## Prerequisites
- MCP server `aclib-import` is connected (tools `aclib_*`).
- ACLib Import Wizard with automation API is installed (`aclib_get_version` returns `api >= 1`).
- Add-in **and** target database are in trusted locations. Otherwise a security prompt blocks the
  call or code is disabled.
- `database_path` is the full path of the target `.accdb`/`.accda`/`.mdb`.

## Tools

| Tool | Parameters | Writes |
|---|---|---|
| `aclib_get_version` | `database_path` | no |
| `aclib_get_config` | `database_path`, `source?`, `repo?` | no |
| `aclib_find` | `database_path`, `query`, `source?`, `repo?`, `limit?`, `overview?` | no |
| `aclib_read` | `database_path`, `path`, `content?`, `members?`, `search?`, `source?`, `repo?` | no |
| `aclib_list_installed` | `database_path` | no |
| `aclib_resolve` | `database_path`, `files[]`, `mode?`, `tests?`, `examples?`, `source?`, `repo?` | no |
| `aclib_import` | same as `aclib_resolve` | yes (may overwrite) |
| `aclib_compile` | `database_path` | yes (compiles and saves all modules) |

- `files`: repository paths, e.g. `["data/SqlTools.cls", "text/StringCollection.cls"]`.
- `mode`: `missing` (default: only modules not yet in the database), `all` (also overwrite existing
  dependencies), `selected` (only the given files, no dependencies).
- `tests`, `examples`: also import test/example modules (default `false`).
- `source`: `config` (default: local repository if configured, otherwise GitHub), `local`, `github`.
- `repo`: GitHub repository `owner/name[@branch]` (implies `source=github`, default
  `AccessCodeLib/AccessCodeLib@master`); not combinable with `source=local`.

## Catalog (finding modules)
The repository contains a generated module catalog built from the `<codelib>` header blocks:
- `_codelib/catalog/catalog.md`: recipes, then one line per module, grouped by folder: path, kind, `[P]`
  (predeclared class), description, `uses` (direct dependencies), `same object name as` (variants).
  Small enough to read completely.
- `_codelib/catalog/catalog.json`: details per module: `path`, `name`, `kind`, `description`,
  `descriptionSource` (`tag`/`header`/`none`), `predeclaredId`, `uses`, `usesTransitive`, `usedBy`,
  `replaces`, `sameObjectName`, `references`, `tests`, `examples`, `executes`, `publicMembers`
  (`signature`, `summary`); `recipes` (`path`, `title`, `keywords`, `imports`, `files`).
  Large file: never read it completely; use `aclib_find`.

Recipes (`_codelib/recipes/*.md`) are short task-oriented guides from the ACLib authors: which modules to
import for a task, usage code, notes. They show how the modules are meant to be used together, e.g. a
search form with filter controls or sorting a continuous form.

Searching (saves tokens): call `aclib_find` with several English synonyms of the task (the catalog is
English and the match is literal text, not meaning; e.g. a "Suchformular" is `search filter criteria form`;
recipe keywords are also German). Any word may match, entries with more matching words rank higher. It
returns matching recipes first (path, title, modules to import; the best one with its text) and then the
matching modules with `uses`, `sameObjectName`, `tests`, `examples` and the matching `publicMembers`. If
nothing matches (or with `overview=true`) it returns a compact list of all recipes and modules: choose by
meaning from it. Never conclude that no suitable module exists from one unsuccessful search.

Catalog location (from `aclib_get_config`):
- `localRepositoryPath` set: read `<localRepositoryPath>/_codelib/catalog/catalog.md` and `catalog.json`.
- Otherwise GitHub raw:
  `https://raw.githubusercontent.com/<owner>/<repo>/<branch>/_codelib/catalog/catalog.md`
  (and `catalog.json`) with the values of `github{owner,repo,branch}`.
- No catalog found (e.g. older branch, HTTP 404): say so and ask the user for the module path.
  Do not guess paths.

Selecting modules:
- Match the task against description, path and module name; check `publicMembers` of the candidates
  to confirm that they provide the required functionality.
- Prefer modules with `descriptionSource: tag`; header-only descriptions can be vague, check the members.
- Variants (`sameObjectName`, e.g. `text/StringTools.cls` / `text/StringTools.bas`,
  `form/filter/FilterControl.cls` / `form/filter/FilterControl_DotNetLib.cls`) cannot be imported together.
  Choose one according to the use case in the description (e.g. `_DotNetLib` only with the ACLib DotNetLib);
  if unclear, ask the user. Check `aclib_list_installed` for an installed variant before proposing another.
- `replaces` shows which module supersedes another (e.g. `data/SqlTools.cls` replaces `data/SqlTools.bas`).
- Examples live in `_examples/` and are not listed as modules; tell the user about the `examples` of a
  candidate (importable with `examples=true`).
- Request only the main module(s); dependencies are added by `aclib_resolve`.
- If the catalog contains nothing suitable, say so. Do not invent modules or paths.

## Using a module
- Recipes, examples and tests describe how a module is meant to be used. Start with the recipe found by
  `aclib_find`, then the examples or tests of the module in question (`aclib_read`; the paths are listed
  per module in `tests`/`examples` and per recipe in `files`). Reading does not require an import.
- For details of a module read its documentation (`aclib_read`, default: header, public members with
  their comments, enums).
- For implementation details or a change of a module read its code with `aclib_read`: `members` returns
  single procedures (comment block and body, also private ones), `search` the matching lines of one file
  with line number and enclosing procedure, `content="code"` the complete file.
  ACLib modules are tested; reviewing other modules or the dependencies is not needed to use them.
- `aclib_read` reads from the same source as `aclib_find` (no file access of the client needed) and only
  files listed in the catalog.
- If neither covers the intended use, say so; do not guess the behaviour.

## Workflow
0. **Discover (only if the user did not name the file paths):** search the catalog (`aclib_find`, see Catalog), then
   show the user a matching recipe (title, modules to import) and a table of candidates: file, description,
   relevant public members, dependencies (`usesTransitive`), tests/examples. Recommend one with a short
   reason and wait for the user's choice. Mark candidates that are already installed (step 2).
1. **Check API:** `aclib_get_version`. On error: stop, see Troubleshooting.
2. **Installed modules:** `aclib_list_installed`. Do not propose installed modules again as new imports.
3. **Plan (read only):** `aclib_resolve` with the requested files and options.
   Show the user a table: name, file, action, dependencies, references (status), tests/examples,
   plus `missing` and `executes`. Point out `overwrite`, `replaced`, `missing` and reference changes.
   For every `overwrite`, add the reminder about local edits (see Rules).
4. **After approval:** `aclib_import` with the same arguments as `aclib_resolve`.
   Report `files` (action per file), `missing`, `references.added/removed`, `executes`, `messages`.
5. **Compile (after approval):** `aclib_compile`. On `compiled: false`: stop and ask the user to compile
   in the VBA editor (Debug > Compile) and send the error line.
6. **Summary:** which modules were imported/overwritten, reference changes, compile result.

## Rules
- Each writing call (`aclib_import`, `aclib_compile`) only after user approval.
- `mode=all` / `mode=selected` and actions `overwrite` only after explicit confirmation.
- `tests=true` imports AccUnit test classes; they need the AccUnit test environment in the database,
  otherwise the project will not compile (the dependency is not listed in `references`). Ask the user
  whether AccUnit is set up before importing tests.
- ACLib modules are used as they are. If a module has a bug or lacks something of general use (not
  project-specific), fix or extend the module instead of building code around it: describe the change
  to the user first, keep it small and in the style of the module. Project-specific code stays in the
  project.
- A changed ACLib module has to be sent back to the CodeLib by exporting it with the ACLib Import
  Wizard (this skill and the MCP server do not export); otherwise the change is lost on the next
  `overwrite`.
- Before an import with the action `overwrite` (also `mode=all`), point out that edits of the module in the
  project would be replaced and ask the user to send them back to the CodeLib first, or to confirm that
  nothing needs to be kept.
- `Option Compare Database` in ACLib modules stays as it is.
- Tool error -> stop and report the message; no workarounds, do not retry blindly.
- Missing dependencies (`missing` with `requiredBy`) are skipped by the import -> report them,
  the project will probably not compile.
- Never run `aclib_import` / `aclib_compile` while other tools or the user change the same database.
- Take `files` paths only from the catalog (`aclib_find` / `catalog.md`) or from the user, never guessed.
  Do not claim that there is no way to find modules: the catalog and `aclib_find` exist.
- If the catalog was read from another source than the import uses (e.g. local catalog, import from GitHub
  `master`), tell the user: a module may differ or be missing there; `aclib_resolve` reports it in `missing`.

## Behaviour of the server
- If the database is open in a running Access instance (e.g. the user's window), the server uses that
  instance and leaves it open. Otherwise it starts its own hidden instance and closes it after the call.
- All calls run one after another; calls on the same database never run in parallel.
- Dialogs of Access are never answered automatically. If a dialog stays open longer than
  `ACLIB_DIALOG_TIMEOUT` (default 20 s), the call fails with the dialog title/text and a hint.

## Troubleshooting
- **"blocked by a dialog" with "Speichern unter" / "Save As" (module name):** the VBA project does not
  compile, so saving the imported modules fails and Access asks per module. Ask the user to close the
  dialogs in Access (they appear where Access was last shown, possibly on another monitor), then run
  `aclib_compile` and fix the compile error. Do not call the import again before that.
- **"blocked by a dialog" with a security notice:** add-in or database not in a trusted location.
- **"still running or blocked":** a previous call has not finished (usually an open dialog). Ask the user
  to close it, then retry.
- **"opened by another process":** the database is open in a process the server cannot attach to.
  Ask the user to close it.
- **"in use by another aclib-import-mcp process":** another session works on the database; wait.
- **Timeout (`ACLIB_CALL_TIMEOUT`, default 120 s):** e.g. slow GitHub downloads; ask the user to raise
  the value in the MCP server configuration.
- **API error (`ok:false`):** report number, source and description.

## Result fields (API)
- `aclib_get_version`: `version`, `api`.
- `aclib_get_config`: `source`, `repository`, `localRepositoryPath`, `privateRepositoryPath`,
  `github{owner,repo,branch}`, `hasGitHubToken`, `importTestsDefault`.
- `aclib_find`: `catalog`, `recipes[{path,kind="recipe",title,imports,text?,textError?}]` (only if a recipe matches;
  `text` for the best one), `total`, `shown`, `modules[{path,kind,description,descriptionSource,
  predeclaredId?,uses?,replaces?,sameObjectName?,tests?,examples?,publicMembers[{signature,summary?}],
  publicMembersTruncated?}]`, optional `overview[]`, `note`.
- `aclib_read`: `path`, `content` (`doc` = documentation extract of a module, `full` = complete file,
  `members`/`search`/`members+search`), `source`, `text` (doc/full); with `members`:
  `members[{name,kind,line,text}]`, `notFound[]` and `availableMembers[]` for unknown names; with `search`:
  `matches[{line,text,member?}]`.
- `aclib_list_installed`: `database`, `modules[{name,type,file}]`.
- `aclib_resolve` file entry: `name`, `file`, `requestedPath`, `type` (module/class/form/report/package),
  `exists`, `action`, `description`, `license`, `replaces`, `dependencies`,
  `references[{name,guid,major,minor,status}]` (status `present`/`add`/`update`), `tests`, `examples`,
  `executes`; plus `missing[]`, `executes[]`.
- `aclib_import`: `files[{name,file,type,action}]`, `missing[]`, `references{added,removed}`,
  `executes[]`, `messages[]`.
- `aclib_compile`: `compiled`, optional `message`.
- Actions: `import` (new), `skip` (exists, mode=missing), `overwrite`, `replaced` (superseded via
  `<replace>`), `none` (package).
- `missing` entry: `file`, `requiredBy` (null = selected file), `message`. `aclib_import` stops before
  importing if a selected file is missing.
