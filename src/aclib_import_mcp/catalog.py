"""Search in the generated ACLib module catalog (``_codelib/catalog/catalog.json``).

The catalog is read from the local repository (path from the wizard configuration) or from
GitHub raw. Only a fixed host and validated repository names are used. Files of the
repository are read only if the catalog lists them (modules, tests, examples, recipes).
"""

from __future__ import annotations

import json
import re
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path, PurePosixPath
from typing import Any

from . import vbadoc

CATALOG_RELATIVE_PATH = "_codelib/catalog/catalog.json"
GITHUB_RAW_URL = (
    "https://raw.githubusercontent.com/{owner}/{repo}/{branch}/" + CATALOG_RELATIVE_PATH
)
GITHUB_RAW_PREFIX = "https://raw.githubusercontent.com/"
DEFAULT_GITHUB = {"owner": "AccessCodeLib", "repo": "AccessCodeLib", "branch": "master"}
HTTP_TIMEOUT_SECONDS = 30
MAX_MEMBERS_SHOWN = 8
MAX_RECIPES_SHOWN = 3
_NAME_WEIGHT = 5
_DESCRIPTION_WEIGHT = 3
_MEMBER_WEIGHT = 1
_RECIPE_TITLE_WEIGHT = 5
_RECIPE_KEYWORD_WEIGHT = 4
_RECIPE_IMPORT_WEIGHT = 1
_DOC_EXTENSIONS = {".cls", ".bas", ".frm", ".rpt"}
_WANT_TEXT = "_wantText"


class CatalogError(Exception):
    """The catalog could not be loaded or parsed."""


class FileNotInCatalogError(ValueError):
    """The requested path is not listed in the catalog."""


def github_location(config: dict[str, Any], repo: str | None) -> dict[str, str]:
    """Return ``{owner, repo, branch}``: from ``repo`` ('owner/name[@branch]') or the config."""
    if repo:
        name, _, branch = repo.partition("@")
        owner, _, repo_name = name.partition("/")
        return {"owner": owner, "repo": repo_name, "branch": branch or "master"}
    github = config.get("github")
    if isinstance(github, dict) and all(github.get(k) for k in ("owner", "repo", "branch")):
        return {k: str(github[k]) for k in ("owner", "repo", "branch")}
    return dict(DEFAULT_GITHUB)


def catalog_origin(config: dict[str, Any], source: str, repo: str | None) -> str:
    """Return the local catalog file path or the GitHub raw URL for the effective source."""
    local = str(config.get("localRepositoryPath") or "").strip()
    use_local = not repo and (source == "local" or (source == "config" and local))
    if use_local:
        if not local:
            raise CatalogError("No local repository configured in the ACLib Import Wizard.")
        return str(Path(local) / CATALOG_RELATIVE_PATH)
    location = github_location(config, repo)
    return GITHUB_RAW_URL.format(**location)


def _read_bytes(origin: str) -> bytes:
    if origin.startswith(GITHUB_RAW_PREFIX):
        with urllib.request.urlopen(origin, timeout=HTTP_TIMEOUT_SECONDS) as response:  # noqa: S310
            return response.read()
    return Path(origin).read_bytes()


def load_catalog(origin: str) -> dict[str, Any]:
    """Load and parse the catalog from a file path or an https URL."""
    try:
        data = json.loads(_read_bytes(origin).decode("utf-8-sig"))
    except urllib.error.HTTPError as exc:
        raise CatalogError(f"Catalog not found ({exc.code}): {origin}") from None
    except (OSError, urllib.error.URLError, ValueError) as exc:
        raise CatalogError(f"Catalog could not be read ({exc}): {origin}") from None
    if not isinstance(data, dict) or not isinstance(data.get("modules"), list):
        raise CatalogError(f"Catalog has an unexpected format: {origin}")
    return data


def _recipes(catalog: dict[str, Any]) -> list[dict[str, Any]]:
    """Recipes of the catalog (older catalogs have none)."""
    recipes = catalog.get("recipes")
    return [r for r in recipes if isinstance(r, dict)] if isinstance(recipes, list) else []


def _modules(catalog: dict[str, Any]) -> list[dict[str, Any]]:
    return [m for m in catalog["modules"] if isinstance(m, dict)]


def _member(member: Any) -> dict[str, str]:
    """Public member as ``{signature, summary?}`` (catalog format 1 has plain signatures)."""
    if isinstance(member, dict):
        entry = {"signature": str(member.get("signature") or "")}
        if member.get("summary"):
            entry["summary"] = str(member["summary"])
        return entry
    return {"signature": str(member)}


def _decode(raw: bytes) -> str:
    if raw.startswith(b"\xff\xfe"):
        return raw[2:].decode("utf-16-le")
    try:
        return raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        return raw.decode("cp1252")


def file_origin(catalog_origin: str, path: str) -> str:
    """Return the file path or GitHub raw URL of a repository ``path`` next to the catalog."""
    if catalog_origin.startswith(GITHUB_RAW_PREFIX):
        return catalog_origin[: -len(CATALOG_RELATIVE_PATH)] + urllib.parse.quote(path, safe="/")
    return str(Path(catalog_origin).parents[2] / PurePosixPath(path))


def read_text(origin: str) -> str:
    """Read a repository file (local path or GitHub raw URL) as text."""
    try:
        return _decode(_read_bytes(origin))
    except urllib.error.HTTPError as exc:
        raise CatalogError(f"File not found ({exc.code}): {origin}") from None
    except (OSError, urllib.error.URLError) as exc:
        raise CatalogError(f"File could not be read ({exc}): {origin}") from None


def readable_paths(catalog: dict[str, Any]) -> dict[str, tuple[str, bool]]:
    """Return the readable repository paths: key = lower case path, value = (path, is module)."""
    paths: dict[str, tuple[str, bool]] = {}

    def add(path: Any, is_module: bool = False) -> None:
        if isinstance(path, str) and path and not path.startswith("%"):
            key = path.replace("\\", "/").lower()
            if is_module or key not in paths:
                paths[key] = (path.replace("\\", "/"), is_module)

    for module in _modules(catalog):
        for key in ("tests", "examples"):
            for path in module.get(key) or []:
                add(path)
    for recipe in _recipes(catalog):
        add(recipe.get("path"))
        for path in recipe.get("files") or []:
            add(path)
    for module in _modules(catalog):
        add(module.get("path"), is_module=True)
    return paths


def resolve_readable_path(catalog: dict[str, Any], path: str) -> tuple[str, bool]:
    """Return ``(catalog path, is module)`` for ``path`` or raise FileNotInCatalogError."""
    normalized = path.strip().replace("\\", "/")
    parts = PurePosixPath(normalized).parts
    if not normalized or normalized.startswith("/") or ":" in normalized or ".." in parts:
        raise FileNotInCatalogError(f"path must be a repository path from the catalog: {path!r}")
    found = readable_paths(catalog).get(normalized.lower())
    if found is None:
        raise FileNotInCatalogError(
            f"{path!r} is not listed in the catalog (modules, tests, examples, recipes); "
            "take paths from aclib_find"
        )
    return found


def read_file(
    catalog: dict[str, Any],
    catalog_origin: str,
    path: str,
    content: str = "doc",
    members: list[str] | None = None,
    search: str | None = None,
) -> dict[str, Any]:
    """Read a file listed in the catalog; library modules as documentation extract by default.

    ``members`` returns the code of these members, ``search`` the matching lines (VBA files only).
    """
    names = [name for name in members or [] if name.strip()]
    pattern = search if search and search.strip() else None
    if pattern:
        try:
            re.compile(pattern)
        except re.error as exc:
            raise ValueError(f"search is not a valid regular expression: {exc}") from None
    catalog_path, is_module = resolve_readable_path(catalog, path)
    is_vba = PurePosixPath(catalog_path).suffix.lower() in _DOC_EXTENSIONS
    if (names or pattern) and not is_vba:
        raise ValueError(
            f"members and search are only available for VBA files, not for {catalog_path!r}"
        )
    origin = file_origin(catalog_origin, catalog_path)
    text = read_text(origin)
    if names or pattern:
        result: dict[str, Any] = {
            "path": catalog_path,
            "content": "+".join(
                part for part, used in (("members", names), ("search", pattern)) if used
            ),
            "source": origin,
        }
        if names:
            found, not_found = vbadoc.members(text, names)
            result["members"] = found
            if not_found:
                result["notFound"] = not_found
                result["availableMembers"] = vbadoc.member_names(text)
        if pattern:
            result["matches"] = vbadoc.search(text, pattern)
        return result
    use_doc = content == "doc" and is_module and is_vba
    if use_doc:
        text = vbadoc.extract(text)
    return {
        "path": catalog_path,
        "content": "doc" if use_doc else "full",
        "source": origin,
        "text": text,
    }


def _terms(query: str) -> list[str]:
    seen: dict[str, None] = {}
    for term in re.split(r"[\s,;]+", query.lower().strip()):
        if term:
            seen[term] = None
    return list(seen)


def _hit(term: str, text: str) -> bool:
    """True if ``term`` starts a word in ``text`` (so 'filter' finds 'filters', not 'prefilter')."""
    return re.search(r"(?<![a-z0-9])" + re.escape(term), text) is not None


def _member_text(member: dict[str, str]) -> str:
    return f"{member['signature']} {member.get('summary', '')}".lower()


def _score(module: dict[str, Any], terms: list[str]) -> tuple[int, int] | None:
    """Return ``(matched terms, weighted score)`` if at least one term matches, else ``None``."""
    name = f"{module.get('path') or ''} {module.get('name') or ''}".lower()
    description = str(module.get("description") or "").lower()
    members = " ".join(_member_text(_member(m)) for m in module.get("publicMembers") or [])
    matched = score = 0
    for term in terms:
        points = (
            _NAME_WEIGHT * _hit(term, name)
            + _DESCRIPTION_WEIGHT * _hit(term, description)
            + _MEMBER_WEIGHT * _hit(term, members)
        )
        if points:
            matched += 1
            score += points
    return (matched, score) if matched else None


def _score_recipe(recipe: dict[str, Any], terms: list[str]) -> tuple[int, int] | None:
    """Like ``_score`` for a recipe: title, keywords (English and German) and import paths."""
    title = str(recipe.get("title") or "").lower()
    keywords = ", ".join(str(k) for k in recipe.get("keywords") or []).lower()
    imports = " ".join(str(i) for i in recipe.get("imports") or []).lower()
    matched = score = 0
    for term in terms:
        points = (
            _RECIPE_TITLE_WEIGHT * _hit(term, title)
            + _RECIPE_KEYWORD_WEIGHT * _hit(term, keywords)
            + _RECIPE_IMPORT_WEIGHT * _hit(term, imports)
        )
        if points:
            matched += 1
            score += points
    return (matched, score) if matched else None


def _word_hit(term: str, text: str) -> bool:
    """True if ``term`` is a whole word in ``text`` (plural s/es allowed)."""
    return re.search(r"(?<![a-z0-9])" + re.escape(term) + r"(?:e?s)?(?![a-z0-9])", text) is not None


def _recipe_text_wanted(recipe: dict[str, Any], terms: list[str]) -> bool:
    """True if the recipe matches the task well enough to show its text.

    At least two search words (one for a one-word query) must be whole words of the title or
    keywords; a recipe found only by word starts or import paths would mislead.
    """
    text = f"{recipe.get('title') or ''}, {', '.join(str(k) for k in recipe.get('keywords') or [])}"
    whole_words = sum(_word_hit(term, text.lower()) for term in terms)
    return whole_words >= min(2, len(terms))


def _entry(module: dict[str, Any], terms: list[str]) -> dict[str, Any]:
    members = [_member(m) for m in module.get("publicMembers") or []]
    matching = [m for m in members if any(_hit(t, _member_text(m)) for t in terms)]
    shown = (matching or members)[:MAX_MEMBERS_SHOWN]
    entry: dict[str, Any] = {
        "path": module.get("path"),
        "kind": module.get("kind"),
        "description": module.get("description"),
        "descriptionSource": module.get("descriptionSource"),
    }
    for key in ("predeclaredId",):
        if module.get(key):
            entry[key] = True
    for key in ("uses", "replaces", "sameObjectName", "tests", "examples"):
        if module.get(key):
            entry[key] = module[key]
    entry["publicMembers"] = shown
    if len(matching or members) > len(shown):
        entry["publicMembersTruncated"] = True
    return entry


def _recipe_entry(recipe: dict[str, Any]) -> dict[str, Any]:
    return {
        "path": recipe.get("path"),
        "kind": "recipe",
        "title": recipe.get("title"),
        "imports": recipe.get("imports") or [],
    }


def overview(catalog: dict[str, Any]) -> list[str]:
    """Return one compact ``path - description`` line per recipe and module."""
    recipes = [
        f"{r.get('path')} - recipe: {r.get('title') or ''}".rstrip(" -") for r in _recipes(catalog)
    ]
    modules = [
        f"{m.get('path')} - {m.get('description') or ''}".rstrip(" -") for m in _modules(catalog)
    ]
    return recipes + modules


def _ranked(
    items: list[dict[str, Any]], score_item, terms: list[str]
) -> list[tuple[tuple[int, int], dict[str, Any]]]:
    scored = []
    for item in items:
        score = score_item(item, terms)
        if score is not None:
            scored.append((score, str(item.get("path")), item))
    scored.sort(key=lambda entry: (-entry[0][0], -entry[0][1], entry[1]))
    return [(score, item) for score, _, item in scored]


def search_modules(
    catalog: dict[str, Any], query: str, limit: int, want_overview: bool = False
) -> dict[str, Any]:
    """Return the best recipes and modules for ``query`` (OR over the words, ranked by matched words).

    Recipes come first: they show how modules are meant to be used for a task. Without any
    match, or with ``want_overview``, a compact list of all recipes and modules is returned
    as well, so that the caller can choose by meaning.
    """
    terms = _terms(query)
    if not terms:
        raise ValueError("query must contain at least one word")
    recipes = _ranked(_recipes(catalog), _score_recipe, terms)
    modules = _ranked(_modules(catalog), _score, terms)
    result: dict[str, Any] = {}
    if recipes:
        result["recipes"] = [_recipe_entry(r) for _, r in recipes[:MAX_RECIPES_SHOWN]]
        if _recipe_text_wanted(recipes[0][1], terms):
            result["recipes"][0][_WANT_TEXT] = True
    result.update(
        {
            "total": len(modules),
            "shown": min(limit, len(modules)),
            "modules": [_entry(m, terms) for _, m in modules[:limit]],
        }
    )
    if want_overview or not (modules or recipes):
        result["overview"] = overview(catalog)
        if not (modules or recipes):
            result["note"] = "Nothing matched; choose from the overview by meaning."
    return result


def attach_recipe_text(result: dict[str, Any], catalog_origin: str) -> None:
    """Add the text of the best matching recipe (``recipes[0].text``) to a search result."""
    recipes = result.get("recipes")
    if not recipes or not recipes[0].pop(_WANT_TEXT, False):
        return
    best = recipes[0]
    try:
        best["text"] = read_text(file_origin(catalog_origin, str(best["path"])))
    except CatalogError as exc:
        best["textError"] = str(exc)
