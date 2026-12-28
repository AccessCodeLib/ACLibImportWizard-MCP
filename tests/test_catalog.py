import pytest

from aclib_import_mcp import catalog

CATALOG = {
    "modules": [
        {
            "path": "data/SqlTools.cls",
            "name": "SqlTools",
            "kind": "class",
            "description": "Builds SQL strings",
            "publicMembers": ["Function BuildCriteria() As String"],
        },
        {
            "path": "form/filter/FilterControl.cls",
            "name": "FilterControl",
            "kind": "class",
            "description": "Filter form control with SQL output",
            "uses": ["data/SqlTools.cls"],
            "sameObjectName": ["form/filter/FilterControl_DotNetLib.cls"],
            "publicMembers": [f"Sub Member{i}()" for i in range(12)],
        },
    ]
}


def test_any_term_matches_and_more_matches_rank_higher():
    result = catalog.search_modules(CATALOG, "filter sql", 10)
    assert [m["path"] for m in result["modules"]] == [
        "form/filter/FilterControl.cls",
        "data/SqlTools.cls",
    ]


def test_synonyms_find_module_without_literal_query_word():
    result = catalog.search_modules(CATALOG, "search criteria filter", 10)
    assert result["modules"][0]["path"] == "form/filter/FilterControl.cls"
    assert "overview" not in result


def test_terms_match_word_starts_only():
    assert catalog.search_modules(CATALOG, "prefilter", 10)["total"] == 0
    assert catalog.search_modules(CATALOG, "filt", 10)["total"] == 1


def test_no_match_returns_overview():
    result = catalog.search_modules(CATALOG, "pdf", 10)
    assert result["total"] == 0
    assert result["overview"] == [
        "data/SqlTools.cls - Builds SQL strings",
        "form/filter/FilterControl.cls - Filter form control with SQL output",
    ]
    assert "overview" in result["note"]


def test_overview_on_request():
    result = catalog.search_modules(CATALOG, "sql", 1, want_overview=True)
    assert result["shown"] == 1
    assert len(result["overview"]) == 2
    assert "note" not in result


def test_ranking_prefers_name_and_description_over_members():
    result = catalog.search_modules(CATALOG, "sql", 10)
    assert [m["path"] for m in result["modules"]] == [
        "data/SqlTools.cls",
        "form/filter/FilterControl.cls",
    ]
    assert result["total"] == 2


def test_limit_and_truncation():
    result = catalog.search_modules(CATALOG, "filter", 1)
    assert result["shown"] == 1
    entry = result["modules"][0]
    assert len(entry["publicMembers"]) == catalog.MAX_MEMBERS_SHOWN
    assert entry["publicMembersTruncated"] is True
    assert entry["sameObjectName"] == ["form/filter/FilterControl_DotNetLib.cls"]


def test_empty_query_is_rejected():
    with pytest.raises(ValueError):
        catalog.search_modules(CATALOG, "   ", 5)


def test_origin_prefers_local_repository_for_config_source(tmp_path):
    origin = catalog.catalog_origin({"localRepositoryPath": str(tmp_path)}, "config", None)
    assert origin.endswith("catalog.json")
    assert str(tmp_path) in origin


def test_origin_github_uses_repo_parameter():
    origin = catalog.catalog_origin({"localRepositoryPath": "C:/x"}, "config", "me/lib@dev")
    assert origin == "https://raw.githubusercontent.com/me/lib/dev/_codelib/catalog/catalog.json"


def test_origin_github_default_without_config():
    origin = catalog.catalog_origin({}, "github", None)
    assert "AccessCodeLib/AccessCodeLib/master" in origin


def test_origin_local_without_path_fails():
    with pytest.raises(catalog.CatalogError):
        catalog.catalog_origin({}, "local", None)


RECIPE_CATALOG = {
    "formatVersion": 2,
    "modules": [
        {
            "path": "data/FilterStringBuilder.cls",
            "name": "FilterStringBuilder",
            "description": "Builds filter strings",
            "tests": ["_test/data/FilterStringBuilderTests.cls"],
            "publicMembers": [
                {
                    "signature": "Sub Add(ByVal FieldName As String)",
                    "summary": "Add filter criteria",
                },
                {"signature": "Function ToString() As String"},
            ],
        },
        {
            "path": "form/filter/FilterControlManager.cls",
            "name": "FilterControlManager",
            "description": "Manages the filter controls of a form",
            "publicMembers": ["Sub ApplyFilter()"],
        },
    ],
    "recipes": [
        {
            "path": "_codelib/recipes/filter-form.md",
            "title": "Search form with filter controls",
            "keywords": ["search form", "filter form", "Suchformular"],
            "imports": ["form/filter/FilterControlManager.cls"],
            "files": [
                "form/filter/FilterControlManager.cls",
                "_test/form/filter/FilterControlTestForm.frm",
            ],
        }
    ],
}


def test_recipes_come_first_with_imports():
    result = catalog.search_modules(RECIPE_CATALOG, "search filter form", 10)
    assert list(result)[0] == "recipes"
    assert result["recipes"][0]["path"] == "_codelib/recipes/filter-form.md"
    assert result["recipes"][0]["kind"] == "recipe"
    assert result["recipes"][0]["imports"] == ["form/filter/FilterControlManager.cls"]
    assert result["total"] == 2


def test_recipe_found_by_german_keyword():
    result = catalog.search_modules(RECIPE_CATALOG, "Suchformular", 10)
    assert result["recipes"][0]["title"] == "Search form with filter controls"
    assert result["total"] == 0
    assert "note" not in result


def test_old_catalog_without_recipes():
    result = catalog.search_modules(CATALOG, "filter", 10)
    assert "recipes" not in result


def test_member_summaries_are_searched_and_returned():
    result = catalog.search_modules(RECIPE_CATALOG, "criteria", 10)
    entry = result["modules"][0]
    assert entry["path"] == "data/FilterStringBuilder.cls"
    assert entry["publicMembers"] == [
        {"signature": "Sub Add(ByVal FieldName As String)", "summary": "Add filter criteria"}
    ]


def test_old_member_format_is_returned_as_signature():
    entry = catalog.search_modules(CATALOG, "sql", 10)["modules"][0]
    assert entry["publicMembers"] == [{"signature": "Function BuildCriteria() As String"}]


def test_overview_lists_recipes_and_modules():
    overview = catalog.search_modules(RECIPE_CATALOG, "pdf", 10)["overview"]
    assert (
        overview[0] == "_codelib/recipes/filter-form.md - recipe: Search form with filter controls"
    )
    assert len(overview) == 3


def _write_repo(root):
    files = {
        "_codelib/catalog/catalog.json": "{}",
        "_codelib/recipes/filter-form.md": "# Search form with filter controls\n",
        "data/FilterStringBuilder.cls": (
            'Attribute VB_Name = "FilterStringBuilder"\n'
            "' Class: FilterStringBuilder\n"
            "Option Explicit\n"
            "\n"
            "' Function: ToString\n"
            "Public Function ToString() As String\n"
            '   ToString = "x"\n'
            "End Function\n"
        ),
        "_test/data/FilterStringBuilderTests.cls": "Public Sub TestAdd()\nEnd Sub\n",
    }
    for path, text in files.items():
        target = root / path
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(text.encode("utf-8"))
    return str(root / "_codelib" / "catalog" / "catalog.json")


def test_attach_recipe_text(tmp_path):
    origin = _write_repo(tmp_path)
    result = catalog.search_modules(RECIPE_CATALOG, "search form", 10)
    catalog.attach_recipe_text(result, origin)
    assert result["recipes"][0]["text"] == "# Search form with filter controls\n"
    assert "_wantText" not in result["recipes"][0]


@pytest.mark.parametrize(
    "query, with_text",
    [
        ("search form", True),
        ("filter control", True),
        ("Suchformular", True),
        ("filter strings builds", False),
        ("such", False),
    ],
)
def test_recipe_text_only_for_whole_word_matches(tmp_path, query, with_text):
    origin = _write_repo(tmp_path)
    result = catalog.search_modules(RECIPE_CATALOG, query, 10)
    catalog.attach_recipe_text(result, origin)
    assert result["recipes"][0]["path"] == "_codelib/recipes/filter-form.md"
    assert ("text" in result["recipes"][0]) is with_text
    assert "_wantText" not in result["recipes"][0]


def test_missing_recipe_file_is_reported_not_raised(tmp_path):
    origin = str(tmp_path / "_codelib" / "catalog" / "catalog.json")
    result = catalog.search_modules(RECIPE_CATALOG, "Suchformular", 10)
    catalog.attach_recipe_text(result, origin)
    assert "File could not be read" in result["recipes"][0]["textError"]


def test_read_module_as_documentation(tmp_path):
    origin = _write_repo(tmp_path)
    result = catalog.read_file(RECIPE_CATALOG, origin, "data/filterstringbuilder.cls")
    assert result["path"] == "data/FilterStringBuilder.cls"
    assert result["content"] == "doc"
    assert "Public Function ToString() As String" in result["text"]
    assert "ToString = " not in result["text"]


def test_read_module_code(tmp_path):
    origin = _write_repo(tmp_path)
    result = catalog.read_file(RECIPE_CATALOG, origin, "data/FilterStringBuilder.cls", "code")
    assert result["content"] == "full"
    assert "ToString = " in result["text"]


@pytest.mark.parametrize(
    "path", ["_test/data/FilterStringBuilderTests.cls", "_codelib/recipes/filter-form.md"]
)
def test_tests_and_recipes_are_read_completely(tmp_path, path):
    origin = _write_repo(tmp_path)
    result = catalog.read_file(RECIPE_CATALOG, origin, path)
    assert result["content"] == "full"


def test_recipe_files_are_readable():
    assert catalog.resolve_readable_path(
        RECIPE_CATALOG, "_test/form/filter/FilterControlTestForm.frm"
    ) == ("_test/form/filter/FilterControlTestForm.frm", False)


@pytest.mark.parametrize(
    "path",
    [
        "_tools/catalog/Build-Catalog.ps1",
        "_codelib/catalog/catalog.json",
        "../data/FilterStringBuilder.cls",
        "data/../data/FilterStringBuilder.cls",
        "/data/FilterStringBuilder.cls",
        "C:/data/FilterStringBuilder.cls",
        "",
    ],
)
def test_paths_outside_the_catalog_are_rejected(path):
    with pytest.raises(catalog.FileNotInCatalogError):
        catalog.resolve_readable_path(RECIPE_CATALOG, path)


def test_file_origin_github():
    origin = "https://raw.githubusercontent.com/me/lib/dev/_codelib/catalog/catalog.json"
    assert (
        catalog.file_origin(origin, "_codelib/recipes/filter-form.md")
        == "https://raw.githubusercontent.com/me/lib/dev/_codelib/recipes/filter-form.md"
    )


def test_read_text_decodes_cp1252(tmp_path):
    target = tmp_path / "module.bas"
    target.write_bytes("' Gr\u00f6\u00dfe\r\n".encode("cp1252"))
    assert catalog.read_text(str(target)) == "' Gr\u00f6\u00dfe\r\n"


def test_read_members_of_a_module(tmp_path):
    origin = _write_repo(tmp_path)
    result = catalog.read_file(
        RECIPE_CATALOG, origin, "data/FilterStringBuilder.cls", members=["tostring", "Missing"]
    )
    assert result["content"] == "members"
    assert "text" not in result
    assert result["members"][0]["name"] == "ToString"
    assert 'ToString = "x"' in result["members"][0]["text"]
    assert result["notFound"] == ["Missing"]
    assert result["availableMembers"] == ["ToString"]


def test_search_in_a_test_module(tmp_path):
    origin = _write_repo(tmp_path)
    result = catalog.read_file(
        RECIPE_CATALOG, origin, "_test/data/FilterStringBuilderTests.cls", search="testadd"
    )
    assert result["content"] == "search"
    assert result["matches"] == [
        {"line": 1, "text": "Public Sub TestAdd()", "member": "Sub TestAdd"}
    ]


def test_members_and_search_together(tmp_path):
    origin = _write_repo(tmp_path)
    result = catalog.read_file(
        RECIPE_CATALOG,
        origin,
        "data/FilterStringBuilder.cls",
        members=["ToString"],
        search="ToString =",
    )
    assert result["content"] == "members+search"
    assert len(result["members"]) == 1
    assert len(result["matches"]) == 1


def test_members_and_search_not_for_recipes(tmp_path):
    origin = _write_repo(tmp_path)
    with pytest.raises(ValueError, match="only available for VBA files"):
        catalog.read_file(RECIPE_CATALOG, origin, "_codelib/recipes/filter-form.md", search="x")


def test_invalid_search_pattern_is_rejected(tmp_path):
    origin = _write_repo(tmp_path)
    with pytest.raises(ValueError, match="regular expression"):
        catalog.read_file(RECIPE_CATALOG, origin, "data/FilterStringBuilder.cls", search="(")


def test_blank_members_and_search_read_documentation(tmp_path):
    origin = _write_repo(tmp_path)
    result = catalog.read_file(
        RECIPE_CATALOG, origin, "data/FilterStringBuilder.cls", members=[" "], search=" "
    )
    assert result["content"] == "doc"
