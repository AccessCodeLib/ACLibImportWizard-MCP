"""Documentation extract of a VBA module: header, groups, public members with their comments.

The ACLib modules are commented in NaturalDocs style. The extract keeps the comment blocks and
declarations a caller needs and leaves out procedure bodies and private members.
"""

from __future__ import annotations

import re

_MEMBER = re.compile(
    r"^\s*(?:(?:Public|Friend)\s+)?(?:Static\s+)?"
    r"(Sub|Function|Property\s+(?:Get|Let|Set)|Event|Enum|Type)\s+\w+",
    re.IGNORECASE,
)
_BLOCK_END = {
    "enum": re.compile(r"^\s*End\s+Enum\b", re.I),
    "type": re.compile(r"^\s*End\s+Type\b", re.I),
}
_GROUP = re.compile(r"^\s*'\s*Group\s*:", re.IGNORECASE)
_FILE_HEADER = re.compile(r"^(VERSION\s|BEGIN\b|END\b|\s*MultiUse\s*=|Attribute\s)", re.IGNORECASE)
_CODE_BEHIND = re.compile(r"^\s*CodeBehind(Form|Report)\s*$", re.IGNORECASE)

NOTE = "' Documentation extract: public members with their comments, no procedure bodies."


def _is_comment(line: str) -> bool:
    return line.lstrip().startswith("'")


def _code_lines(text: str) -> list[str]:
    lines = text.splitlines()
    for i, line in enumerate(lines):
        if _CODE_BEHIND.match(line):
            return lines[i + 1 :]
    start = 0
    while start < len(lines) and _FILE_HEADER.match(lines[start]):
        start += 1
    return lines[start:]


def _statement(lines: list[str], i: int) -> tuple[list[str], int]:
    """Return the lines of the statement starting at ``i`` (line continuations) and the last index."""
    result = [lines[i]]
    while result[-1].rstrip().endswith(" _") and i + 1 < len(lines):
        i += 1
        result.append(lines[i])
    return result, i


def extract(text: str) -> str:
    """Return the documentation extract of the VBA source ``text``."""
    lines = _code_lines(text)
    out: list[str] = [NOTE, ""]

    # module header: leading comment lines (description, <codelib> block)
    i = 0
    while i < len(lines) and (_is_comment(lines[i]) or not lines[i].strip()):
        i += 1
    header = [line for line in lines[:i]]
    while header and not header[-1].strip():
        header.pop()
    if header:
        out.extend(header)
        out.append("")

    block: list[str] = []
    while i < len(lines):
        line = lines[i]
        if _is_comment(line):
            block.append(line)
        elif not line.strip():
            if any(_GROUP.match(b) for b in block):
                out.extend(block)
                out.append("")
            block = []
        else:
            match = _MEMBER.match(line)
            if match:
                kind = match.group(1).lower()
                statement, i = _statement(lines, i)
                out.extend(block)
                out.extend(statement)
                end = _BLOCK_END.get(kind)
                if end:
                    while i + 1 < len(lines):
                        i += 1
                        out.append(lines[i])
                        if end.match(lines[i]):
                            break
                out.append("")
            block = []
        i += 1

    while out and not out[-1].strip():
        out.pop()
    return "\n".join(out) + "\n"


_ANY_MEMBER = re.compile(
    r"^\s*(?:(?:Public|Private|Friend|Global)\s+)?(?:Static\s+)?"
    r"(?:Declare\s+(?:PtrSafe\s+)?)?"
    r"(Sub|Function|Property\s+(?:Get|Let|Set)|Event|Enum|Type)\s+(\w+)",
    re.IGNORECASE,
)
_DECLARE = re.compile(r"\bDeclare\s", re.IGNORECASE)
_BODY_END = {
    "sub": re.compile(r"^\s*End\s+Sub\b", re.I),
    "function": re.compile(r"^\s*End\s+Function\b", re.I),
    "property": re.compile(r"^\s*End\s+Property\b", re.I),
    **_BLOCK_END,
}


def _code_start(lines: list[str]) -> int:
    """Index of the first code line (after the form definition or the file header)."""
    for i, line in enumerate(lines):
        if _CODE_BEHIND.match(line):
            return i + 1
    start = 0
    while start < len(lines) and _FILE_HEADER.match(lines[start]):
        start += 1
    return start


def _parse_members(lines: list[str]) -> list[dict]:
    """Return all members (also private) with name, kind and line indexes.

    ``first`` = first line of the comment block directly above the declaration, ``declaration`` =
    declaration line, ``last`` = last line (End statement or end of the declaration).
    """
    result: list[dict] = []
    i = _code_start(lines)
    while i < len(lines):
        match = _ANY_MEMBER.match(lines[i])
        if not match:
            i += 1
            continue
        kind = " ".join(match.group(1).split())
        if _DECLARE.search(lines[i]):
            kind = "Declare " + kind
        first = i
        while first > 0 and _is_comment(lines[first - 1]):
            first -= 1
        declaration = i
        _, i = _statement(lines, i)
        end = None if kind.startswith("Declare") else _BODY_END.get(kind.split()[0].lower())
        if end:
            while i + 1 < len(lines) and not end.match(lines[i]):
                i += 1
        result.append(
            {
                "name": match.group(2),
                "kind": kind,
                "first": first,
                "declaration": declaration,
                "last": i,
            }
        )
        i += 1
    return result


def member_names(text: str) -> list[str]:
    """Return the distinct names of all members of the VBA source ``text`` in source order."""
    return list(dict.fromkeys(m["name"] for m in _parse_members(text.splitlines())))


def members(text: str, names: list[str]) -> tuple[list[dict], list[str]]:
    """Return the code of the members ``names`` (comment block and body) and the names not found.

    Each entry: ``name``, ``kind``, ``line`` (1-based line of the declaration in the file), ``text``.
    Property Get/Let/Set and conditional compilation variants come as separate entries.
    """
    lines = text.splitlines()
    wanted = {name.strip().lower(): name.strip() for name in names if name.strip()}
    found: list[dict] = []
    hit: set[str] = set()
    for member in _parse_members(lines):
        key = member["name"].lower()
        if key in wanted:
            hit.add(key)
            found.append(
                {
                    "name": member["name"],
                    "kind": member["kind"],
                    "line": member["declaration"] + 1,
                    "text": "\n".join(lines[member["first"] : member["last"] + 1]) + "\n",
                }
            )
    return found, [name for key, name in wanted.items() if key not in hit]


def search(text: str, pattern: str) -> list[dict]:
    """Return the lines matching the regular expression ``pattern`` (case-insensitive).

    Each entry: ``line`` (1-based), ``text`` and ``member`` (kind and name of the enclosing member,
    if the line belongs to one, including its comment block).
    """
    regex = re.compile(pattern, re.IGNORECASE)
    lines = text.splitlines()
    parsed = _parse_members(lines)
    result: list[dict] = []
    for index, line in enumerate(lines):
        if not regex.search(line):
            continue
        entry: dict = {"line": index + 1, "text": line}
        for member in parsed:
            if member["first"] <= index <= member["last"]:
                entry["member"] = f"{member['kind']} {member['name']}"
                break
        result.append(entry)
    return result
