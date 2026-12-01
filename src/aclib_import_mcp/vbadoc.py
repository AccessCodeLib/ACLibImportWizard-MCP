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
