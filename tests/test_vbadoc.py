from aclib_import_mcp import vbadoc

SOURCE = """VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sample"
Attribute VB_PredeclaredId = True
'---------------------------------------------------------------------------------------
' Class: Sample
'---------------------------------------------------------------------------------------
'
' Sample class
'
'<codelib>
'  <file>data/Sample.cls</file>
'</codelib>
'---------------------------------------------------------------------------------------
Option Compare Database
Option Explicit

Public Enum SampleKind
   Sample_A = 1
   Sample_B = 2
End Enum

Private Type InternalState
   Value As Long
End Type

Private m_Value As Long

'##################################
' Group: Values

'---------------------------------------------------------------------------------------
' Function: Calc
'---------------------------------------------------------------------------------------
'
' Calculate something
'
' Parameters:
'     Value - input value
'
'---------------------------------------------------------------------------------------
Public Function Calc(ByVal Value As Long, _
                     Optional ByVal Factor As Long = 2) As Long
   Calc = Value * Factor
End Function

Private Sub Helper()
   m_Value = 1
End Sub

Friend Property Set Tool(ByVal NewRef As Object)
   Set m_Tool = NewRef
End Property

Sub Run()
End Sub
"""


def test_header_and_codelib_block_are_kept():
    doc = vbadoc.extract(SOURCE)
    assert "' Class: Sample" in doc
    assert "'  <file>data/Sample.cls</file>" in doc
    assert "VERSION 1.0" not in doc
    assert "Attribute VB_Name" not in doc


def test_public_enum_is_complete_private_type_is_left_out():
    doc = vbadoc.extract(SOURCE)
    assert "Public Enum SampleKind\n   Sample_A = 1\n   Sample_B = 2\nEnd Enum" in doc
    assert "InternalState" not in doc


def test_members_with_comments_without_bodies():
    doc = vbadoc.extract(SOURCE)
    assert "' Group: Values" in doc
    assert "' Calculate something" in doc
    assert (
        "Public Function Calc(ByVal Value As Long, _\n"
        "                     Optional ByVal Factor As Long = 2) As Long"
    ) in doc
    assert "Calc = Value * Factor" not in doc


def test_private_members_are_left_out_friend_and_implicit_public_are_kept():
    doc = vbadoc.extract(SOURCE)
    assert "Helper" not in doc
    assert "m_Value" not in doc
    assert "Friend Property Set Tool(ByVal NewRef As Object)" in doc
    assert "Sub Run()" in doc


def test_form_code_starts_after_code_behind_form():
    source = (
        'Begin Form\n  Caption = "x"\nEnd\nCodeBehindForm\n'
        "' Form: Sample\nOption Explicit\n\nPublic Sub Show()\nEnd Sub\n"
    )
    doc = vbadoc.extract(source)
    assert "Caption" not in doc
    assert "' Form: Sample" in doc
    assert "Public Sub Show()" in doc


def test_members_returns_comment_block_and_body_also_private():
    found, not_found = vbadoc.members(SOURCE, ["calc", "Helper"])
    assert [(m["name"], m["kind"]) for m in found] == [("Calc", "Function"), ("Helper", "Sub")]
    calc = found[0]["text"]
    assert calc.startswith("'------")
    assert "' Calculate something" in calc
    assert "Calc = Value * Factor" in calc
    assert calc.endswith("End Function\n")
    assert found[1]["text"] == "Private Sub Helper()\n   m_Value = 1\nEnd Sub\n"
    assert not_found == []


def test_members_line_is_the_declaration_line_of_the_file():
    found, _ = vbadoc.members(SOURCE, ["Calc"])
    assert SOURCE.splitlines()[found[0]["line"] - 1].startswith("Public Function Calc(")


def test_members_property_variants_and_not_found():
    source = (
        "Option Explicit\n\nPublic Property Get Value() As Long\nEnd Property\n\n"
        "Public Property Let Value(ByVal NewValue As Long)\nEnd Property\n"
    )
    found, not_found = vbadoc.members(source, ["Value", "Missing"])
    assert [m["kind"] for m in found] == ["Property Get", "Property Let"]
    assert not_found == ["Missing"]


def test_member_names_include_private_members_and_types():
    assert vbadoc.member_names(SOURCE) == [
        "SampleKind",
        "InternalState",
        "Calc",
        "Helper",
        "Tool",
        "Run",
    ]


def test_declare_statement_is_a_member_without_body():
    source = (
        "Option Explicit\n"
        'Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long\n'
        "Private Sub Wait()\nEnd Sub\n"
    )
    found, _ = vbadoc.members(source, ["GetTickCount"])
    assert found[0]["kind"] == "Declare Function"
    assert found[0]["text"].count("\n") == 1


def test_search_returns_line_text_and_enclosing_member():
    matches = vbadoc.search(SOURCE, "m_value|factor")
    assert [(m["text"].strip(), m.get("member")) for m in matches] == [
        ("Private m_Value As Long", None),
        ("Optional ByVal Factor As Long = 2) As Long", "Function Calc"),
        ("Calc = Value * Factor", "Function Calc"),
        ("m_Value = 1", "Sub Helper"),
    ]
    assert SOURCE.splitlines()[matches[0]["line"] - 1] == "Private m_Value As Long"


def test_form_members_are_found_after_code_behind_form():
    source = (
        'Begin Form\n  Caption = "Sub x"\nEnd\nCodeBehindForm\nPrivate Sub Form_Load()\nEnd Sub\n'
    )
    assert vbadoc.member_names(source) == ["Form_Load"]
