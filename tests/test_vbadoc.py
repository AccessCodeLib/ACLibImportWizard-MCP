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
