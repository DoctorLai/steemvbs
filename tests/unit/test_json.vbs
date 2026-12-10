Option Explicit

Dim json, value, encoded, items
Set json = New VbsJson
Set value = json.Decode("{""array"":[1,-2.5e2,true,false,null,""text""],""nested"":{""key"":""value""}}")
AssertEqual value("array")(1), -250, "exponential number"
AssertTrue value("array")(2), "true"
AssertFalse value("array")(3), "false"
AssertNull value("array")(4), "null"
AssertEqual value("nested")("key"), "value", "nested object"

Set value = json.Decode("{""empty"":{},""next"":1}")
AssertEqual value("empty").Count, 0, "nested empty object"
AssertEqual value("next"), 1, "value after empty object"
AssertEqual json.Decode("""\u4e2d\u6587"""), ChrW(&H4E2D) & ChrW(&H6587), "Unicode"
AssertEqual json.Decode("""\""\\\/\b\f\n\r\t"""), """" & "\" & "/" & ChrW(8) & vbFormFeed & vbLf & vbCr & vbTab, "JSON escapes"

Set value = CreateObject("Scripting.Dictionary")
value.Add "quoted""key", "quoted""value" & vbCrLf & vbTab & ChrW(1)
value.Add "booleans", Array(True, False, Null, 1.5)
encoded = json.Encode(value)
Set items = json.Decode(encoded)
AssertEqual items("quoted""key"), value("quoted""key"), "escaped keys and string round trip"
AssertEqual items("booleans")(3), 1.5, "array round trip"
AssertEqual json.Encode(Array()), "[]", "empty array encoding"
AssertEqual json.Encode(Empty), """""", "Empty encoding"

Dim previousLocale
previousLocale = GetLocale()
SetLocale 1031
Set value = json.Decode("{""amount"":42.5,""rate"":-2.5e2}")
AssertEqual value("amount"), 42.5, "decimals do not depend on the Windows locale"
AssertEqual value("rate"), -250, "exponents under a decimal-comma locale"
AssertEqual json.Encode(Array(1.5, -0.25)), "[1.5,-0.25]", "encoded decimals use JSON syntax"
SetLocale previousLocale

' The parser matches tokens inside a 1,024-character window and falls back to the full input.
AssertEqual Len(json.Decode("[""" & String(3000, "a") & """]")(0)), 3000, "string longer than the match window"
AssertEqual Len(json.Decode("[""" & String(1023, "b") & """]")(0)), 1023, "string ending at the window boundary"
AssertEqualFloat json.Decode("[0." & String(1500, "1") & "]")(0), 1 / 9, 1e-12, "number longer than the match window"
AssertEqualFloat json.Decode("[0." & String(1020, "1") & "e+0]")(0), 1 / 9, 1e-12, "exponent sign at the window boundary"
AssertEqualFloat json.Decode("[0." & String(1021, "1") & "e0]")(0), 1 / 9, 1e-12, "exponent marker at the window boundary"
AssertEqualFloat json.Decode("[0." & String(1022, "1") & "e-0]")(0), 1 / 9, 1e-12, "exponent after the window boundary"

Sub RejectJson(text)
	Dim code
	On Error Resume Next
	Dim decoded
	If Left(Trim(text), 1) = "{" Then
		Set decoded = json.Decode(text)
	Else
		decoded = json.Decode(text)
	End If
	code = Err.Number
	Err.Clear
	On Error GoTo 0
	AssertTrue code <> 0, "invalid JSON must fail: " & text
End Sub

RejectJson "true trailing"
RejectJson "unexpected123"
RejectJson "[1,]"
RejectJson "{""key"" 1}"
RejectJson """unterminated"
RejectJson """\q"""
