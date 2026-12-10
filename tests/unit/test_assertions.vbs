Option Explicit

Dim code
On Error Resume Next
Assert Null, "Null must not pass an assertion"
code = Err.Number
Err.Clear
On Error GoTo 0
AssertTrue code <> 0, "assertions reject Null"

On Error Resume Next
Assert False, "failed assertion has a diagnostic"
code = Err.Number
Dim description
description = Err.Description
Err.Clear
On Error GoTo 0
AssertTrue code <> 0, "assertions raise errors"
AssertTrue InStr(description, "failed assertion") > 0, "assertion message is visible"
