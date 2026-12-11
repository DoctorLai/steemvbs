Option Explicit

' Fixtures are UTF-8; FileSystemObject would read them in the ANSI code page.
Function ReadFixture(name)
	Dim fso, directory, stream
	Set fso = CreateObject("Scripting.FileSystemObject")
	directory = fso.GetParentFolderName(fso.GetParentFolderName(WScript.ScriptFullName))
	Set stream = CreateObject("ADODB.Stream")
	stream.Type = 2
	stream.Charset = "utf-8"
	stream.Open
	stream.LoadFromFile fso.BuildPath(directory, "tests\fixtures\" & name)
	ReadFixture = stream.ReadText
	stream.Close
End Function

' UTC clock for time-dependent tests. It reads WMI's Win32_UTCTime rather than the library's
' SWbemDateTime conversion; the registry's ActiveTimeBias is unreadable on GitHub's Windows runners.
Function TestUtcNow()
	Dim items, item, moment, clock
	On Error Resume Next
	Set items = GetObject("winmgmts:\\.\root\cimv2").ExecQuery("SELECT * FROM Win32_UTCTime")
	For Each item In items
		moment = DateSerial(item.Year, item.Month, item.Day) + TimeSerial(item.Hour, item.Minute, item.Second)
	Next
	On Error GoTo 0
	If IsEmpty(moment) Then
		' The WMI service is unavailable; fall back to the scripting conversion.
		Set clock = CreateObject("WbemScripting.SWbemDateTime")
		clock.SetVarDate Now, True
		moment = clock.GetVarDate(False)
	End If
	TestUtcNow = moment
End Function

Function UtcTimestamp(offsetSeconds)
	Dim moment
	moment = DateAdd("s", offsetSeconds, TestUtcNow())
	UtcTimestamp = Year(moment) & "-" & Right("0" & Month(moment), 2) & "-" & Right("0" & Day(moment), 2) & "T" & _
		Right("0" & Hour(moment), 2) & ":" & Right("0" & Minute(moment), 2) & ":" & Right("0" & Second(moment), 2)
End Function

Class FakeHttp
	Public ResponseText, Status, Requests, RequestBody, RequestUrl, RequestMethod
	' Pages are returned in insertion order before method-keyed Responses.
	Public OpenError, SendError, HeaderError, Responses, Pages

	Private Sub Class_Initialize
		Status = 200
		Requests = 0
		OpenError = 0
		SendError = 0
		HeaderError = 0
		ResponseText = ""
		Set Responses = CreateObject("Scripting.Dictionary")
		Set Pages = CreateObject("Scripting.Dictionary")
	End Sub

	Public Sub SetTimeouts(resolveTimeout, connectTimeout, sendTimeout, receiveTimeout)
		AssertTrue receiveTimeout > 0, "HTTP requests must have bounded timeouts"
	End Sub

	Public Sub Open(method, url, asynchronous)
		If OpenError <> 0 Then Err.Raise OpenError, "FakeHttp", "Fixture open failure"
		RequestMethod = method
		RequestUrl = url
		AssertFalse asynchronous, "The existing transport is synchronous"
	End Sub

	Public Sub SetRequestHeader(name, value)
		If HeaderError <> 0 Then Err.Raise HeaderError, "FakeHttp", "Fixture header failure"
		AssertEqual name, "Content-Type", "JSON request header"
		AssertEqual value, "application/json; charset=UTF-8", "JSON content type"
	End Sub

	Public Sub Send(body)
		Requests = Requests + 1
		RequestBody = body
		If SendError <> 0 Then Err.Raise SendError, "FakeHttp", "Fixture send failure" & vbCrLf
		Dim key, json, request, queued
		key = "GET"
		If body <> "" Then
			Set json = New VbsJson
			Set request = json.Decode(body)
			key = request("method")
			If key = "call" Then key = request("params")(1)
		End If
		If Pages.Count > 0 Then
			queued = Pages.Keys
			ResponseText = Pages(queued(0))
			Pages.Remove queued(0)
		ElseIf Responses.Exists(key) Then
			ResponseText = Responses(key)
		End If
	End Sub
End Class
