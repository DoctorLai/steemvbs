Option Explicit

Function ReadFixture(name)
	Dim fso, directory, file
	Set fso = CreateObject("Scripting.FileSystemObject")
	directory = fso.GetParentFolderName(fso.GetParentFolderName(WScript.ScriptFullName))
	Set file = fso.OpenTextFile(fso.BuildPath(directory, "tests\fixtures\" & name))
	ReadFixture = file.ReadAll
	file.Close
End Function

' Independent UTC clock for time-dependent tests: UTC = local time + ActiveTimeBias minutes.
Function TestUtcNow()
	TestUtcNow = DateAdd("n", CreateObject("WScript.Shell").RegRead("HKLM\SYSTEM\CurrentControlSet\Control\TimeZoneInformation\ActiveTimeBias"), Now)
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
