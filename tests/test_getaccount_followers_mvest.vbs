' test GetAccount_FollowersMVest

Dim SteemIt
Set SteemIt = New Steem

' Only SteemDB provides this value, and steemdb.com stopped resolving by December 2026.
Dim c1
c1 = SteemIt.GetAccount_FollowersMVest("justyy")
If IsNull(c1) Then
	AssertTrue Len(SteemIt.GetError) > 0, "SteemDB failures should be reported through GetError"
	WScript.Echo "SteemDB unavailable: " & SteemIt.GetError
Else
	AssertTrue c1 > 154101235.57696211338, "GetAccount_FollowersMVest > 154101235"
End If

Set SteemIt = Nothing
