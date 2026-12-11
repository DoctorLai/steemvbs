' cscript.exe //nologo steem.wsf examples\vote.vbs
' Signs a 1% upvote and prints the signed transaction. Nothing is broadcast unless STEEMVBS_BROADCAST is 1.
' Set STEEM_ACCOUNT and STEEM_POSTING_KEY to sign for your account. Without them, the example signs for the
' null account with the published test key, a transaction the node always rejects.
Dim SteemIt, settings, account, key, result, json
Set settings = CreateObject("WScript.Shell").Environment("PROCESS")
account = settings("STEEM_ACCOUNT")
key = settings("STEEM_POSTING_KEY")
If account = "" Or key = "" Then
	WScript.Echo "STEEM_ACCOUNT or STEEM_POSTING_KEY is not set; signing for null with the published test key."
	account = "null"
	key = "5J2L6Qi85X1KWhUvZ6QtLb8reuYC7NSvjJtougRZkqDbHPLBDt1"
End If

Set SteemIt = New Steem
SteemIt.DryRun = settings("STEEMVBS_BROADCAST") <> "1"

' Change the author and permlink to vote on another post. A negative weight downvotes, and 0 removes a vote.
Set result = SteemIt.Vote(account, "steemit", "firstpost", 1, key)
If result Is Nothing Then
	WScript.Echo SteemIt.GetError
	WScript.Quit 1
End If

Set json = New VbsJson
If SteemIt.DryRun Then
	WScript.Echo "Signed, not broadcast: " & json.Encode(result)
Else
	WScript.Echo "Broadcast transaction " & result("id") & " in block " & result("block_num") & "."
End If
