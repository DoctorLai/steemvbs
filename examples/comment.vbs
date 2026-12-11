' cscript.exe //nologo steem.wsf examples\comment.vbs
' Signs a reply to @steemit/firstpost and prints the signed transaction. It uses the same environment
' variables as examples\vote.vbs; nothing is broadcast unless STEEMVBS_BROADCAST is 1.
Dim SteemIt, settings, account, key, permlink, result, json
Set settings = CreateObject("WScript.Shell").Environment("PROCESS")
account = settings("STEEM_ACCOUNT")
key = settings("STEEM_POSTING_KEY")
If account = "" Or key = "" Then
	WScript.Echo "STEEM_ACCOUNT or STEEM_POSTING_KEY is not set; signing for null with the published test key."
	account = "null"
	key = "5J2L6Qi85X1KWhUvZ6QtLb8reuYC7NSvjJtougRZkqDbHPLBDt1"
End If

' A permlink identifies the comment among the author's posts and uses lowercase letters, digits, and hyphens.
' Reusing one edits the existing post or comment.
permlink = "re-steemit-firstpost-" & Year(Now) & Right("0" & Month(Now), 2) & Right("0" & Day(Now), 2) & "t" & _
	Right("0" & Hour(Now), 2) & Right("0" & Minute(Now), 2) & Right("0" & Second(Now), 2)

Set SteemIt = New Steem
SteemIt.DryRun = settings("STEEMVBS_BROADCAST") <> "1"

' For a new post, pass an empty parent author and the main tag as the parent permlink, and add a title.
Set result = SteemIt.Comment(account, permlink, "steemit", "firstpost", "", _
	"Replying from VBScript with SteemVBS.", "{""app"":""steemvbs""}", key)
If result Is Nothing Then
	WScript.Echo SteemIt.GetError
	WScript.Quit 1
End If

Set json = New VbsJson
If SteemIt.DryRun Then
	WScript.Echo "Signed, not broadcast: " & json.Encode(result)
Else
	WScript.Echo "Broadcast transaction " & result("id") & " in block " & result("block_num") & "."
	WScript.Echo "https://steemit.com/@" & account & "/" & permlink
End If
