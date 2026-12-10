
' cscript.exe //nologo steem.wsf examples\account.vbs
Dim SteemIt
Set SteemIt = (New Steem)("https://api.steemit.com")
WScript.Echo "Node: " & SteemIt.Node

Dim Account
Set Account = SteemIt.GetAccount("justyy")
If Account Is Nothing Then
	WScript.Echo SteemIt.GetError
	WScript.Quit 1
End If

' The account is cached, so these helpers reuse the response above.
WScript.Echo "Voting power: " & SteemIt.GetAccount_VotingPower("justyy")
WScript.Echo "Reputation: " & SteemIt.GetAccount_Reputation("justyy")
WScript.Echo "Profile: " & SteemIt.GetAccount_Profile("justyy")
WScript.Echo "Followers: " & SteemIt.GetAccount_FollowersCount("justyy")

Dim witness, i
witness = SteemIt.GetAccount_WitnessVotes("justyy")

For i = 0 To UBound(witness)
	WScript.Echo "justyy votes for " & witness(i)
Next
