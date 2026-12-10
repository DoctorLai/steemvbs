' cscript.exe //nologo steem.wsf examples\wallet.vbs
Dim SteemIt, name
Set SteemIt = New Steem
name = "justyy"

If SteemIt.GetAccount(name) Is Nothing Then
	WScript.Echo SteemIt.GetError
	WScript.Quit 1
End If

' The account is cached, so the balance helpers reuse the response above.
WScript.Echo "STEEM: " & SteemIt.GetAccount_Balance(name)
WScript.Echo "SBD: " & SteemIt.GetAccount_SbdBalance(name)
WScript.Echo "Savings: " & SteemIt.GetAccount_SavingsBalance(name) & " STEEM, " & SteemIt.GetAccount_SavingsSbdBalance(name) & " SBD"
WScript.Echo "Steem Power: " & Round(SteemIt.GetAccount_EffectiveSteemPower(name), 3)
WScript.Echo "Voting power: " & Round(SteemIt.GetAccount_VotingPower(name), 2) & "%"
WScript.Echo "Resource credits: " & Round(SteemIt.GetAccount_ResourceCredits(name), 2) & "%"
WScript.Echo "Full upvote: " & Round(SteemIt.GetAccount_UpvoteValue(name, 100, 100), 3) & " SBD"
