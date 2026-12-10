' test GetAccount_WitnessVotes

Dim SteemIt
Set SteemIt = New Steem

Dim Util
Set Util = New Utility

' The 2018 votes this test checked have changed, so check the response shape instead.
Dim witness, name
witness = SteemIt.GetAccount_WitnessVotes("justyy")

AssertTrue IsArray(witness), "justyy's witness votes should be an array"
AssertTrue UBound(witness) < 30, "an account can vote for at most 30 witnesses"
For Each name In witness
	AssertTrue IsEmpty(Util.ValidateAccountName(name)), "witness vote should be an account name: " & name
Next

Set SteemIt = Nothing
Set Util = Nothing
