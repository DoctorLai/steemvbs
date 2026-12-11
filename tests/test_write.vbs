' test Vote and Comment against the live node without changing the chain

' The published test key below signs for the null account. null has no keys in any authority, so
' the node always rejects these transactions. Its error names the public key it recovered from the
' signature, which checks serialization, digest, and signature end to end.
Const TEST_WIF = "5J2L6Qi85X1KWhUvZ6QtLb8reuYC7NSvjJtougRZkqDbHPLBDt1"
Const TEST_PUBLIC_KEY = "STM4y4euDMYUxs7z72U7jkaKgZd7WQeg2fzfaR8CUSXX5sELsfVE8"

Dim SteemIt
Set SteemIt = New Steem

Dim result
Set result = SteemIt.Vote("null", "steemit", "firstpost", 1, TEST_WIF)
AssertTrue result Is Nothing, "a vote by null must be rejected"
AssertTrue InStr(SteemIt.GetError, "Missing Posting Authority null") > 0, "vote rejection: " & SteemIt.GetError
AssertTrue InStr(SteemIt.GetError, TEST_PUBLIC_KEY) > 0, "the node should recover the test key from the vote signature"

Set result = SteemIt.Comment("null", "re-steemit-firstpost-steemvbs-test", "steemit", "firstpost", "", _
	"Unicode: " & ChrW(233) & " " & ChrW(&H4E2D) & ChrW(&H6587) & " " & ChrW(&HD83D) & ChrW(&HDE00), "{}", TEST_WIF)
AssertTrue result Is Nothing, "a comment by null must be rejected"
AssertTrue InStr(SteemIt.GetError, "Missing Posting Authority null") > 0, "comment rejection: " & SteemIt.GetError
AssertTrue InStr(SteemIt.GetError, TEST_PUBLIC_KEY) > 0, "the node should recover the test key from the comment signature"

Set SteemIt = Nothing
