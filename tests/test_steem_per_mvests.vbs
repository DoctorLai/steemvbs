' test Steem_Per_MVeests

Dim SteemIt
Set SteemIt = New Steem

Dim Util
Set Util = New Utility

Dim x
x = SteemIt.Steem_Per_MVests
AssertNotNull x, "Steem_Per_MVests: " & SteemIt.GetError

Dim y
y = SteemIt.Vests_To_Steem(1)
AssertNotNull y, "Vests_To_Steem: " & SteemIt.GetError

Dim z
z = SteemIt.Steem_To_Vests(1)
AssertNotNull z, "Steem_To_Vests: " & SteemIt.GetError

AssertEqualFloat 1, y * z, 1e-3, "steem to vests * vests to steem should be clost to 1"

AssertEqualFloat y * 1e3, x, 1e-3, "steem per mvests / 1e3 should be vests_to_steem(1)"

' 1 SP was about 2,020 VESTS in 2018 and 1,606 VESTS in December 2026; the ratio falls slowly.
AssertTrue z > 1000, "1 sp should be more than 1000 VESTS"

Set SteemIt = Nothing
Set Util = Nothing
