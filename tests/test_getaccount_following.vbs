' test GetAccount_Following

Dim SteemIt
Set SteemIt = New Steem

Dim Util
Set Util = New Utility

Dim followers
followers = SteemIt.GetAccount_Following("justyy")

' justyy followed abit in 2018 but no longer does; compare the list with the count instead.
AssertTrue Abs(UBound(followers) + 1 - SteemIt.GetAccount_FollowingCount("justyy")) < 100, "all following pages should be read"

AssertTrue Util.InArray("ericet", followers), "justyy should follow ericet"

Set SteemIt = Nothing
Set Util = Nothing
