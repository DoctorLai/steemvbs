' test GetAccount_Followers

Dim SteemIt
Set SteemIt = New Steem

Dim Util
Set Util = New Utility

Dim followers
followers = SteemIt.GetAccount_Followers("justyy")

AssertTrue Util.InArray("ericet", followers), "ericet should follow justyy"

' follower_count can differ from the listed followers by a few accounts; a missed page would differ by 1000.
AssertTrue Abs(UBound(followers) + 1 - SteemIt.GetAccount_FollowersCount("justyy")) < 100, "all follower pages should be read"

Set SteemIt = Nothing
Set Util = Nothing
