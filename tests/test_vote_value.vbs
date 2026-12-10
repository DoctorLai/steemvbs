' test vote worth functions

Dim SteemIt
Set SteemIt = New Steem

Dim Util
Set Util = New Utility

Dim fund
fund = SteemIt.GetRewardFund
AssertNotNull fund, "GetRewardFund: " & SteemIt.GetError
AssertTrue fund > 0, "Rewards Pool should be larger than zero"

Dim esp
esp = SteemIt.Vests_To_Steem(SteemIt.GetAccountVests("justyy"))
AssertNotNull esp, "Vests_To_Steem: " & SteemIt.GetError
AssertTrue esp > 1000, "justyy's ESP should be at least 1000"

Dim price
price = SteemIt.GetMedianPrice
AssertNotNull price, "GetMedianPrice: " & SteemIt.GetError
AssertTrue price > 0, "median price should be larger than 0"

Dim upvote_value
upvote_value = SteemIt.GetAccount_UpvoteValue("justyy", 100, 100)
AssertNotNull upvote_value, "GetAccount_UpvoteValue: " & SteemIt.GetError
AssertTrue upvote_value > 0.1, "full vote value should be at least $0.1"

Dim current_upvote_value
current_upvote_value = SteemIt.GetAccount_UpvoteValue("justyy", 50, 20)
AssertNotNull current_upvote_value, "GetAccount_UpvoteValue: " & SteemIt.GetError
' The chain rounds vote power up (+49), so a 10% vote is worth about 10.44% of a full vote.
AssertEqualFloat upvote_value * 0.5 * 0.2, current_upvote_value, upvote_value * 0.01, "current upvote value calculation error"

Set SteemIt = Nothing
Set Util = Nothing