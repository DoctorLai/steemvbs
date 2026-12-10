' test GetAccount_Recovery

Dim SteemIt
Set SteemIt = New Steem

Dim re
re = SteemIt.GetAccount_Recovery("justyy")

' The recovery account was steem in 2018 and can be changed by the account owner.
Dim Util
Set Util = New Utility
AssertTrue IsEmpty(Util.ValidateAccountName(re)), "justyy's recovery account should be a valid account name"

Set SteemIt = Nothing
