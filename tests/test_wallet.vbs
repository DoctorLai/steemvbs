' test balances and resource credits

Dim SteemIt
Set SteemIt = New Steem

Dim balance
balance = SteemIt.GetAccount_Balance("justyy")
AssertNotNull balance, "GetAccount_Balance: " & SteemIt.GetError
AssertTrue balance >= 0, "STEEM balance should not be negative"

AssertTrue SteemIt.GetAccount_SbdBalance("justyy") >= 0, "SBD balance should not be negative"
AssertTrue SteemIt.GetAccount_SavingsBalance("justyy") >= 0, "STEEM savings should not be negative"
AssertTrue SteemIt.GetAccount_SavingsSbdBalance("justyy") >= 0, "SBD savings should not be negative"

Dim rc
rc = SteemIt.GetAccount_ResourceCredits("justyy")
AssertNotNull rc, "GetAccount_ResourceCredits: " & SteemIt.GetError
AssertTrue rc >= 0 And rc <= 100, "resource credits should be a percentage"

Set SteemIt = Nothing
