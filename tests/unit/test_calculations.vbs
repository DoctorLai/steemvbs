Option Explicit

Dim client, http, json, account, before, previousLocale, format, util, needle
Set client = New Steem
Set http = New FakeHttp
Set client.Transport = http
Set json = New VbsJson
http.Responses.Add "get_accounts", ReadFixture("account.json")
http.Responses.Add "database_api.get_dynamic_global_properties", _
	"{""result"":{""total_vesting_fund_steem"":{""amount"":""500000""},""total_vesting_shares"":{""amount"":""1000000000""}}}"
http.Responses.Add "get_reward_fund", "{""result"":{""reward_balance"":""100.000 STEEM"",""recent_claims"":""1000000""}}"
http.Responses.Add "get_current_median_history_price", "{""result"":{""base"":""2.000 SBD"",""quote"":""1.000 STEEM""}}"

' Historical formulas: Steem_Per_MVests returns STEEM per 1,000 VESTS.
AssertEqualFloat client.Steem_Per_MVests, 500, 0.000001, "appbase assets without precision use STEEM=3 and VESTS=6"
AssertEqual TypeName(json.Decode(http.RequestBody)("params")), "Dictionary", "dynamic global properties use explicit {} params"
AssertEqualFloat client.Vests_To_Steem(2), 1, 0.000001, "vests conversion"
AssertEqualFloat client.Steem_To_Vests(1), 2, 0.000001, "reverse conversion"
AssertEqualFloat client.VestsToSp("2.000000"), 1, 0.000001, "legacy conversion alias accepts amount strings"
AssertEqualFloat client.GetAccountVests("alice"), 120, 0.000001, "own plus received minus delegated vests"
AssertEqualFloat client.GetAccount_EffectiveSteemPower("alice"), 60, 0.000001, "effective power"
AssertEqual client.GetRewardFund, "100.000", "reward balance keeps its legacy string form"
AssertEqual client.GetRecentClaims, "1000000", "recent claims"
AssertEqualFloat client.GetMedianPrice, 2, 0.000001, "median price"
' power = (100 * 100 * 100 * 100 / 1e4 + 49) / 50 = 200.98; rshares = 200.98 * 120e6 / 1e4
AssertEqualFloat client.GetAccount_UpvoteValue("alice", 100, 100), 482.352, 0.000001, "historical vote estimate"
AssertEqualFloat client.GetAccount_Reputation("alice"), 69.833, 0.001, "account reputation score"

http.Responses("database_api.get_dynamic_global_properties") = _
	"{""result"":{""total_vesting_fund_steem"":{""amount"":""500000"",""precision"":3},""total_vesting_shares"":{""amount"":""1000000000"",""precision"":6}}}"
AssertEqualFloat client.Steem_Per_MVests, 500, 0.000001, "appbase assets with precision"
http.Responses("database_api.get_dynamic_global_properties") = _
	"{""result"":{""total_vesting_fund_steem"":""500.000 STEEM"",""total_vesting_shares"":""1000.000000 VESTS""}}"
AssertEqualFloat client.Steem_Per_MVests, 500, 0.000001, "legacy asset strings returned by api.steemit.com"

' Chain amounts use "." decimals even when Windows uses a decimal comma.
previousLocale = GetLocale()
SetLocale 1031
AssertEqualFloat client.Steem_Per_MVests, 500, 0.000001, "legacy assets under de-DE"
AssertEqualFloat client.GetAccountVests("alice"), 120, 0.000001, "account amounts under de-DE"
AssertEqualFloat client.GetAccount_UpvoteValue("alice", 100, 100), 482.352, 0.000001, "vote estimate under de-DE"
SetLocale previousLocale

' Voting power regenerates 20% per day from a UTC timestamp.
Set account = json.Decode(ReadFixture("account.json"))
account("result")(0)("voting_power") = 5000
account("result")(0)("last_vote_time") = UtcTimestamp(-86400)
http.Responses("get_accounts") = json.Encode(account)
client.ClearCache
AssertEqualFloat client.GetAccount_VotingPower("alice"), 70, 0.01, "one day of regeneration"

' A failed account lookup is not masked by later successful price requests.
http.Responses("get_accounts") = "{""result"":[]}"
client.ClearCache
AssertNull client.GetAccount_EffectiveSteemPower("missing"), "effective power for a missing account"
AssertTrue InStr(client.GetError, "missing") > 0, "effective power keeps the account error"
AssertNull client.GetAccount_UpvoteValue("missing", 100, 100), "vote value for a missing account"
AssertTrue InStr(client.GetError, "missing") > 0, "vote value keeps the account error"
before = http.Requests
AssertNull client.Vests_To_Steem(Null), "Null vests"
AssertEqual http.Requests, before, "Null input does not issue a request"

http.Responses("get_reward_fund") = "{""result"":[]}"
AssertNull client.GetRewardFund, "unexpected reward fund shape"
AssertTrue InStr(client.GetError, "Unexpected RPC result") > 0, "reward fund shape error"
http.Responses("database_api.get_dynamic_global_properties") = "{""result"":{}}"
AssertNull client.Steem_Per_MVests, "missing vesting totals"
AssertTrue InStr(client.GetError, "vesting shares") > 0, "vesting totals error"

Set format = New Formatter
AssertEqual format.Reputation(0), 25, "zero reputation"
AssertEqual format.Reputation(10), 25, "small reputation"
AssertEqual format.Reputation(-10), 25, "small negative reputation"

Set util = New Utility
needle = " bob "
AssertTrue util.InArray(needle, Array("alice", "bob")), "trimmed array membership"
AssertEqual needle, " bob ", "array membership keeps the caller's variable"
AssertFalse util.InArray("bob", Array()), "empty array"
AssertEqual util.ValidateAccountName(Empty), "Account name should not be empty.", "empty account"
AssertEqual util.ValidateAccountName("ab.cd"), "Each account segment should be longer.", "short segments"
AssertEqual util.ValidateAccountName("abc--def"), "Account name should have only one dash in a row.", "repeated dash"
AssertEqual util.ValidateAccountName("abc-"), "Account name should end with a letter or digit.", "trailing dash"
AssertEqual util.ValidateAccountName("abc.def"), "", "valid segmented name"
AssertTrue IsEmpty(util.GetUrlFromCommentPermLink("top-level-post")), "top-level permlinks have no parent URL"
AssertTrue IsEmpty(util.GetUrlFromCommentPermLink("re-alice-20171011t144205534z")), "replies need a parent permlink"

Set client = Nothing
