Option Explicit

Dim client, http, json, page, i, followers, request, before, value
Set client = New Steem
Set http = New FakeHttp
Set client.Transport = http
Set json = New VbsJson

' condenser_api pages are inclusive, so page two repeats the last follower from page one.
page = "{""result"":["
For i = 0 To 999
	If i > 0 Then page = page & ","
	page = page & "{""follower"":""f" & Right("000" & i, 4) & """,""following"":""alice"",""what"":[""blog""]}"
Next
http.Pages.Add "first", page & "]}"
http.Pages.Add "second", "{""result"":[{""follower"":""f0999""},{""follower"":""f1000""},{""follower"":""f1001""}]}"
followers = client.GetAccount_Followers("alice")
AssertEqual UBound(followers) + 1, 1002, "followers from both pages without the repeated account"
AssertEqual followers(0) & "," & followers(999) & "," & followers(1001), "f0000,f0999,f1001", "follower order"
AssertEqual http.Requests, 2, "a short page ends pagination"
Set request = json.Decode(http.RequestBody)
AssertEqual request("method"), "condenser_api.get_followers", "followers RPC method"
AssertEqual Join(Array(request("params")(0), request("params")(1), request("params")(2), request("params")(3)), ","), _
	"alice,f0999,blog,1000", "second page parameters"

http.Responses.Add "condenser_api.get_following", "{""result"":[{""follower"":""alice"",""following"":""dan"",""what"":[""blog""]}]}"
AssertEqual Join(client.GetAccount_Following("alice"), ","), "dan", "following"
http.Responses.Add "condenser_api.get_follow_count", "{""result"":{""account"":""alice"",""follower_count"":1002,""following_count"":1}}"
AssertEqual client.GetAccount_FollowersCount("alice"), 1002, "follower count"
AssertEqual client.GetAccount_FollowingCount("alice"), 1, "following count"
Set request = json.Decode(http.RequestBody)
AssertEqual request("params")(0), "alice", "follow count account"
http.Responses.Add "get_accounts", ReadFixture("account.json")
AssertEqual client.GetAccount_Recovery("alice"), "steem", "recovery account comes from the account object"

http.Responses("condenser_api.get_follow_count") = "{""result"":{""account"":""alice""}}"
AssertNull client.GetAccount_FollowersCount("alice"), "missing follow count"
AssertTrue InStr(client.GetError, "follower_count") > 0, "missing follow count field"
http.Responses("condenser_api.get_following") = "{""result"":{}}"
AssertNull client.GetAccount_Following("alice"), "unexpected follow list"
AssertTrue InStr(client.GetError, "condenser_api.get_following") > 0, "follow list shape error"
http.Responses("condenser_api.get_following") = "{""result"":[{""follower"":""alice""}]}"
AssertNull client.GetAccount_Following("alice"), "follow entry without the requested field"
AssertTrue InStr(client.GetError, "following") > 0, "follow entry error"
http.Status = 503
AssertNull client.GetAccount_Followers("alice"), "follow request failure"
AssertTrue InStr(client.GetError, "503") > 0, "follow HTTP error"
http.Status = 200

' SteemDB is only used for follower vesting totals.
http.Responses.Add "GET", ReadFixture("steemdb.json")
before = http.Requests
AssertEqual client.GetAccount_FollowersMVest("alice"), 42.5, "follower vesting total"
AssertEqual http.RequestMethod, "GET", "SteemDB uses GET"
AssertEqual http.RequestUrl, "https://steemdb.com/api/accounts?account=alice", "SteemDB URL"
AssertEqual client.GetAccount_FollowersMVest("ALICE"), 42.5, "case-insensitive SteemDB cache"
AssertEqual http.Requests, before + 1, "SteemDB response cache"
AssertEqual client.CachedAccountSteemDB, http.ResponseText, "raw SteemDB response cache"
value = client.GetAccount_FollowersMVest("bob")
AssertEqual http.Requests, before + 2, "different accounts do not share the SteemDB cache"
client.ClearCache
value = client.GetAccount_FollowersMVest("bob")
AssertEqual http.Requests, before + 3, "ClearCache includes SteemDB"
client.Cache = False
value = client.GetAccount_FollowersMVest("bob")
AssertEqual http.Requests, before + 4, "disabled SteemDB cache"
client.Cache = True

http.Responses("GET") = "[]"
AssertNull client.GetAccount_FollowersMVest("missing"), "missing SteemDB account"
AssertTrue InStr(client.GetError, "not found") > 0, "missing SteemDB account error"
http.Responses("GET") = "[{""name"":""alice""}]"
AssertNull client.GetAccount_FollowersMVest("alice"), "missing SteemDB field"
AssertTrue InStr(client.GetError, "followers_mvest") > 0, "missing field reports its name"
AssertNull client.CachedAccountSteemDB, "failed SteemDB lookups clear the cache"
http.Responses("GET") = "not json"
AssertNull client.GetAccount_FollowersMVest("alice"), "malformed SteemDB response"
http.Responses("GET") = ReadFixture("steemdb.json")
http.Status = 429
AssertNull client.GetAccount_FollowersMVest("alice"), "SteemDB HTTP failure"
AssertTrue InStr(client.GetError, "429") > 0, "SteemDB HTTP status"
http.Status = 200
AssertEqual client.GetAccount_FollowersMVest("alice"), 42.5, "recovers after failure"
AssertEqual client.GetError, "", "successful request clears the error"

Set client = Nothing
