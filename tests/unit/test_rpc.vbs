Option Explicit

Dim client, http, account, cached, data, json, request, before, body, response
Set client = (New Steem)("")
Set http = New FakeHttp
Set client.Transport = http
http.ResponseText = ReadFixture("account.json")

AssertEqual client.Node, DefaultSteemAPINode, "default node"
AssertTrue client.Cache, "cache enabled by default"
Set cached = client.CachedAccount
AssertTrue cached Is Nothing, "initial account cache"
AssertNull client.CachedAccountSteemDB, "initial SteemDB cache"

Set account = client.GetAccount("alice")
AssertEqual account("id"), 7, "decoded account"
AssertEqual client.GetError, "", "successful request clears errors"
Set cached = client.CachedAccount
AssertEqual cached("name"), "alice", "object-valued cache property"
AssertEqual client.GetAccount_Profile("ALICE"), "Fixture profile", "case-insensitive cache"
AssertEqual Join(client.GetAccount_WitnessVotes("alice"), ","), "witness-one,witness-two", "witnesses"
AssertEqual client.GetAccount_VotingPower("alice"), 100, "voting power is capped"
AssertEqual client.GetAccount_VestingShares("alice"), "100.000000", "vesting shares"
AssertEqual client.GetAccount_DelegatedVestingShares("alice"), "10.000000", "delegated shares"
AssertEqual client.GetAccount_ReceivedVestingShares("alice"), "30.000000", "received shares"
AssertEqual http.Requests, 1, "one request for cached fields"

client.Cache = False
data = client.GetAccount_VestingShares("alice")
data = client.GetAccount_VestingShares("alice")
AssertEqual http.Requests, 3, "disabled cache"
client.Cache = True
client.ClearCache
Set cached = client.CachedAccount
AssertTrue cached Is Nothing, "explicit cache invalidation"
Set account = client.GetAccount("alice")
client.Node = "https://example.invalid"
data = client.GetAccount_VestingShares("alice")
AssertEqual http.Requests, 5, "changing nodes invalidates cached accounts"

Set json = New VbsJson
Set account = client.GetAccount("alice""quoted")
Set request = json.Decode(http.RequestBody)
AssertEqual request("params")(0)(0), "alice""quoted", "account names are JSON escaped"

http.ResponseText = "{""result"":[]}"
Set account = client.GetAccount("missing")
AssertTrue account Is Nothing, "missing account"
AssertTrue Len(client.GetError) > 0, "missing accounts report an error"
Set cached = client.CachedAccount
AssertTrue cached Is Nothing, "failed lookup clears account cache"

For Each body In Array("{""result"":{}}", "{""result"":null}", "{""other"":1}", "[]", "")
	http.ResponseText = body
	Set account = client.GetAccount("alice")
	AssertTrue account Is Nothing, "invalid response shape: " & body
	AssertTrue Len(client.GetError) > 0, "response failure has a diagnostic"
Next
http.ResponseText = "[]"
Set account = client.GetAccount("alice")
AssertTrue InStr(client.GetError, "Expected a JSON object") > 0, "non-object responses are named in the error"

Set response = json.Decode(ReadFixture("account.json"))
For Each body In Array("", "{}", "{""profile"":{}}")
	response("result")(0)("json_metadata") = body
	http.ResponseText = json.Encode(response)
	client.ClearCache
	AssertEqual client.GetAccount_Profile("alice"), "", "profile text is optional"
Next
response("result")(0)("json_metadata") = "{"
http.ResponseText = json.Encode(response)
client.ClearCache
AssertNull client.GetAccount_Profile("alice"), "malformed profile metadata"
AssertTrue Len(client.GetError) > 0, "malformed metadata has a diagnostic"

http.ResponseText = "{""result"":{""answer"":42}}"
Set data = client.GetDynamicGlobalProperties("database_api.fixture", "", 1)
AssertEqual data("result")("answer"), 42, "correctly spelled API"
Set data = client.GetDynamicGlobalPeroperties("database_api.fixture", "", 1)
AssertEqual data("result")("answer"), 42, "legacy spelling remains supported"
Set data = client.GetDynamicGlobalProperties("database_api.find_accounts", "{""accounts"":[""alice""]}", 1)
Set request = json.Decode(http.RequestBody)
AssertEqual request("params")("accounts")(0), "alice", "JSON object parameters are sent unchanged"

http.ResponseText = "{""error"":{""code"":-32000,""message"":""fixture rpc failure""}}"
Set data = client.GetDynamicGlobalProperties("database_api.fixture", "", 1)
AssertTrue data Is Nothing, "RPC errors do not look successful"
AssertEqual Left(client.GetError, 31), "RPC error: fixture rpc failure ", "RPC errors lead with the node's message"
AssertTrue InStr(client.GetError, """code"":-32000") > 0, "RPC errors keep the whole error object"
http.ResponseText = "{""error"":""plain failure""}"
Set data = client.GetDynamicGlobalProperties("database_api.fixture", "", 1)
AssertEqual client.GetError, "RPC error: ""plain failure""", "RPC errors without a message object"

http.ResponseText = "not json"
Set data = client.GetDynamicGlobalProperties("database_api.fixture", "", 1)
AssertTrue data Is Nothing, "malformed JSON"
AssertTrue Len(client.GetError) > 0, "JSON error details"

http.Status = 503
http.ResponseText = ReadFixture("account.json")
Set account = client.GetAccount("alice")
AssertTrue account Is Nothing, "HTTP errors return Nothing"
AssertTrue InStr(client.GetError, "503") > 0, "HTTP error status"
http.Status = 500
http.ResponseText = "{""error"":{""message"":""node failure""}}"
Set data = client.GetDynamicGlobalProperties("database_api.fixture", "", 1)
AssertTrue data Is Nothing, "HTTP 500 returns Nothing"
AssertTrue InStr(client.GetError, "HTTP 500") > 0 And InStr(client.GetError, "node failure") > 0, "HTTP errors include the response body"
http.Status = 200
http.ResponseText = ReadFixture("account.json")
http.SendError = 1234
Set account = client.GetAccount("alice")
AssertTrue account Is Nothing, "send errors return Nothing"
AssertTrue InStr(client.GetError, "Fixture send failure") > 0, "send error details"
AssertEqual InStr(client.GetError, vbLf) + InStr(client.GetError, vbCr), 0, "transport errors stay on one line"
http.SendError = 0
http.OpenError = 1235
before = http.Requests
Set account = client.GetAccount("alice")
AssertTrue account Is Nothing, "open errors return Nothing"
AssertEqual http.Requests, before, "failed open must not send"
http.OpenError = 0
http.HeaderError = 1236
Set account = client.GetAccount("alice")
AssertTrue account Is Nothing, "header errors return Nothing"
AssertEqual http.Requests, before, "failed header must not send"
http.HeaderError = 0
Set account = client.GetAccount("alice")
AssertEqual client.GetError, "", "a later success clears the error"

Set account = Nothing
Set cached = Nothing
Set client = Nothing
