Option Explicit

Dim client, http, json, account, request, previousLocale, unixNow, asset, invalidRc
Set client = New Steem
Set http = New FakeHttp
Set client.Transport = http
Set json = New VbsJson
http.Responses.Add "get_accounts", ReadFixture("account.json")

AssertEqualFloat client.GetAccount_Balance("alice"), 12.345, 0.000001, "liquid STEEM"
AssertEqualFloat client.GetAccount_SbdBalance("alice"), 6.789, 0.000001, "liquid SBD"
AssertEqualFloat client.GetAccount_SavingsBalance("alice"), 1, 0.000001, "STEEM savings"
AssertEqualFloat client.GetAccount_SavingsSbdBalance("alice"), 2.5, 0.000001, "SBD savings"
AssertEqual http.Requests, 1, "balances share the cached account"

previousLocale = GetLocale()
SetLocale 1031
AssertEqualFloat client.GetAccount_Balance("alice"), 12.345, 0.000001, "balances under de-DE"
AssertEqualFloat client.ParseAmount("1.234 SBD"), 1.234, 0.000001, "amount strings under de-DE"
SetLocale previousLocale

AssertEqual client.ParseAmount(5), 5, "numbers pass through"
Set asset = json.Decode("{""amount"":""1500"",""precision"":3,""nai"":""@@000000021""}")
AssertEqualFloat client.ParseAmount(asset), 1.5, 0.000001, "appbase asset objects use their precision"
AssertNull client.ParseAmount(Null), "Null amount"

Set account = json.Decode(ReadFixture("account.json"))
account("result")(0).Remove "sbd_balance"
http.Responses("get_accounts") = json.Encode(account)
client.ClearCache
AssertNull client.GetAccount_SbdBalance("alice"), "missing balance field"
AssertTrue InStr(client.GetError, "sbd_balance") > 0, "missing balance field is named"
http.Responses("get_accounts") = "{""result"":[]}"
client.ClearCache
AssertNull client.GetAccount_Balance("missing"), "balance for a missing account"

' Resource credits regenerate 20% per day: 50% twelve hours ago is 60% now.
unixNow = DateDiff("s", DateSerial(1970, 1, 1), TestUtcNow())
http.Responses.Add "rc_api.find_rc_accounts", "{""result"":{""rc_accounts"":[{""account"":""alice"",""max_rc"":""1000000""," & _
	"""rc_manabar"":{""current_mana"":""500000"",""last_update_time"":" & (unixNow - 43200) & "}}]}}"
AssertEqualFloat client.GetAccount_ResourceCredits("alice"), 60, 0.01, "regenerated resource credits"
Set request = json.Decode(http.RequestBody)
AssertEqual request("params")("accounts")(0), "alice", "resource credit request"
http.Responses("rc_api.find_rc_accounts") = "{""result"":{""rc_accounts"":[{""account"":""alice"",""max_rc"":""1000000""," & _
	"""rc_manabar"":{""current_mana"":""500000"",""last_update_time"":" & (unixNow - 864000) & "}}]}}"
AssertEqualFloat client.GetAccount_ResourceCredits("alice"), 100, 0.000001, "resource credits are capped at 100%"

http.Responses("rc_api.find_rc_accounts") = "{""result"":{""rc_accounts"":[]}}"
AssertNull client.GetAccount_ResourceCredits("missing"), "missing resource credit account"
AssertTrue InStr(client.GetError, "not found") > 0, "missing resource credit account error"
http.Responses("rc_api.find_rc_accounts") = "{""result"":{""rc_accounts"":[{""max_rc"":""0"",""rc_manabar"":{""current_mana"":""0"",""last_update_time"":0}}]}}"
AssertNull client.GetAccount_ResourceCredits("alice"), "zero maximum resource credits"
AssertTrue InStr(client.GetError, "no resource credits") > 0, "zero maximum error"
http.Responses("rc_api.find_rc_accounts") = "{""result"":{}}"
AssertNull client.GetAccount_ResourceCredits("alice"), "unexpected resource credit result"
AssertTrue InStr(client.GetError, "rc_api.find_rc_accounts") > 0, "unexpected result names the method"
For Each invalidRc In Array("null", "0", "[]", "{}", "{""rc_manabar"":null}", _
	"{""rc_manabar"":0}", "{""rc_manabar"":[]}")
	http.Responses("rc_api.find_rc_accounts") = "{""result"":{""rc_accounts"":[" & invalidRc & "]}}"
	AssertNull client.GetAccount_ResourceCredits("alice"), "invalid resource credit account or manabar: " & invalidRc
	AssertTrue InStr(client.GetError, "rc_api.find_rc_accounts") > 0, "invalid resource credit result names the method"
Next

Set client = Nothing
