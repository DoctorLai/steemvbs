Option Explicit

Dim signer, json, fixture, item, cases, client, http, tx, result, request, reply, post, wif, i, ascii

Sub RejectWif(text)
	Dim code
	On Error Resume Next
	signer.PrivateKeyFromWif text
	code = Err.Number
	Err.Clear
	On Error GoTo 0
	AssertTrue code <> 0, "invalid WIF must be rejected: " & text
End Sub

Set signer = New SteemSigner
Set json = New VbsJson
Set fixture = json.Decode(ReadFixture("signing.json"))
cases = fixture("cases")
wif = fixture("wif")

' FIPS 180-2 examples and RFC 4231 test cases 1, 2, and 6.
AssertEqual signer.Sha256(""), "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855", "SHA-256 of an empty message"
AssertEqual signer.Sha256("616263"), "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad", "SHA-256 of abc"
AssertEqual signer.Sha256("6162636462636465636465666465666765666768666768696768696a68696a6b696a6b6c6a6b6c6d6b6c6d6e6c6d6e6f6d6e6f706e6f7071"), _
	"248d6a61d20638b8e5c026930c3e6039a33ce45964ff2167f6ecedd419db06c1", "SHA-256 across two blocks"
AssertEqual signer.HmacSha256(Replace(Space(20), " ", "0b"), "4869205468657265"), _
	"b0344c61d8db38535ca8afceaf0bf12b881dc200c9833da726e9376c2e32cff7", "HMAC-SHA-256, RFC 4231 case 1"
AssertEqual signer.HmacSha256("4a656665", "7768617420646f2079612077616e7420666f72206e6f7468696e673f"), _
	"5bdcc146bf60754e6a042426089575c75a003f089d2739839dec58b964ec3843", "HMAC-SHA-256, RFC 4231 case 2"
AssertEqual signer.HmacSha256(Replace(Space(131), " ", "aa"), _
	"54657374205573696e67204c6172676572205468616e20426c6f636b2d53697a65204b6579202d2048617368204b6579204669727374"), _
	"60e431591ee0b67f0d8a26aacbf5b77f8e0bc6213728c5140546040f0ee37f54", "HMAC-SHA-256 with a key longer than a block"
AssertEqual signer.Utf8Hex("a" & ChrW(233) & ChrW(&H4E2D) & ChrW(&HD83D) & ChrW(&HDE00)), "61c3a9e4b8adf09f9880", "UTF-8 with a surrogate pair"

AssertEqual signer.PrivateKeyFromWif(wif), fixture("privateKey"), "WIF private key"
RejectWif Left(wif, Len(wif) - 1) & "2"
RejectWif "0" & Mid(wif, 2)
RejectWif wif & "1"
RejectWif "1" & wif
RejectWif Left(wif, Len(wif) - 1)

' Serialized bytes in the fixture come from condenser_api.get_transaction_hex; signatures come from
' an independent noble-based signer (scripts/steem-reference.mjs).
For Each item In cases
	AssertEqual signer.SerializeTransaction(item("transaction")), item("serialized"), item("name") & " serialization"
	AssertEqual signer.Sha256(fixture("chainId") & item("serialized")), item("digest"), item("name") & " digest"
	AssertEqual signer.SignDigest(item("digest"), fixture("privateKey")), item("signature"), item("name") & " signature"
Next

' Vote and Comment build the fixture transactions from the same head block.
Set client = New Steem
Set http = New FakeHttp
Set client.Transport = http
http.Responses.Add "database_api.get_dynamic_global_properties", "{""result"":" & json.Encode(fixture("properties")) & "}"
client.DryRun = True
Set tx = client.Vote("null", "steemit", "firstpost", 100, wif)
AssertEqual tx("signatures")(0), cases(0)("signature"), "dry-run vote"
AssertEqual tx("ref_block_num") & " " & tx("ref_block_prefix") & " " & tx("expiration"), _
	cases(0)("transaction")("ref_block_num") & " " & cases(0)("transaction")("ref_block_prefix") & " " & cases(0)("transaction")("expiration"), _
	"transaction header from the head block"
AssertEqual client.GetError, "", "dry run succeeds without an error"
Set tx = client.Vote("null", "steemit", "firstpost", -25.5, wif)
AssertEqual tx("signatures")(0), cases(1)("signature"), "dry-run downvote with a fractional percentage"
Set reply = cases(2)("transaction")("operations")(0)(1)
Set tx = client.Comment(reply("author"), reply("permlink"), reply("parent_author"), reply("parent_permlink"), _
	reply("title"), reply("body"), reply("json_metadata"), wif)
AssertEqual tx("signatures")(0), cases(2)("signature"), "dry-run reply"

' Broadcasting sends the signed transaction as ASCII JSON and returns the node's result.
client.DryRun = False
http.Responses.Add "condenser_api.broadcast_transaction_synchronous", "{""result"":{""id"":""abc"",""block_num"":5,""trx_num"":0,""expired"":false}}"
Set post = cases(3)("transaction")("operations")(0)(1)
Set result = client.Comment(post("author"), post("permlink"), post("parent_author"), post("parent_permlink"), _
	post("title"), post("body"), post("json_metadata"), wif)
AssertEqual result("block_num"), 5, "broadcast result"
Set request = json.Decode(http.RequestBody)
AssertEqual request("method"), "condenser_api.broadcast_transaction_synchronous", "broadcast method"
AssertEqual request("params")(0)("signatures")(0), cases(3)("signature"), "broadcast signature"
AssertEqual request("params")(0)("ref_block_prefix"), cases(3)("transaction")("ref_block_prefix"), "broadcast ref_block_prefix above 2^31"
Set result = client.Comment(reply("author"), reply("permlink"), reply("parent_author"), reply("parent_permlink"), _
	reply("title"), reply("body"), reply("json_metadata"), wif)
ascii = True
For i = 1 To Len(http.RequestBody)
	If AscW(Mid(http.RequestBody, i, 1)) < 0 Or AscW(Mid(http.RequestBody, i, 1)) > 127 Then ascii = False
Next
AssertTrue ascii, "request bodies escape non-ASCII characters"
AssertEqual json.Decode(http.RequestBody)("params")(0)("operations")(0)(1)("body"), reply("body"), "escaped body round trip"

' Invalid input is reported through GetError without broadcasting.
Set result = client.Vote("null", "steemit", "firstpost", 101, wif)
AssertTrue result Is Nothing, "vote weight above 100%"
AssertTrue InStr(client.GetError, "weight") > 0, "vote weight error"
Set result = client.Vote("null", "steemit", "firstpost", "full", wif)
AssertTrue result Is Nothing, "nonnumeric vote weight"
Set result = client.Vote("null", "steemit", "firstpost", 50, Left(wif, Len(wif) - 1) & "2")
AssertTrue result Is Nothing, "invalid key"
AssertEqual client.GetError, "Invalid WIF private key.", "invalid key error"
client.ChainId = "not hex"
Set result = client.Vote("null", "steemit", "firstpost", 50, wif)
AssertTrue result Is Nothing, "invalid chain id"
AssertTrue InStr(client.GetError, "ChainId") > 0, "invalid chain id error"
client.ChainId = String(64, "0")
http.Responses("condenser_api.broadcast_transaction_synchronous") = "{""error"":{""message"":""missing required posting authority""}}"
Set result = client.Vote("null", "steemit", "firstpost", 50, wif)
AssertTrue result Is Nothing, "rejected broadcast"
AssertTrue InStr(client.GetError, "missing required posting authority") > 0, "broadcast error"
http.Responses("database_api.get_dynamic_global_properties") = "{""result"":{}}"
Set result = client.Vote("null", "steemit", "firstpost", 50, wif)
AssertTrue result Is Nothing, "missing head block"
AssertTrue InStr(client.GetError, "head block") > 0, "missing head block error"
http.Responses("database_api.get_dynamic_global_properties") = _
	"{""result"":{""head_block_number"":1,""head_block_id"":""00000000zzzzzzzz"",""time"":""2020-01-01T00:00:00""}}"
i = http.Requests
Set result = client.Vote("null", "steemit", "firstpost", 50, wif)
AssertTrue result Is Nothing, "invalid head block id"
AssertTrue Len(client.GetError) > 0, "invalid head block id error"
AssertEqual http.Requests, i + 1, "invalid head block id is not broadcast"
http.Responses("database_api.get_dynamic_global_properties") = _
	"{""result"":{""head_block_number"":1,""head_block_id"":""0000000000000000"",""time"":""xxxx-01-01T00:00:00""}}"
i = http.Requests
Set result = client.Vote("null", "steemit", "firstpost", 50, wif)
AssertTrue result Is Nothing, "invalid head block time"
AssertTrue Len(client.GetError) > 0, "invalid head block time error"
AssertEqual http.Requests, i + 1, "invalid head block time is not broadcast"
http.Responses("database_api.get_dynamic_global_properties") = _
	"{""result"":{""head_block_number"":""invalid"",""head_block_id"":""0000000000000000"",""time"":""2020-01-01T00:00:00""}}"
i = http.Requests
Set result = client.Vote("null", "steemit", "firstpost", 50, wif)
AssertTrue result Is Nothing, "invalid head block number"
AssertTrue Len(client.GetError) > 0, "invalid head block number error"
AssertEqual http.Requests, i + 1, "invalid head block number is not broadcast"

Set client = Nothing
