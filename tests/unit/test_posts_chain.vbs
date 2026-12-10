Option Explicit

Dim client, http, json, posts, post, votes, block, witness, request
Set client = New Steem
Set http = New FakeHttp
Set client.Transport = http
Set json = New VbsJson

http.Responses.Add "condenser_api.get_discussions_by_author_before_date", _
	"{""result"":[{""author"":""alice"",""permlink"":""second"",""pending_payout_value"":""1.500 SBD""},{""author"":""alice"",""permlink"":""first""}]}"
posts = client.GetAccount_Posts("alice", 2)
AssertEqual UBound(posts), 1, "two posts"
AssertEqual posts(0)("permlink"), "second", "newest post first"
AssertEqualFloat client.ParseAmount(posts(0)("pending_payout_value")), 1.5, 0.000001, "post payout amount"
Set request = json.Decode(http.RequestBody)
AssertEqual Join(Array(request("params")(0), request("params")(1), request("params")(2), request("params")(3)), ","), _
	"alice,,2100-01-01T00:00:00,2", "latest posts request"
http.Responses("condenser_api.get_discussions_by_author_before_date") = "{""result"":{}}"
AssertNull client.GetAccount_Posts("alice", 2), "unexpected post list"
AssertTrue InStr(client.GetError, "get_discussions_by_author_before_date") > 0, "post list error names the method"

http.Responses.Add "condenser_api.get_content", "{""result"":{""author"":""alice"",""permlink"":""first"",""title"":""Hello""}}"
Set post = client.GetContent("alice", "first")
AssertEqual post("title"), "Hello", "content"
Set request = json.Decode(http.RequestBody)
AssertEqual request("params")(0) & "/" & request("params")(1), "alice/first", "content request"
http.Responses("condenser_api.get_content") = "{""result"":{""author"":"""",""permlink"":""""}}"
Set post = client.GetContent("alice", "missing")
AssertTrue post Is Nothing, "missing content"
AssertEqual client.GetError, "Content not found: @alice/missing", "missing content error"

http.Responses.Add "condenser_api.get_active_votes", "{""result"":[{""voter"":""bob"",""percent"":10000,""rshares"":""123""}]}"
votes = client.GetActiveVotes("alice", "first")
AssertEqual votes(0)("voter"), "bob", "active votes"
Set request = json.Decode(http.RequestBody)
AssertEqual request("params")(0) & "/" & request("params")(1), "alice/first", "active votes request"

http.Responses.Add "database_api.get_dynamic_global_properties", "{""result"":{""head_block_number"":123}}"
AssertEqual client.GetHeadBlockNumber, 123, "head block number"
AssertEqual TypeName(json.Decode(http.RequestBody)("params")), "Dictionary", "dynamic global properties use {} params"
http.Responses("database_api.get_dynamic_global_properties") = "{""result"":{}}"
AssertNull client.GetHeadBlockNumber, "missing head block number"
AssertTrue InStr(client.GetError, "head_block_number") > 0, "missing head block number error"

http.Responses.Add "condenser_api.get_block", "{""result"":{""witness"":""carol"",""timestamp"":""2026-12-10T22:47:27""}}"
Set block = client.GetBlock(122)
AssertEqual block("witness"), "carol", "block"
AssertEqual json.Decode(http.RequestBody)("params")(0), 122, "block number parameter"
http.Responses("condenser_api.get_block") = "{""result"":null}"
Set block = client.GetBlock(999)
AssertTrue block Is Nothing, "future block"
AssertEqual client.GetError, "Block not found: 999", "future block error"

http.Responses.Add "condenser_api.get_witness_by_account", "{""result"":{""owner"":""carol"",""running_version"":""0.23.1""}}"
Set witness = client.GetWitness("carol")
AssertEqual witness("owner"), "carol", "witness"
http.Responses("condenser_api.get_witness_by_account") = "{""result"":null}"
Set witness = client.GetWitness("dave")
AssertTrue witness Is Nothing, "account without a witness"
AssertEqual client.GetError, "Witness not found: dave", "missing witness error"

Set client = Nothing
