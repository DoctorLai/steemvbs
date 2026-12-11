' SteemVBS Project
' Steem Class in VBScript
' @justyy

Option Explicit

Const Version = "0.0.3"
Const DefaultSteemAPINode = "https://api.steemit.com"

Class Steem

	Private iNode
	Private ErrorMessage
	Private CachedAccountData
	Private CachedAccountData_SteemDB
	Private CachedSteemDBId
	Private UseCache
	Private HttpTransport
	Private UseDryRun
	Private SteemChainId

	' class constructor with parameters
	Public Default Function Init(API_Node)
		Node = API_node
		Set Init = Me
	End Function

	' get version
	Public Function GetVersion
		GetVersion = Version
	End Function

	' get error
	Public Function GetError()
		GetError = ErrorMessage
	End Function

	' get current api node
	Public Property Get Node
		Node = iNode
	End Property

	' set steem node
	Public Property Let Node(ByVal API_Node)
		ClearCache
		iNode = API_Node
		If IsEmpty(iNode) Or iNode = "" Then
			iNode = DefaultSteemAPINode
		End If
	End Property

	' class constructor
	Private Sub Class_Initialize()
		Set HttpTransport = Nothing
		Node = DefaultSteemAPINode
		ErrorMessage = ""
		Set CachedAccountData = Nothing
		CachedAccountData_SteemDB = Null
		CachedSteemDBId = ""
		Cache = True
		UseDryRun = False
		SteemChainId = String(64, "0")
	End Sub

	Public Property Set Transport(ByVal value)
		Set HttpTransport = value
		ClearCache
	End Property

	Public Sub ClearCache
		Set CachedAccountData = Nothing
		CachedAccountData_SteemDB = Null
		CachedSteemDBId = ""
	End Sub

	' should we use cache
	Public Property Let Cache(ByVal v)
		UseCache = v
	End Property

	' should we use cache
	Public Property Get Cache
		Cache = UseCache
	End Property

	' sign without broadcasting; Vote and Comment then return the signed transaction
	Public Property Let DryRun(ByVal value)
		UseDryRun = value
	End Property

	Public Property Get DryRun
		DryRun = UseDryRun
	End Property

	' chain id used when signing; Steem mainnet uses 32 zero bytes
	Public Property Let ChainId(ByVal value)
		SteemChainId = LCase(value)
	End Property

	Public Property Get ChainId
		ChainId = SteemChainId
	End Property

	' cached account
	Public Property Get CachedAccount
		Set CachedAccount = CachedAccountData
	End Property

	' cached account for steemdb
	Public Property Get CachedAccountSteemDB
		CachedAccountSteemDB = CachedAccountData_SteemDB
	End Property

	' class destructor
	Private Sub Class_Terminate()

	End Sub

	Private Function Request(ByVal method, ByVal url, ByVal body)
		Dim xmlhttp, status, detail
		ErrorMessage = ""
		Request = Null
		On Error Resume Next
		Err.Clear
		If HttpTransport Is Nothing Then
			Set xmlhttp = CreateObject("MSXML2.ServerXMLHTTP")
		Else
			Set xmlhttp = HttpTransport
		End If
		If Err.Number = 0 Then xmlhttp.setTimeouts 10000, 10000, 30000, 30000
		If Err.Number = 0 Then xmlhttp.open method, url, False
		If Err.Number = 0 And method = "POST" Then
			xmlhttp.setRequestHeader "Content-Type", "application/json; charset=UTF-8"
		End If
		If Err.Number = 0 Then xmlhttp.send body
		If Err.Number = 0 Then status = xmlhttp.status
		If Err.Number <> 0 Then
			ErrorMessage = Trim(Replace(Replace(Err.Description, vbCr, ""), vbLf, "")) & " [0x" & Hex(Err.Number) & "]"
		ElseIf status < 200 Or status >= 300 Then
			ErrorMessage = "HTTP " & status & " from " & url
			detail = Left(Trim(xmlhttp.responseText), 200)
			If Err.Number = 0 And Len(detail) > 0 Then ErrorMessage = ErrorMessage & ": " & detail
		Else
			Request = Trim(xmlhttp.responseText)
			If Err.Number <> 0 Then
				ErrorMessage = Trim(Replace(Replace(Err.Description, vbCr, ""), vbLf, "")) & " [0x" & Hex(Err.Number) & "]"
				Request = Null
			ElseIf Len(Request) = 0 Then
				ErrorMessage = "Empty HTTP response from " & url
				Request = Null
			End If
		End If
		Err.Clear
		On Error GoTo 0
		Set xmlhttp = Nothing
	End Function

	' JSON array or object parameters are sent as-is; other values become the legacy [[account]] parameter.
	Private Function Exec(ByVal method, ByVal parameters, ByVal id)
		Dim json, postdata, first
		Set json = New VbsJson
		postdata = "{""jsonrpc"":""2.0"",""method"":" & json.Encode(method) & ","
		If parameters <> "" Then
			first = Left(Trim(parameters), 1)
			If first = "[" Or first = "{" Then
				postdata = postdata & """params"":" & parameters & ","
			Else
				postdata = postdata & """params"":[[" & json.Encode(parameters) & "]],"
			End If
		End If
		postdata = postdata & """id"":" & json.Encode(id) & "}"
		Exec = Request("POST", Node, postdata)
	End Function

	' get account
	Public Function GetAccount(id)
		Dim response, accounts
		Set GetAccount = Nothing
		Set CachedAccountData = Nothing
		Set response = GetDynamicGlobalProperties("get_accounts", id, 0)
		If response Is Nothing Then Exit Function
		If Not IsArray(response("result")) Then
			ErrorMessage = "Invalid account result: expected an array."
			Exit Function
		End If
		accounts = response("result")
		If UBound(accounts) >= 0 Then
			If TypeName(accounts(0)) = "Dictionary" Then
				Set GetAccount = accounts(0)
				Set CachedAccountData = accounts(0)
				Exit Function
			End If
		End If
		ErrorMessage = "Account not found or invalid account response: " & id
	End Function

	Private Function DecodeObject(ByVal text)
		Dim json, response, objectStart, failed
		Set DecodeObject = Nothing
		Set objectStart = New RegExp
		objectStart.Pattern = "^\s*\{"
		If VarType(text) = vbString Then
			failed = Not objectStart.Test(text)
		Else
			failed = True
		End If
		If failed Then
			ErrorMessage = "Expected a JSON object."
			Exit Function
		End If
		Set json = New VbsJson
		On Error Resume Next
		Set response = json.Decode(text)
		failed = Err.Number <> 0
		If failed Then ErrorMessage = "Invalid JSON: " & Err.Description
		Err.Clear
		On Error GoTo 0
		If Not failed Then Set DecodeObject = response
	End Function

	' RPC result that must be a JSON object
	Private Function ResultObject(ByVal api, ByVal params, ByVal id)
		Dim response
		Set ResultObject = Nothing
		Set response = GetDynamicGlobalProperties(api, params, id)
		If response Is Nothing Then Exit Function
		If TypeName(response("result")) = "Dictionary" Then
			Set ResultObject = response("result")
		Else
			ErrorMessage = "Unexpected RPC result for " & api & "."
		End If
	End Function

	' RPC result that must be a JSON array
	Private Function ResultArray(ByVal api, ByVal params)
		Dim response
		ResultArray = Null
		Set response = GetDynamicGlobalProperties(api, params, 1)
		If response Is Nothing Then Exit Function
		If IsArray(response("result")) Then
			ResultArray = response("result")
		Else
			ErrorMessage = "Unexpected RPC result for " & api & "."
		End If
	End Function

	' get_dynamic_global_properties
	Public Function GetDynamicGlobalProperties(ByVal api, ByVal params, ByVal id)
		Dim r, json, response, summary
		Set GetDynamicGlobalProperties = Nothing
		r = Exec(api, params, id)
		If IsNull(r) Then Exit Function
		Set response = DecodeObject(r)
		If response Is Nothing Then Exit Function
		If response.Exists("error") Then
			' The node's one-line message comes first; the whole error object can be kilobytes long.
			summary = ""
			If TypeName(response("error")) = "Dictionary" Then
				If response("error").Exists("message") Then summary = response("error")("message") & " "
			End If
			Set json = New VbsJson
			ErrorMessage = "RPC error: " & summary & json.Encode(response("error"))
		ElseIf Not response.Exists("result") Then
			ErrorMessage = "RPC response has no result."
		ElseIf IsNull(response("result")) Then
			ErrorMessage = "RPC result is null."
		Else
			Set GetDynamicGlobalProperties = response
		End If
	End Function

	Public Function GetDynamicGlobalPeroperties(ByVal api, ByVal params, ByVal id)
		Set GetDynamicGlobalPeroperties = GetDynamicGlobalProperties(api, params, id)
	End Function

	' check cache
	Private Function CacheAvailable(id)
		' disable cache manually
		If Cache = False Then
			CacheAvailable = False
			Exit Function
		End If
		If CachedAccountData is Nothing Then
			CacheAvailable = False
			Exit Function
		End If
		CacheAvailable = LCase(id) = LCase(CachedAccountData("name"))
	End Function

	Private Function AccountData(id)
		If CacheAvailable(id) Then
			ErrorMessage = ""
			Set AccountData = CachedAccountData
		Else
			Set AccountData = GetAccount(id)
		End If
	End Function

	' get witness votes
	Public Function GetAccount_WitnessVotes(id)
		Dim acc
		Set acc = AccountData(id)
		If acc Is Nothing Then
			GetAccount_WitnessVotes = Null
			Exit Function
		End If
		GetAccount_WitnessVotes = acc("witness_votes")
	End Function

	' get profile text string
	Public Function GetAccount_Profile(id)
		Dim acc
		Set acc = AccountData(id)
		If acc Is Nothing Then
			GetAccount_Profile = Null
			Exit Function
		End If
		If Trim(acc("json_metadata")) = "" Then
			GetAccount_Profile = ""
			Exit Function
		End If
		Dim metadata, profile
		Set metadata = DecodeObject(acc("json_metadata"))
		If metadata Is Nothing Then
			GetAccount_Profile = Null
			Exit Function
		End If
		GetAccount_Profile = ""
		If Not metadata.Exists("profile") Then Exit Function
		If TypeName(metadata("profile")) <> "Dictionary" Then
			ErrorMessage = "Account profile must be an object."
			GetAccount_Profile = Null
			Exit Function
		End If
		Set profile = metadata("profile")
		If profile.Exists("about") Then GetAccount_Profile = profile("about")
	End Function

	' get voting power; legacy voting_power regenerates 20% per day from the UTC last_vote_time
	Public Function GetAccount_VotingPower(id)
		Dim acc
		Set acc = AccountData(id)
		If acc Is Nothing Then
			GetAccount_VotingPower = Null
			Exit Function
		End If
		Dim vp, last_vote_time, sec
		vp = ToNumber(acc("voting_power"))
		last_vote_time = ParseTimestamp(acc("last_vote_time"))
		sec = DateDiff("s", last_vote_time, UtcNow())
		Dim regen
		regen = sec * 10000 / 86400 / 5
		Dim total_vp
		total_vp = (vp + regen) / 100
		If total_vp >= 100 Then
			total_vp = 100
		End If
		GetAccount_VotingPower = total_vp
	End Function

	' get vesting shares
	Public Function GetAccount_VestingShares(id)
		Dim acc
		Set acc = AccountData(id)
		If acc Is Nothing Then
			GetAccount_VestingShares = Null
			Exit Function
		End If
		GetAccount_VestingShares = Replace(acc("vesting_shares"), " VESTS", "")
	End Function

	' get delegated vesting shares
	Public Function GetAccount_DelegatedVestingShares(id)
		Dim acc
		Set acc = AccountData(id)
		If acc Is Nothing Then
			GetAccount_DelegatedVestingShares = Null
			Exit Function
		End If
		GetAccount_DelegatedVestingShares = Replace(acc("delegated_vesting_shares"), " VESTS", "")
	End Function

	' get received_vesting_shares
	Public Function GetAccount_ReceivedVestingShares(id)
		Dim acc
		Set acc = AccountData(id)
		If acc Is Nothing Then
			GetAccount_ReceivedVestingShares = Null
			Exit Function
		End If
		GetAccount_ReceivedVestingShares = Replace(acc("received_vesting_shares"), " VESTS", "")
	End Function

	' convert vests to sp
	Public Function VestsToSp(vests)
		VestsToSp = Vests_To_Steem(vests)
	End Function

	' get effective sp: own + received - delegated
	Public Function GetAccount_EffectiveSteemPower(id)
		Dim vests
		vests = GetAccountVests(id)
		If IsNull(vests) Then
			GetAccount_EffectiveSteemPower = Null
		Else
			GetAccount_EffectiveSteemPower = Vests_To_Steem(vests)
		End If
	End Function

	' get reputation score, e.g. 69.833 for a raw reputation of 95832978796820
	Public Function GetAccount_Reputation(id)
		Dim acc, fmt
		Set acc = AccountData(id)
		If acc Is Nothing Then
			GetAccount_Reputation = Null
			Exit Function
		End If
		Set fmt = New Formatter
		GetAccount_Reputation = fmt.Reputation(acc("reputation"))
	End Function

	' call api from steemdb
	Private Function Exec_SteemDB(ByVal method, ByVal parameters)
		Dim URL
		URL = "https://steemdb.com/api/" + Trim(method) + "?" + Trim(parameters)
		Exec_SteemDB = Request("GET", URL, "")
	End Function

	' check cache for steemdb
	Private Function CacheAvailableSteemDB(id)
		' disable cache manually
		If Cache = False Then
			CacheAvailableSteemDB = False
			Exit Function
		End If
		If IsNull(CachedAccountData_SteemDB) Then
			CacheAvailableSteemDB = False
			Exit Function
		End If
		CacheAvailableSteemDB = LCase(id) = LCase(CachedSteemDBId)
	End Function

	Private Function GetSteemDBField(ByVal id, ByVal field)
		Dim r, json, data, record
		GetSteemDBField = Null
		ErrorMessage = ""
		If CacheAvailableSteemDB(id) Then
			r = CachedAccountData_SteemDB
		Else
			r = Trim(Exec_SteemDB("accounts", "account=" + id))
		End If
		If IsNull(r) Then Exit Function
		Set json = New VbsJson
		On Error Resume Next
		data = json.Decode(r)
		If Err.Number <> 0 Then
			ErrorMessage = "Invalid SteemDB JSON: " & Err.Description
		End If
		Err.Clear
		On Error GoTo 0
		Set record = Nothing
		If IsArray(data) Then
			If UBound(data) >= 0 Then
				If TypeName(data(0)) = "Dictionary" Then Set record = data(0)
			End If
		End If
		If record Is Nothing Then
			If ErrorMessage = "" Then ErrorMessage = "SteemDB account not found: " & id
		ElseIf Not record.Exists(field) Then
			ErrorMessage = "SteemDB response is missing field: " & field
		Else
			CachedAccountData_SteemDB = r
			CachedSteemDBId = id
			GetSteemDBField = record(field)
			Exit Function
		End If
		CachedAccountData_SteemDB = Null
		CachedSteemDBId = ""
	End Function

	Private Function FollowCount(ByVal id, ByVal field)
		Dim json, result
		FollowCount = Null
		Set json = New VbsJson
		Set result = ResultObject("condenser_api.get_follow_count", "[" & json.Encode(CStr(id)) & "]", 1)
		If result Is Nothing Then Exit Function
		If result.Exists(field) Then
			FollowCount = result(field)
		Else
			ErrorMessage = "Follow count result is missing field: " & field
		End If
	End Function

	' condenser_api follow pages are inclusive: each later page starts with the previous page's last account.
	Private Function FollowList(ByVal id, ByVal method, ByVal field)
		Const PAGE_SIZE = 1000
		Dim json, names, start, page, item, name, count
		FollowList = Null
		Set json = New VbsJson
		Set names = CreateObject("Scripting.Dictionary")
		start = ""
		Do
			page = ResultArray(method, "[" & json.Encode(CStr(id)) & "," & json.Encode(start) & ",""blog""," & PAGE_SIZE & "]")
			If IsNull(page) Then Exit Function
			count = 0
			For Each item In page
				name = Empty
				If TypeName(item) = "Dictionary" Then
					If item.Exists(field) Then name = item(field)
				End If
				If IsEmpty(name) Then
					ErrorMessage = "Follow list entry is missing field: " & field
					Exit Function
				End If
				If Not names.Exists(name) Then names.Add name, True
				count = count + 1
			Next
			If count < PAGE_SIZE Or name = start Then Exit Do
			start = name
		Loop
		FollowList = names.Keys
	End Function

	' get followers list
	Public Function GetAccount_Followers(ByVal id)
		GetAccount_Followers = FollowList(id, "condenser_api.get_followers", "follower")
	End Function

	' get following list
	Public Function GetAccount_Following(ByVal id)
		GetAccount_Following = FollowList(id, "condenser_api.get_following", "following")
	End Function

	' get following count
	Public Function GetAccount_FollowingCount(ByVal id)
		GetAccount_FollowingCount = FollowCount(id, "following_count")
	End Function

	' get followers count
	Public Function GetAccount_FollowersCount(ByVal id)
		GetAccount_FollowersCount = FollowCount(id, "follower_count")
	End Function

	' get followers mvest; only SteemDB provides this metric
	Public Function GetAccount_FollowersMVest(ByVal id)
		GetAccount_FollowersMVest = GetSteemDBField(id, "followers_mvest")
	End Function

	' get recovery_account
	Public Function GetAccount_Recovery(ByVal id)
		Dim acc
		Set acc = AccountData(id)
		If acc Is Nothing Then
			GetAccount_Recovery = Null
		Else
			GetAccount_Recovery = acc("recovery_account")
		End If
	End Function
	' liquid or savings balance as a number of STEEM or SBD
	Private Function AccountAmount(id, field)
		Dim acc
		AccountAmount = Null
		Set acc = AccountData(id)
		If acc Is Nothing Then Exit Function
		If acc.Exists(field) Then
			AccountAmount = AssetAmount(acc(field), 3)
		Else
			ErrorMessage = "Account is missing field: " & field
		End If
	End Function

	' get liquid STEEM
	Public Function GetAccount_Balance(id)
		GetAccount_Balance = AccountAmount(id, "balance")
	End Function

	' get liquid SBD
	Public Function GetAccount_SbdBalance(id)
		GetAccount_SbdBalance = AccountAmount(id, "sbd_balance")
	End Function

	' get STEEM in savings
	Public Function GetAccount_SavingsBalance(id)
		GetAccount_SavingsBalance = AccountAmount(id, "savings_balance")
	End Function

	' get SBD in savings
	Public Function GetAccount_SavingsSbdBalance(id)
		GetAccount_SavingsSbdBalance = AccountAmount(id, "savings_sbd_balance")
	End Function

	' get resource credits as a percentage; the RC manabar regenerates fully in five days
	Public Function GetAccount_ResourceCredits(id)
		Const REGENERATION_SECONDS = 432000
		Dim json, result, accounts, account, manabar, valid, maximum, current
		GetAccount_ResourceCredits = Null
		Set json = New VbsJson
		Set result = ResultObject("rc_api.find_rc_accounts", "{""accounts"":[" & json.Encode(CStr(id)) & "]}", 1)
		If result Is Nothing Then Exit Function
		If result.Exists("rc_accounts") Then accounts = result("rc_accounts")
		If Not IsArray(accounts) Then
			ErrorMessage = "Unexpected RPC result for rc_api.find_rc_accounts."
			Exit Function
		End If
		If UBound(accounts) < 0 Then
			ErrorMessage = "Resource credit account not found: " & id
			Exit Function
		End If
		valid = False
		If TypeName(accounts(0)) = "Dictionary" Then
			Set account = accounts(0)
			If account.Exists("rc_manabar") Then valid = (TypeName(account("rc_manabar")) = "Dictionary")
		End If
		If Not valid Then
			ErrorMessage = "Unexpected RPC result for rc_api.find_rc_accounts."
			Exit Function
		End If
		Set manabar = account("rc_manabar")
		maximum = ToNumber(account("max_rc"))
		If maximum <= 0 Then
			ErrorMessage = "Account has no resource credits: " & id
			Exit Function
		End If
		current = ToNumber(manabar("current_mana")) + _
			(DateDiff("s", DateSerial(1970, 1, 1), UtcNow()) - ToNumber(manabar("last_update_time"))) * maximum / REGENERATION_SECONDS
		If current > maximum Then current = maximum
		GetAccount_ResourceCredits = current / maximum * 100
	End Function

	' get the account's latest posts, newest first, without reblogs; limit is 1 to 100
	Public Function GetAccount_Posts(id, limit)
		Dim json
		Set json = New VbsJson
		GetAccount_Posts = ResultArray("condenser_api.get_discussions_by_author_before_date", _
			"[" & json.Encode(CStr(id)) & ","""",""2100-01-01T00:00:00""," & json.Encode(CLng(limit)) & "]")
	End Function

	' get a post or comment; Nothing if it does not exist
	Public Function GetContent(author, permlink)
		Dim json, post
		Set GetContent = Nothing
		Set json = New VbsJson
		Set post = ResultObject("condenser_api.get_content", "[" & json.Encode(CStr(author)) & "," & json.Encode(CStr(permlink)) & "]", 1)
		If post Is Nothing Then Exit Function
		If post("author") = "" Then
			ErrorMessage = "Content not found: @" & author & "/" & permlink
		Else
			Set GetContent = post
		End If
	End Function

	' get the votes on a post or comment as an array of vote objects
	Public Function GetActiveVotes(author, permlink)
		Dim json
		Set json = New VbsJson
		GetActiveVotes = ResultArray("condenser_api.get_active_votes", "[" & json.Encode(CStr(author)) & "," & json.Encode(CStr(permlink)) & "]")
	End Function

	' dynamic global properties; explicit {} params avoid intermittent "Bad Cast" errors from api.steemit.com
	Private Function DynamicGlobalProperties()
		Set DynamicGlobalProperties = ResultObject("database_api.get_dynamic_global_properties", "{}", 1)
	End Function

	' get the latest block number
	Public Function GetHeadBlockNumber
		Dim props
		GetHeadBlockNumber = Null
		Set props = DynamicGlobalProperties()
		If props Is Nothing Then Exit Function
		If props.Exists("head_block_number") Then
			GetHeadBlockNumber = props("head_block_number")
		Else
			ErrorMessage = "Dynamic global properties are missing head_block_number."
		End If
	End Function

	' get a block; Nothing if it has not been produced yet
	Public Function GetBlock(num)
		Dim block
		Set block = ResultObject("condenser_api.get_block", "[" & CLng(num) & "]", 1)
		If block Is Nothing And ErrorMessage = "RPC result is null." Then ErrorMessage = "Block not found: " & num
		Set GetBlock = block
	End Function

	' get a witness; Nothing if the account is not a witness
	Public Function GetWitness(id)
		Dim json, witness
		Set json = New VbsJson
		Set witness = ResultObject("condenser_api.get_witness_by_account", "[" & json.Encode(CStr(id)) & "]", 1)
		If witness Is Nothing And ErrorMessage = "RPC result is null." Then ErrorMessage = "Witness not found: " & id
		Set GetWitness = witness
	End Function

	' vote with a posting key; weight is a percentage from -100 (downvote) to 100, and 0 removes a vote
	Public Function Vote(voter, author, permlink, weight, wif)
		Dim data, percent, failed
		Set Vote = Nothing
		On Error Resume Next
		percent = ToNumber(weight)
		failed = Err.Number <> 0
		Err.Clear
		On Error GoTo 0
		If Not failed Then failed = IsNull(percent)
		If Not failed Then failed = Abs(percent) > 100
		If failed Then
			ErrorMessage = "Vote weight must be a number from -100 to 100."
			Exit Function
		End If
		Set data = CreateObject("Scripting.Dictionary")
		data.Add "voter", CStr(voter)
		data.Add "author", CStr(author)
		data.Add "permlink", CStr(permlink)
		data.Add "weight", CLng(Round(percent * 100))
		Set Vote = SignAndBroadcast(Array("vote", data), wif)
	End Function

	' post or reply with a posting key; a new post has an empty parentAuthor and its category as parentPermlink
	Public Function Comment(author, permlink, parentAuthor, parentPermlink, title, body, jsonMetadata, wif)
		Dim data
		Set data = CreateObject("Scripting.Dictionary")
		data.Add "parent_author", CStr(parentAuthor)
		data.Add "parent_permlink", CStr(parentPermlink)
		data.Add "author", CStr(author)
		data.Add "permlink", CStr(permlink)
		data.Add "title", CStr(title)
		data.Add "body", CStr(body)
		data.Add "json_metadata", CStr(jsonMetadata)
		Set Comment = SignAndBroadcast(Array("comment", data), wif)
	End Function

	' Builds a transaction that expires 60 seconds after the head block, signs it locally, and broadcasts
	' it unless DryRun is set. The private key is never sent or stored.
	Private Function SignAndBroadcast(operation, wif)
		Dim chainCheck, props, tx, signer, signature, failed, json
		Set SignAndBroadcast = Nothing
		Set chainCheck = New RegExp
		chainCheck.Pattern = "^[0-9a-f]{64}$"
		If Not chainCheck.Test(SteemChainId) Then
			ErrorMessage = "ChainId must be 64 hexadecimal characters."
			Exit Function
		End If
		Set props = DynamicGlobalProperties()
		If props Is Nothing Then Exit Function
		If Len(props("head_block_id")) < 16 Or Len(props("time")) < 19 Then
			ErrorMessage = "Dynamic global properties have no head block."
			Exit Function
		End If
		Set tx = CreateObject("Scripting.Dictionary")
		On Error Resume Next
		tx.Add "ref_block_num", props("head_block_number") And 65535
		If Err.Number = 0 Then tx.Add "ref_block_prefix", LittleEndian32(Mid(props("head_block_id"), 9, 8))
		If Err.Number = 0 Then tx.Add "expiration", FormatTimestamp(DateAdd("s", 60, ParseTimestamp(props("time"))))
		failed = Err.Number <> 0
		If failed Then ErrorMessage = Err.Description
		Err.Clear
		On Error GoTo 0
		If failed Then Exit Function
		tx.Add "operations", Array(operation)
		tx.Add "extensions", Array()
		Set signer = New SteemSigner
		On Error Resume Next
		signature = signer.SignTransaction(tx, wif, SteemChainId)
		failed = Err.Number <> 0
		If failed Then ErrorMessage = Err.Description
		Err.Clear
		On Error GoTo 0
		If failed Then Exit Function
		tx.Add "signatures", Array(signature)
		If UseDryRun Then
			Set SignAndBroadcast = tx
		Else
			Set json = New VbsJson
			Set SignAndBroadcast = ResultObject("condenser_api.broadcast_transaction_synchronous", "[" & AsciiJson(json.Encode(tx)) & "]", 1)
		End If
	End Function

	' steem_per_mvests; historical unit: STEEM per 1,000 VESTS (multiply by 1,000 for STEEM per million VESTS)
	Public Function Steem_Per_MVests
		Dim rr, fund, shares
		Steem_Per_MVests = Null
		Set rr = DynamicGlobalProperties()
		If rr Is Nothing Then Exit Function
		fund = AssetAmount(rr("total_vesting_fund_steem"), 3)
		shares = AssetAmount(rr("total_vesting_shares"), 6)
		If shares > 0 Then
			Steem_Per_MVests = fund / shares * 1e3
		Else
			ErrorMessage = "Dynamic global properties have no vesting shares."
		End If
	End Function

	' vests to steem
	Public Function Vests_To_Steem(vests)
		Dim spm
		Vests_To_Steem = Null
		If IsNull(vests) Then Exit Function
		spm = Steem_Per_MVests()
		If Not IsNull(spm) Then Vests_To_Steem = ToNumber(vests) / 1e3 * spm
	End Function

	' steem to vests
	Public Function Steem_To_Vests(Sp)
		Dim spm
		Steem_To_Vests = Null
		If IsNull(Sp) Then Exit Function
		spm = Steem_Per_MVests()
		If Not IsNull(spm) Then Steem_To_Vests = ToNumber(Sp) * 1e3 / spm
	End Function

	Private Function RewardFund()
		Set RewardFund = ResultObject("call", "[""database_api"",""get_reward_fund"",[""post""]]", 0)
	End Function

	' get reward fund
	Public Function GetRewardFund
		Dim fund
		GetRewardFund = Null
		Set fund = RewardFund()
		If Not fund Is Nothing Then GetRewardFund = Replace(fund("reward_balance"), " STEEM", "")
	End Function

	' get recent claims
	Public Function GetRecentClaims
		Dim fund
		GetRecentClaims = Null
		Set fund = RewardFund()
		If Not fund Is Nothing Then GetRecentClaims = fund("recent_claims")
	End Function

	' get account vests: own + received - delegated
	Public Function GetAccountVests(id)
		Dim acc
		Set acc = AccountData(Trim(id))
		If acc Is Nothing Then
			GetAccountVests = Null
			Exit Function
		End If
		GetAccountVests = ToNumber(acc("vesting_shares")) + _
						  ToNumber(acc("received_vesting_shares")) - _
						  ToNumber(acc("delegated_vesting_shares"))
	End Function

	' get current median history price
	Public Function GetMedianPrice
		Dim rr
		GetMedianPrice = Null
		Set rr = ResultObject("call", "[""database_api"",""get_current_median_history_price"",[]]", 1)
		If rr Is Nothing Then Exit Function
		GetMedianPrice = AssetAmount(rr("base"), 3) / AssetAmount(rr("quote"), 3)
	End Function

	' get account upvote value
	Public Function GetAccount_UpvoteValue(id, vp, weight)
		Dim power, total_vests, rshares, fund, sbd_median_price
		GetAccount_UpvoteValue = Null
		total_vests = GetAccountVests(id)
		If IsNull(total_vests) Then Exit Function
		Set fund = RewardFund()
		If fund Is Nothing Then Exit Function
		sbd_median_price = GetMedianPrice
		If IsNull(sbd_median_price) Then Exit Function
		power = (100 * vp * 100 * weight / 1e4 + 49) / 50
		rshares = power * total_vests * 1e6 / 1e4
		GetAccount_UpvoteValue = rshares / ToNumber(fund("recent_claims")) * ToNumber(fund("reward_balance")) * sbd_median_price
	End Function

	' parse "1.234 SBD", a number, or an appbase asset object, independent of the Windows locale
	Public Function ParseAmount(value)
		ParseAmount = AssetAmount(value, 3)
	End Function

	' Chain amounts always use "." decimals, e.g. "1.234 STEEM"; CDbl alone follows the Windows locale.
	Private Function ToNumber(ByVal value)
		Dim text, sample
		If IsNull(value) Then
			ToNumber = Null
		ElseIf VarType(value) = vbString Then
			text = Trim(value)
			If InStr(text, " ") > 0 Then text = Left(text, InStr(text, " ") - 1)
			sample = CStr(1.5)
			ToNumber = CDbl(Replace(text, ".", Mid(sample, 2, Len(sample) - 2)))
		Else
			ToNumber = CDbl(value)
		End If
	End Function

	' Assets are legacy strings ("1.000 STEEM") or appbase objects ({"amount":"1000","precision":3}).
	Private Function AssetAmount(ByVal asset, ByVal defaultPrecision)
		Dim precision
		If IsObject(asset) Then
			precision = defaultPrecision
			If asset.Exists("precision") Then precision = asset("precision")
			AssetAmount = ToNumber(asset("amount")) / 10 ^ precision
		Else
			AssetAmount = ToNumber(asset)
		End If
	End Function

	' Chain timestamps are UTC strings such as 2018-11-06T12:34:56.
	Private Function ParseTimestamp(ByVal text)
		ParseTimestamp = DateSerial(Mid(text, 1, 4), Mid(text, 6, 2), Mid(text, 9, 2)) + _
			TimeSerial(Mid(text, 12, 2), Mid(text, 15, 2), Mid(text, 18, 2))
	End Function

	Private Function FormatTimestamp(moment)
		FormatTimestamp = Year(moment) & "-" & Right("0" & Month(moment), 2) & "-" & Right("0" & Day(moment), 2) & "T" & _
			Right("0" & Hour(moment), 2) & ":" & Right("0" & Minute(moment), 2) & ":" & Right("0" & Second(moment), 2)
	End Function

	' little-endian 32-bit value of 8 hex characters, e.g. bytes 4 to 7 of a block id
	Private Function LittleEndian32(hex)
		LittleEndian32 = CLng("&H" & Mid(hex, 1, 2)) + CLng("&H" & Mid(hex, 3, 2)) * 256 + _
			CLng("&H" & Mid(hex, 5, 2)) * 65536 + CDbl(CLng("&H" & Mid(hex, 7, 2))) * 16777216
	End Function

	' Escapes non-ASCII characters so the request body does not depend on how MSXML encodes strings.
	Private Function AsciiJson(text)
		Dim parts, i, code
		If Len(text) = 0 Then
			AsciiJson = ""
			Exit Function
		End If
		ReDim parts(Len(text) - 1)
		For i = 1 To Len(text)
			code = AscW(Mid(text, i, 1)) And 65535
			If code > 127 Then
				parts(i - 1) = "\u" & LCase(Right("000" & Hex(code), 4))
			Else
				parts(i - 1) = Mid(text, i, 1)
			End If
		Next
		AsciiJson = Join(parts, "")
	End Function

	' Falls back to local time if WMI date conversion is unavailable.
	Private Function UtcNow()
		Dim clock
		UtcNow = Now
		On Error Resume Next
		Set clock = CreateObject("WbemScripting.SWbemDateTime")
		clock.SetVarDate Now, True
		If Err.Number = 0 Then UtcNow = clock.GetVarDate(False)
		Err.Clear
		On Error GoTo 0
	End Function
End Class
