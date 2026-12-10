' test GetHeadBlockNumber, GetBlock and GetWitness

Dim SteemIt
Set SteemIt = New Steem

Dim Util
Set Util = New Utility

Dim head
head = SteemIt.GetHeadBlockNumber
AssertNotNull head, "GetHeadBlockNumber: " & SteemIt.GetError
' Block 112,075,512 was produced on 2026-12-10.
AssertTrue head > 112000000, "the head block number only increases"

Dim block
Set block = SteemIt.GetBlock(head - 1)
AssertTrue Not block Is Nothing, "GetBlock: " & SteemIt.GetError
AssertTrue IsEmpty(Util.ValidateAccountName(block("witness"))), "blocks should be signed by a witness account"

Dim witness
Set witness = SteemIt.GetWitness("justyy")
AssertTrue Not witness Is Nothing, "GetWitness: " & SteemIt.GetError
AssertEqual witness("owner"), "justyy", "witness owner"

Set SteemIt = Nothing
Set Util = Nothing
