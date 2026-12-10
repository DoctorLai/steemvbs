' cscript.exe //nologo steem.wsf examples\chain.vbs
Dim SteemIt, head, block, witness
Set SteemIt = New Steem

head = SteemIt.GetHeadBlockNumber
If IsNull(head) Then
	WScript.Echo SteemIt.GetError
	WScript.Quit 1
End If

Set block = SteemIt.GetBlock(head)
If Not block Is Nothing Then
	WScript.Echo "Block " & head & " was signed by " & block("witness") & " at " & block("timestamp") & " UTC."
End If

Set witness = SteemIt.GetWitness("justyy")
If witness Is Nothing Then
	WScript.Echo SteemIt.GetError
Else
	WScript.Echo "Witness justyy runs version " & witness("running_version") & " and has missed " & witness("total_missed") & " blocks."
End If
