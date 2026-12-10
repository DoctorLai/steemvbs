' cscript.exe //nologo steem.wsf examples\posts.vbs
Dim SteemIt, posts, post, votes
Set SteemIt = New Steem

posts = SteemIt.GetAccount_Posts("justyy", 5)
If IsNull(posts) Then
	WScript.Echo SteemIt.GetError
	WScript.Quit 1
End If
If UBound(posts) < 0 Then
	WScript.Echo "No posts."
	WScript.Quit 0
End If

For Each post In posts
	WScript.Echo post("created") & " UTC  " & post("title")
	' Post lists include active_votes and children (comments) but not net_votes, which GetContent returns.
	WScript.Echo "    pending payout: " & SteemIt.ParseAmount(post("pending_payout_value")) & " SBD, votes: " & (UBound(post("active_votes")) + 1) & ", comments: " & post("children")
	WScript.Echo "    https://steemit.com/@" & post("author") & "/" & post("permlink")
Next

votes = SteemIt.GetActiveVotes(posts(0)("author"), posts(0)("permlink"))
If Not IsNull(votes) Then WScript.Echo "GetActiveVotes: " & (UBound(votes) + 1) & " votes on the latest post."
