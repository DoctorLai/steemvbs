' test GetAccount_Posts, GetContent and GetActiveVotes

Dim SteemIt
Set SteemIt = New Steem

Dim posts
posts = SteemIt.GetAccount_Posts("justyy", 3)
AssertNotNull posts, "GetAccount_Posts: " & SteemIt.GetError
AssertTrue UBound(posts) >= 0 And UBound(posts) <= 2, "GetAccount_Posts should return one to three posts"
AssertEqual posts(0)("author"), "justyy", "posts should be authored by justyy"

Dim post
Set post = SteemIt.GetContent("justyy", posts(0)("permlink"))
AssertTrue Not post Is Nothing, "GetContent: " & SteemIt.GetError
AssertEqual post("permlink"), posts(0)("permlink"), "content should match the latest post"

Dim votes
votes = SteemIt.GetActiveVotes("justyy", posts(0)("permlink"))
AssertTrue IsArray(votes), "GetActiveVotes: " & SteemIt.GetError

Set post = SteemIt.GetContent("justyy", "steemvbs-missing-post")
AssertTrue post Is Nothing, "a missing post should return Nothing"

Set SteemIt = Nothing
