Dim SteemIt
Set SteemIt = New Steem

Dim r, rr
Set r = SteemIt.GetDynamicGlobalProperties("call", "[""database_api"",""get_current_median_history_price"",[]]", 1)
If r Is Nothing Then
	WScript.Echo SteemIt.GetError
	WScript.Quit 1
End If
Set rr = r("result")
WScript.Echo Replace(rr("base"), " SBD", "") / Replace(rr("quote"), " STEEM", "")
