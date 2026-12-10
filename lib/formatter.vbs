' Formatter

Option Explicit

Class Formatter

	' Return Log() scale reputation
	Public Function Reputation(ByVal rep)
		Dim v
		rep = Int(rep)
		v = 0
		If Abs(rep) > 0 Then v = Log(Abs(rep))/Log(10) - 9
		If v < 0 Then v = 0
		If (rep < 0) Then
			v = -v
		End If
		Reputation = v * 9 + 25
	End Function

End Class
