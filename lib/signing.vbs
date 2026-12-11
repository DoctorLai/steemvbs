' SteemVBS transaction signing
' SHA-256, HMAC-SHA-256, secp256k1 ECDSA with RFC 6979 nonces, WIF private keys, and Steem's
' binary serialization of vote and comment transactions. Byte strings are lowercase hex.

Option Explicit

Class SteemSigner

	' 256-bit integers are arrays of 16 limbs of 16 bits, least significant first, held in Doubles.
	' A column of 16 limb products stays below 2^36, well within a Double's 53-bit integer range.
	Private FieldP, OrderN, HalfN, GX, GY, FoldP, FoldN, FoldPTop, FoldNTop, PMinus2, NMinus2
	Private ShaK(63), ShaH(7), Pow2(32)

	Private Sub Class_Initialize()
		Dim i, words
		For i = 0 To 32
			Pow2(i) = 2 ^ i
		Next
		FieldP = FromHex("fffffffffffffffffffffffffffffffffffffffffffffffffffffffefffffc2f")
		OrderN = FromHex("fffffffffffffffffffffffffffffffebaaedce6af48a03bbfd25e8cd0364141")
		GX = FromHex("79be667ef9dcbbac55a06295ce870b07029bfcdb2dce28d959f2815b16f81798")
		GY = FromHex("483ada7726a3c4655da4fbfc0e1108a8fd17b448a68554199c47d08ffb10d4b8")
		' Both moduli are just below 2^256, so x mod m folds the high limbs back in as high * (2^256 - m).
		FoldP = SubRaw(Small(0), FieldP)
		FoldN = SubRaw(Small(0), OrderN)
		FoldPTop = TopLimb(FoldP)
		FoldNTop = TopLimb(FoldN)
		HalfN = ShiftRight(OrderN)
		PMinus2 = SubRaw(FieldP, Small(2))
		NMinus2 = SubRaw(OrderN, Small(2))
		words = Split("428a2f98 71374491 b5c0fbcf e9b5dba5 3956c25b 59f111f1 923f82a4 ab1c5ed5 " & _
			"d807aa98 12835b01 243185be 550c7dc3 72be5d74 80deb1fe 9bdc06a7 c19bf174 " & _
			"e49b69c1 efbe4786 0fc19dc6 240ca1cc 2de92c6f 4a7484aa 5cb0a9dc 76f988da " & _
			"983e5152 a831c66d b00327c8 bf597fc7 c6e00bf3 d5a79147 06ca6351 14292967 " & _
			"27b70a85 2e1b2138 4d2c6dfc 53380d13 650a7354 766a0abb 81c2c92e 92722c85 " & _
			"a2bfe8a1 a81a664b c24b8b70 c76c51a3 d192e819 d6990624 f40e3585 106aa070 " & _
			"19a4c116 1e376c08 2748774c 34b0bcb5 391c0cb3 4ed8aa4a 5b9cca4f 682e6ff3 " & _
			"748f82ee 78a5636f 84c87814 8cc70208 90befffa a4506ceb bef9a3f7 c67178f2")
		For i = 0 To 63
			ShaK(i) = CLng("&H" & UCase(words(i)))
		Next
		words = Split("6a09e667 bb67ae85 3c6ef372 a54ff53a 510e527f 9b05688c 1f83d9ab 5be0cd19")
		For i = 0 To 7
			ShaH(i) = CLng("&H" & UCase(words(i)))
		Next
	End Sub

	' Signs a transaction (condenser JSON form) for a chain; returns the compact signature as hex.
	Public Function SignTransaction(tx, wif, chainIdHex)
		SignTransaction = SignDigest(Sha256(LCase(chainIdHex) & SerializeTransaction(tx)), PrivateKeyFromWif(wif))
	End Function

	' Returns Steem's 65-byte compact signature (recovery header, r, s) as 130 hex characters.
	' Nonces follow RFC 6979; candidates whose signature is not canonical are skipped as in its step 3.2.h.3.
	Public Function SignDigest(digestHex, privateKeyHex)
		Dim d, e, x, h1, v, k, nonce, point, r, s, recid, rHex, sHex
		d = FromHex(privateKeyHex)
		If IsZero(d) Or Compare(d, OrderN) >= 0 Then Err.Raise 5, "SteemSigner", "Invalid private key."
		e = FromHex(digestHex)
		If Compare(e, OrderN) >= 0 Then e = SubRaw(e, OrderN)
		x = ToHex(d)
		h1 = ToHex(e)
		v = Replace(Space(32), " ", "01")
		k = String(64, "0")
		k = HmacSha256(k, v & "00" & x & h1)
		v = HmacSha256(k, v)
		k = HmacSha256(k, v & "01" & x & h1)
		v = HmacSha256(k, v)
		Do
			v = HmacSha256(k, v)
			nonce = FromHex(v)
			If Not IsZero(nonce) And Compare(nonce, OrderN) < 0 Then
				point = MultiplyG(nonce)
				r = point(0)
				recid = point(1)(0) Mod 2
				If Compare(r, OrderN) >= 0 Then
					r = SubRaw(r, OrderN)
					recid = recid + 2
				End If
				If Not IsZero(r) Then
					s = NMul(PowMod(nonce, NMinus2, OrderN, FoldN, FoldNTop), AddMod(e, NMul(r, d), OrderN))
					If Not IsZero(s) Then
						If Compare(s, HalfN) > 0 Then
							s = SubRaw(OrderN, s)
							recid = recid Xor 1
						End If
						rHex = ToHex(r)
						sHex = ToHex(s)
						If IsCanonical(rHex) And IsCanonical(sHex) Then
							SignDigest = ByteHex(31 + recid) & rHex & sHex
							Exit Function
						End If
					End If
				End If
			End If
			k = HmacSha256(k, v & "00")
			v = HmacSha256(k, v)
		Loop
	End Function

	' Decodes a WIF private key ("5..."); returns the 32-byte key as hex.
	Public Function PrivateKeyFromWif(wif)
		Const ALPHABET = "123456789ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz"
		Dim bytes, i, j, digit, carry, hex
		If Len(wif) <> 51 Then Err.Raise 5, "SteemSigner", "Invalid WIF private key."
		ReDim bytes(36)
		For i = 1 To Len(wif)
			digit = InStr(1, ALPHABET, Mid(wif, i, 1), vbBinaryCompare) - 1
			If digit < 0 Then Err.Raise 5, "SteemSigner", "Invalid WIF private key."
			carry = digit
			For j = 36 To 0 Step -1
				carry = carry + bytes(j) * 58
				bytes(j) = carry Mod 256
				carry = carry \ 256
			Next
			If carry <> 0 Then Err.Raise 5, "SteemSigner", "Invalid WIF private key."
		Next
		For i = 0 To 36
			bytes(i) = ByteHex(bytes(i))
		Next
		hex = Join(bytes, "")
		If Left(hex, 2) <> "80" Or Left(Sha256(Sha256(Left(hex, 66))), 8) <> Right(hex, 8) Then
			Err.Raise 5, "SteemSigner", "Invalid WIF private key."
		End If
		PrivateKeyFromWif = Mid(hex, 3, 64)
	End Function

	' Serializes a transaction for signing. Supports vote and comment operations without extensions.
	Public Function SerializeTransaction(tx)
		Dim out, op, data
		out = UInt16Hex(tx("ref_block_num")) & UInt32Hex(tx("ref_block_prefix")) & _
			UInt32Hex(DateDiff("s", DateSerial(1970, 1, 1), ParseTimestamp(tx("expiration")))) & _
			VarintHex(UBound(tx("operations")) + 1)
		For Each op In tx("operations")
			Set data = op(1)
			Select Case op(0)
				Case "vote"
					out = out & VarintHex(0) & StringHex(data("voter")) & StringHex(data("author")) & _
						StringHex(data("permlink")) & Int16Hex(data("weight"))
				Case "comment"
					out = out & VarintHex(1) & StringHex(data("parent_author")) & StringHex(data("parent_permlink")) & _
						StringHex(data("author")) & StringHex(data("permlink")) & StringHex(data("title")) & _
						StringHex(data("body")) & StringHex(data("json_metadata"))
				Case Else
					Err.Raise 5, "SteemSigner", "Unsupported operation: " & op(0)
			End Select
		Next
		If UBound(tx("extensions")) >= 0 Then Err.Raise 5, "SteemSigner", "Transaction extensions are not supported."
		SerializeTransaction = out & VarintHex(0)
	End Function

	' UTF-8 bytes of a string as hex; surrogate pairs become four-byte sequences.
	Public Function Utf8Hex(text)
		Dim parts, i, n, count, code, low
		n = Len(text)
		If n = 0 Then
			Utf8Hex = ""
			Exit Function
		End If
		ReDim parts(n - 1)
		i = 1
		count = 0
		Do While i <= n
			code = AscW(Mid(text, i, 1)) And 65535
			If code >= 55296 And code <= 56319 And i < n Then
				low = AscW(Mid(text, i + 1, 1)) And 65535
				If low >= 56320 And low <= 57343 Then
					code = (code - 55296) * 1024 + (low - 56320) + 65536
					i = i + 1
				End If
			End If
			If code < 128 Then
				parts(count) = ByteHex(code)
			ElseIf code < 2048 Then
				parts(count) = ByteHex(192 + code \ 64) & ByteHex(128 + (code And 63))
			ElseIf code < 65536 Then
				parts(count) = ByteHex(224 + code \ 4096) & ByteHex(128 + ((code \ 64) And 63)) & ByteHex(128 + (code And 63))
			Else
				parts(count) = ByteHex(240 + code \ 262144) & ByteHex(128 + ((code \ 4096) And 63)) & _
					ByteHex(128 + ((code \ 64) And 63)) & ByteHex(128 + (code And 63))
			End If
			count = count + 1
			i = i + 1
		Loop
		ReDim Preserve parts(count - 1)
		Utf8Hex = Join(parts, "")
	End Function

	Public Function HmacSha256(keyHex, dataHex)
		Dim key, inner, outer, i, b
		key = LCase(keyHex)
		If Len(key) > 128 Then key = Sha256(key)
		key = key & String(128 - Len(key), "0")
		ReDim inner(63)
		ReDim outer(63)
		For i = 0 To 63
			b = CLng("&H" & Mid(key, 2 * i + 1, 2))
			inner(i) = ByteHex(b Xor 54)
			outer(i) = ByteHex(b Xor 92)
		Next
		HmacSha256 = Sha256(Join(outer, "") & Sha256(Join(inner, "") & dataHex))
	End Function

	' SHA-256 of hex-encoded bytes. Words are signed Longs so that And, Or, Xor, and Not apply directly.
	Public Function Sha256(hexBytes)
		Dim count, total, bytes, i, j, base, w(63), hash(7), out(7)
		Dim a, b, c, d, e, f, g, h, s0, s1, t1, t2, bits
		count = Len(hexBytes) \ 2
		total = ((count + 8) \ 64 + 1) * 64
		ReDim bytes(total - 1)
		For i = 0 To count - 1
			bytes(i) = CLng("&H" & Mid(hexBytes, 2 * i + 1, 2))
		Next
		bytes(count) = 128
		For i = count + 1 To total - 1
			bytes(i) = 0
		Next
		bits = count * 8
		For i = 0 To 3
			bytes(total - 1 - i) = Int(bits / Pow2(8 * i)) - Int(bits / Pow2(8 * i + 8)) * 256
		Next
		For i = 0 To 7
			hash(i) = ShaH(i)
		Next
		For base = 0 To total - 1 Step 64
			For j = 0 To 15
				w(j) = Wrap(bytes(base + 4 * j) * 16777216 + bytes(base + 4 * j + 1) * 65536 + _
					bytes(base + 4 * j + 2) * 256 + bytes(base + 4 * j + 3))
			Next
			For j = 16 To 63
				s0 = RotR(w(j - 15), 7) Xor RotR(w(j - 15), 18) Xor ShR(w(j - 15), 3)
				s1 = RotR(w(j - 2), 17) Xor RotR(w(j - 2), 19) Xor ShR(w(j - 2), 10)
				w(j) = Wrap(CDbl(w(j - 16)) + s0 + w(j - 7) + s1)
			Next
			a = hash(0) : b = hash(1) : c = hash(2) : d = hash(3)
			e = hash(4) : f = hash(5) : g = hash(6) : h = hash(7)
			For j = 0 To 63
				s1 = RotR(e, 6) Xor RotR(e, 11) Xor RotR(e, 25)
				t1 = CDbl(h) + s1 + ((e And f) Xor ((Not e) And g)) + ShaK(j) + w(j)
				s0 = RotR(a, 2) Xor RotR(a, 13) Xor RotR(a, 22)
				t2 = CDbl(s0) + ((a And b) Xor (a And c) Xor (b And c))
				h = g : g = f : f = e
				e = Wrap(CDbl(d) + t1)
				d = c : c = b : b = a
				a = Wrap(t1 + t2)
			Next
			hash(0) = Wrap(CDbl(hash(0)) + a) : hash(1) = Wrap(CDbl(hash(1)) + b)
			hash(2) = Wrap(CDbl(hash(2)) + c) : hash(3) = Wrap(CDbl(hash(3)) + d)
			hash(4) = Wrap(CDbl(hash(4)) + e) : hash(5) = Wrap(CDbl(hash(5)) + f)
			hash(6) = Wrap(CDbl(hash(6)) + g) : hash(7) = Wrap(CDbl(hash(7)) + h)
		Next
		For i = 0 To 7
			out(i) = Right("0000000" & Hex(hash(i)), 8)
		Next
		Sha256 = LCase(Join(out, ""))
	End Function

	' ---- 32-bit word helpers ----

	' Reduces an integer-valued Double modulo 2^32 to a signed Long.
	Private Function Wrap(ByVal x)
		x = x - Int(x / 4294967296) * 4294967296
		If x >= 2147483648 Then x = x - 4294967296
		Wrap = CLng(x)
	End Function

	Private Function RotR(ByVal x, ByVal n)
		Dim u, high
		u = CDbl(x)
		If u < 0 Then u = u + 4294967296
		high = Int(u / Pow2(n))
		RotR = Wrap((u - high * Pow2(n)) * Pow2(32 - n) + high)
	End Function

	Private Function ShR(ByVal x, ByVal n)
		Dim u
		u = CDbl(x)
		If u < 0 Then u = u + 4294967296
		ShR = CLng(Int(u / Pow2(n)))
	End Function

	' ---- serialization helpers ----

	Private Function ByteHex(value)
		ByteHex = LCase(Right("0" & Hex(value), 2))
	End Function

	Private Function VarintHex(ByVal n)
		Dim out, b
		out = ""
		Do
			b = n Mod 128
			n = n \ 128
			If n > 0 Then b = b + 128
			out = out & ByteHex(b)
		Loop While n > 0
		VarintHex = out
	End Function

	Private Function UInt16Hex(ByVal n)
		UInt16Hex = ByteHex(n Mod 256) & ByteHex(n \ 256)
	End Function

	Private Function Int16Hex(ByVal n)
		If n < 0 Then n = n + 65536
		Int16Hex = UInt16Hex(n)
	End Function

	Private Function UInt32Hex(ByVal n)
		Dim out, i, b
		out = ""
		For i = 0 To 3
			b = n - Int(n / 256) * 256
			out = out & ByteHex(b)
			n = Int(n / 256)
		Next
		UInt32Hex = out
	End Function

	Private Function StringHex(text)
		Dim utf8
		utf8 = Utf8Hex(text)
		StringHex = VarintHex(Len(utf8) \ 2) & utf8
	End Function

	' Chain timestamps are UTC strings such as 2018-11-06T12:34:56.
	Private Function ParseTimestamp(ByVal text)
		ParseTimestamp = DateSerial(Mid(text, 1, 4), Mid(text, 6, 2), Mid(text, 9, 2)) + _
			TimeSerial(Mid(text, 12, 2), Mid(text, 15, 2), Mid(text, 18, 2))
	End Function

	' Steem requires r and s to start below 0x80 without a redundant leading zero byte.
	Private Function IsCanonical(hex)
		Dim first, second
		first = CLng("&H" & Mid(hex, 1, 2))
		second = CLng("&H" & Mid(hex, 3, 2))
		IsCanonical = first < 128 And Not (first = 0 And second < 128)
	End Function

	' ---- 256-bit integer arithmetic ----

	Private Function FromHex(ByVal hex)
		Dim r, i
		ReDim r(15)
		hex = Right(String(64, "0") & hex, 64)
		For i = 0 To 15
			r(i) = CLng("&H" & Mid(hex, 61 - 4 * i, 4)) And 65535
		Next
		FromHex = r
	End Function

	Private Function ToHex(a)
		Dim parts, i
		ReDim parts(15)
		For i = 0 To 15
			parts(15 - i) = Right("000" & Hex(a(i)), 4)
		Next
		ToHex = LCase(Join(parts, ""))
	End Function

	Private Function Small(value)
		Dim r, i
		ReDim r(15)
		For i = 1 To 15
			r(i) = 0
		Next
		r(0) = value
		Small = r
	End Function

	Private Function IsZero(a)
		Dim i
		IsZero = False
		For i = 0 To 15
			If a(i) <> 0 Then Exit Function
		Next
		IsZero = True
	End Function

	Private Function TopLimb(a)
		Dim i
		For i = 15 To 0 Step -1
			If a(i) <> 0 Then Exit For
		Next
		TopLimb = i
	End Function

	Private Function Compare(a, b)
		Dim i
		For i = 15 To 0 Step -1
			If a(i) <> b(i) Then
				If a(i) > b(i) Then Compare = 1 Else Compare = -1
				Exit Function
			End If
		Next
		Compare = 0
	End Function

	Private Function ShiftRight(a)
		Dim r, i
		ReDim r(15)
		For i = 0 To 14
			r(i) = Int(a(i) / 2) + (a(i + 1) Mod 2) * 32768
		Next
		r(15) = Int(a(15) / 2)
		ShiftRight = r
	End Function

	' a + b modulo 2^256
	Private Function AddRaw(a, b)
		Dim r, i, x, carry
		ReDim r(15)
		carry = 0
		For i = 0 To 15
			x = a(i) + b(i) + carry
			If x >= 65536 Then
				r(i) = x - 65536
				carry = 1
			Else
				r(i) = x
				carry = 0
			End If
		Next
		AddRaw = r
	End Function

	' a - b modulo 2^256
	Private Function SubRaw(a, b)
		Dim r, i, x, borrow
		ReDim r(15)
		borrow = 0
		For i = 0 To 15
			x = a(i) - b(i) - borrow
			If x < 0 Then
				r(i) = x + 65536
				borrow = 1
			Else
				r(i) = x
				borrow = 0
			End If
		Next
		SubRaw = r
	End Function

	' (a + b) mod m for a, b < m
	Private Function AddMod(a, b, m)
		Dim r, i, x, carry
		ReDim r(15)
		carry = 0
		For i = 0 To 15
			x = a(i) + b(i) + carry
			If x >= 65536 Then
				r(i) = x - 65536
				carry = 1
			Else
				r(i) = x
				carry = 0
			End If
		Next
		If carry = 1 Or Compare(r, m) >= 0 Then r = SubRaw(r, m)
		AddMod = r
	End Function

	' (a - b) mod m for a, b < m
	Private Function SubMod(a, b, m)
		If Compare(a, b) >= 0 Then
			SubMod = SubRaw(a, b)
		Else
			SubMod = AddRaw(SubRaw(a, b), m)
		End If
	End Function

	' (a * b) mod m, where fold = 2^256 - m has its highest nonzero limb at foldTop
	Private Function MulMod(a, b, m, fold, foldTop)
		Dim t, u, i, j, ai, x, carry, high, top, r
		ReDim t(47)
		For i = 0 To 47
			t(i) = 0
		Next
		For i = 0 To 15
			ai = a(i)
			If ai <> 0 Then
				For j = 0 To 15
					t(i + j) = t(i + j) + ai * b(j)
				Next
			End If
		Next
		top = 31
		Do
			carry = 0
			For i = 0 To top
				x = t(i) + carry
				carry = Int(x / 65536)
				t(i) = x - carry * 65536
			Next
			Do While carry > 0
				top = top + 1
				x = t(top) + carry
				carry = Int(x / 65536)
				t(top) = x - carry * 65536
			Loop
			Do While top >= 16
				If t(top) <> 0 Then Exit Do
				top = top - 1
			Loop
			If top < 16 Then Exit Do
			For i = 16 To top
				high = t(i)
				If high <> 0 Then
					t(i) = 0
					For j = 0 To foldTop
						t(i - 16 + j) = t(i - 16 + j) + high * fold(j)
					Next
				End If
			Next
			top = top - 16 + foldTop
			If top < 15 Then top = 15
		Loop
		ReDim r(15)
		For i = 0 To 15
			r(i) = t(i)
		Next
		If Compare(r, m) >= 0 Then r = SubRaw(r, m)
		MulMod = r
	End Function

	Private Function PowMod(a, e, m, fold, foldTop)
		Dim r, i, bit, started
		started = False
		r = a
		For i = 255 To 0 Step -1
			bit = Int(e(i \ 16) / Pow2(i Mod 16)) Mod 2
			If started Then
				r = MulMod(r, r, m, fold, foldTop)
				If bit = 1 Then r = MulMod(r, a, m, fold, foldTop)
			ElseIf bit = 1 Then
				r = a
				started = True
			End If
		Next
		PowMod = r
	End Function

	Private Function FMul(a, b)
		FMul = MulMod(a, b, FieldP, FoldP, FoldPTop)
	End Function

	Private Function FAdd(a, b)
		FAdd = AddMod(a, b, FieldP)
	End Function

	Private Function FSub(a, b)
		FSub = SubMod(a, b, FieldP)
	End Function

	Private Function NMul(a, b)
		NMul = MulMod(a, b, OrderN, FoldN, FoldNTop)
	End Function

	' ---- secp256k1 points in Jacobian coordinates (X, Y, Z); Z = 0 is the point at infinity ----

	Private Function PointDouble(pt)
		Dim x1, y1, z1, a, b, c, d, e, f, x3, y3, z3
		x1 = pt(0) : y1 = pt(1) : z1 = pt(2)
		If IsZero(z1) Or IsZero(y1) Then
			PointDouble = Array(Small(0), Small(0), Small(0))
			Exit Function
		End If
		a = FMul(x1, x1)
		b = FMul(y1, y1)
		c = FMul(b, b)
		d = FAdd(x1, b)
		d = FSub(FSub(FMul(d, d), a), c)
		d = FAdd(d, d)
		e = FAdd(FAdd(a, a), a)
		f = FMul(e, e)
		x3 = FSub(f, FAdd(d, d))
		c = FAdd(c, c)
		c = FAdd(c, c)
		c = FAdd(c, c)
		y3 = FSub(FMul(e, FSub(d, x3)), c)
		z3 = FMul(y1, z1)
		z3 = FAdd(z3, z3)
		PointDouble = Array(x3, y3, z3)
	End Function

	' Adds the affine point (qx, qy) to a Jacobian point.
	Private Function PointAddAffine(pt, qx, qy)
		Dim x1, y1, z1, z1z1, u2, s2, h, hh, i4, j, r, v, x3, y3, z3, y1j
		x1 = pt(0) : y1 = pt(1) : z1 = pt(2)
		If IsZero(z1) Then
			PointAddAffine = Array(qx, qy, Small(1))
			Exit Function
		End If
		z1z1 = FMul(z1, z1)
		u2 = FMul(qx, z1z1)
		s2 = FMul(qy, FMul(z1, z1z1))
		h = FSub(u2, x1)
		r = FSub(s2, y1)
		r = FAdd(r, r)
		If IsZero(h) Then
			If IsZero(r) Then
				PointAddAffine = PointDouble(pt)
			Else
				PointAddAffine = Array(Small(0), Small(0), Small(0))
			End If
			Exit Function
		End If
		hh = FMul(h, h)
		i4 = FAdd(hh, hh)
		i4 = FAdd(i4, i4)
		j = FMul(h, i4)
		v = FMul(x1, i4)
		x3 = FSub(FSub(FMul(r, r), j), FAdd(v, v))
		y1j = FMul(y1, j)
		y3 = FSub(FMul(r, FSub(v, x3)), FAdd(y1j, y1j))
		z3 = FAdd(z1, h)
		z3 = FSub(FSub(FMul(z3, z3), z1z1), hh)
		PointAddAffine = Array(x3, y3, z3)
	End Function

	' k * G as affine (x, y)
	Private Function MultiplyG(k)
		Dim acc, i, zinv, zinv2
		acc = Array(Small(0), Small(0), Small(0))
		For i = 255 To 0 Step -1
			acc = PointDouble(acc)
			If Int(k(i \ 16) / Pow2(i Mod 16)) Mod 2 = 1 Then acc = PointAddAffine(acc, GX, GY)
		Next
		zinv = PowMod(acc(2), PMinus2, FieldP, FoldP, FoldPTop)
		zinv2 = FMul(zinv, zinv)
		MultiplyG = Array(FMul(acc(0), zinv2), FMul(acc(1), FMul(zinv2, zinv)))
	End Function

End Class
