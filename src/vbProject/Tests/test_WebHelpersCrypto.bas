Attribute VB_Name = "test_WebHelpersCrypto"
''
' VBA-Git Annotations
' https://github.com/VBA-Tools-v2/VBA-Git | https://radiuscore.co.nz
'
' @developmentmodule
'' ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ '
' RubberDuck Annotations
' https://rubberduckvba.com/ | https://github.com/rubberduck-vba/Rubberduck/
'
'@testmodule
'@folder Tests
'' ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ '
Option Explicit
Option Private Module

' --------------------------------------------- '
' Constants and Private Variables
' --------------------------------------------- '

Private Type TTest
    Assert As Object                    ' Rubberduck.AssertClass
    Fakes As Object                     ' Rubberduck.FakesProvider
End Type

Private This As TTest

' ============================================= '
' Test Methods
' ============================================= '

' --------------------------------------------- '
' HMACSHA1
' --------------------------------------------- '

'@testmethod WebHelpers.Cryptography.HMACSHA1
Private Sub HMACSHA1_Hex()
    This.Assert.AreEqual "1aa349585ed7ecbd3b9c486a30067e395ca4b356", WebHelpers.HMACSHA1("test", "secret")
    This.Assert.AreEqual "eea1a8e956b1b26067e6d0bef57e54490b8892a9", WebHelpers.HMACSHA1("123456789", "987654321")
End Sub

'@testmethod WebHelpers.Cryptography.HMACSHA1
Private Sub HMACSHA1_Base64()
    This.Assert.AreEqual "GqNJWF7X7L07nEhqMAZ+OVyks1Y=", WebHelpers.HMACSHA1("test", "secret", vbWebEncodingBase64)
    This.Assert.AreEqual "7qGo6VaxsmBn5tC+9X5USQuIkqk=", WebHelpers.HMACSHA1("123456789", "987654321", vbWebEncodingBase64)
End Sub

'@testmethod WebHelpers.Cryptography.HMACSHA1
Private Sub HMACSHA1_Rfc2202()
    ' RFC 2202 test case 2.
    This.Assert.AreEqual "effcdf6ae5eb2fa2d27416d5f184df9c259a7c79", WebHelpers.HMACSHA1("what do ya want for nothing?", "Jefe")
End Sub

'@testmethod WebHelpers.Cryptography.HMACSHA1
Private Sub HMACSHA1_Empty()
    ' HMAC-SHA1 with empty key and empty message.
    This.Assert.AreEqual "fbdb1d1b18aa6c08324b7d64b71fb76370690e1d", WebHelpers.HMACSHA1(vbNullString, vbNullString)
End Sub

' --------------------------------------------- '
' HMACSHA256
' --------------------------------------------- '

'@testmethod WebHelpers.Cryptography.HMACSHA256
Private Sub HMACSHA256_Hex()
    This.Assert.AreEqual "0329a06b62cd16b33eb6792be8c60b158d89a2ee3a876fce9a881ebb488c0914", WebHelpers.HMACSHA256("test", "secret")
    This.Assert.AreEqual "3122584687113ac66d3c2f3c3518c789eef536a298121e0dbc82fc8fe7621e73", WebHelpers.HMACSHA256("123456789", "987654321")
End Sub

'@testmethod WebHelpers.Cryptography.HMACSHA256
Private Sub HMACSHA256_Base64()
    This.Assert.AreEqual "Aymga2LNFrM+tnkr6MYLFY2Jou46h2/Omogeu0iMCRQ=", WebHelpers.HMACSHA256("test", "secret", vbWebEncodingBase64)
    This.Assert.AreEqual "MSJYRocROsZtPC88NRjHie71NqKYEh4NvIL8j+diHnM=", WebHelpers.HMACSHA256("123456789", "987654321", vbWebEncodingBase64)
End Sub

'@testmethod WebHelpers.Cryptography.HMACSHA256
Private Sub HMACSHA256_Rfc4231()
    ' RFC 4231 test case 2.
    This.Assert.AreEqual "5bdcc146bf60754e6a042426089575c75a003f089d2739839dec58b964ec3843", WebHelpers.HMACSHA256("what do ya want for nothing?", "Jefe")
End Sub

'@testmethod WebHelpers.Cryptography.HMACSHA256
Private Sub HMACSHA256_Empty()
    ' HMAC-SHA256 with empty key and empty message.
    This.Assert.AreEqual "b613679a0814d9ec772f95d778c35fc5ff1697c493715653c6c712144292c5ad", WebHelpers.HMACSHA256(vbNullString, vbNullString)
End Sub

' --------------------------------------------- '
' MD5
' --------------------------------------------- '

'@testmethod WebHelpers.Cryptography.MD5
Private Sub MD5_Hex()
    This.Assert.AreEqual "098f6bcd4621d373cade4e832627b4f6", WebHelpers.MD5("test")
    This.Assert.AreEqual "25f9e794323b453885f5181f1b624d0b", WebHelpers.MD5("123456789")
    This.Assert.AreEqual "939e7578ed9e3c518a452acee763bce9", WebHelpers.MD5("Mufasa:testrealm@host.com:Circle Of Life")
End Sub

'@testmethod WebHelpers.Cryptography.MD5
Private Sub MD5_Base64()
    This.Assert.AreEqual "CY9rzUYh03PK3k6DJie09g==", WebHelpers.MD5("test", vbWebEncodingBase64)
    This.Assert.AreEqual "JfnnlDI7RTiF9RgfG2JNCw==", WebHelpers.MD5("123456789", vbWebEncodingBase64)
    This.Assert.AreEqual "k551eO2ePFGKRSrO52O86Q==", WebHelpers.MD5("Mufasa:testrealm@host.com:Circle Of Life", vbWebEncodingBase64)
End Sub

'@testmethod WebHelpers.Cryptography.MD5
Private Sub MD5_Rfc1321()
    ' RFC 1321 appendix A.5 test suite.
    This.Assert.AreEqual "d41d8cd98f00b204e9800998ecf8427e", WebHelpers.MD5(vbNullString)
    This.Assert.AreEqual "900150983cd24fb0d6963f7d28e17f72", WebHelpers.MD5("abc")
End Sub

'@testmethod WebHelpers.Cryptography.MD5
Private Sub MD5_Bytes()
    ' Byte input must hash identically to the equivalent text.
    This.Assert.AreEqual WebHelpers.MD5("abc"), WebHelpers.MD5(WebHelpers.StringToUtf8Bytes("abc"))
End Sub

' --------------------------------------------- '
' SHA256
' --------------------------------------------- '

'@testmethod WebHelpers.Cryptography.SHA256
Private Sub SHA256_Hex()
    This.Assert.AreEqual "9f86d081884c7d659a2feaa0c55ad015a3bf4f1b2b0b822cd15d6c15b0f00a08", WebHelpers.SHA256("test")
End Sub

'@testmethod WebHelpers.Cryptography.SHA256
Private Sub SHA256_Fips180()
    ' FIPS 180-2 appendix B.1, plus the empty-message digest.
    This.Assert.AreEqual "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad", WebHelpers.SHA256("abc")
    This.Assert.AreEqual "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855", WebHelpers.SHA256(vbNullString)
End Sub

'@testmethod WebHelpers.Cryptography.SHA256
Private Sub SHA256_Bytes()
    ' Byte input must hash identically to the equivalent text.r
    This.Assert.AreEqual WebHelpers.SHA256("abc"), WebHelpers.SHA256(WebHelpers.StringToUtf8Bytes("abc"))
End Sub

' --------------------------------------------- '
' CreateNonce
' --------------------------------------------- '

'@testmethod WebHelpers.Cryptography.CreateNonce
Private Sub CreateNonce_Length()
    This.Assert.AreEqual 32&, VBA.Len(WebHelpers.CreateNonce)
    This.Assert.AreEqual 20&, VBA.Len(WebHelpers.CreateNonce(20))
End Sub

'@testmethod WebHelpers.Cryptography.CreateNonce
Private Sub CreateNonce_Unique()
    This.Assert.AreNotEqual WebHelpers.CreateNonce, WebHelpers.CreateNonce
End Sub

' --------------------------------------------- '
' Edge cases
' --------------------------------------------- '

'@testmethod WebHelpers.Cryptography.EdgeCases
Private Sub NonAscii_Text()
    ' "José Ngati" -> UTF-8 4A 6F 73 C3 A9 20 4E 67 C4 81 74 69.
    Dim test_Text As String: test_Text = "Jos" & VBA.ChrW$(&HE9) & " Ng" & VBA.ChrW$(&H101) & "ti"
    This.Assert.AreEqual "d4abd8d9b039ef542ac34bc36f2ebfeb6f775a2714cfc6df4945af1455e586d3", WebHelpers.SHA256(test_Text)
    This.Assert.AreEqual "5b18aad8967f830f6219975620f0f890", WebHelpers.MD5(test_Text)
    This.Assert.AreEqual "d0f5838e843b25a82d5ddc3f020e3062873503fb81a4c4c9093d7ea8ad592115", WebHelpers.HMACSHA256(test_Text, "secret")
    This.Assert.AreEqual "53ef3071a5ae6975ef484d4f821766ad678953d5", WebHelpers.HMACSHA1(test_Text, "secret")
End Sub

'@testmethod WebHelpers.Cryptography.EdgeCases
Private Sub HMAC_KeyAtBlockSize()
    ' 64-byte key: used as-is (no pre-hash). 65-byte key: one byte over the block size, so it is hashed first.
    This.Assert.AreEqual "d3f09b077092fce4c21e710009d500de3e2386a32b28e30a3d0ee80943cd65b7", WebHelpers.HMACSHA256("test", VBA.String$(64, "k"))
    This.Assert.AreEqual "6e44a2e08af6553aeaf55a9b5ed362a5d25fdb88ce505d288d7edfd154abadcb", WebHelpers.HMACSHA256("test", VBA.String$(65, "k"))
End Sub

'@testmethod WebHelpers.Cryptography.EdgeCases
Private Sub HMAC_LongKey()
    ' 100-byte key: longer than the 64-byte block size, so it is hashed first.
    This.Assert.AreEqual "c3d032c832b72dced4c26b39180533bbd3e6b0d30982b23e77fbab25889fb735", WebHelpers.HMACSHA256("test", VBA.String$(100, "k"))
    This.Assert.AreEqual "e22f1e9f91df70dfc214827f6e925740362b1911", WebHelpers.HMACSHA1("test", VBA.String$(100, "k"))
End Sub

'@testmethod WebHelpers.Cryptography.EdgeCases
Private Sub LargeInput()
    Dim test_Text As String: test_Text = VBA.String$(100000, "a")
    This.Assert.AreEqual "6d1cf22d7cc09b085dfc25ee1a1f3ae0265804c607bc2074ad253bcc82fd81ee", WebHelpers.SHA256(test_Text)
    This.Assert.AreEqual "1af6d6f2f682f76f80e606aeaaee1680", WebHelpers.MD5(test_Text)
    This.Assert.AreEqual "6fc55a79ca83db88d161202e5e3bb5e4873040cb8ab3291cf0065b046bb3d0c7", WebHelpers.HMACSHA256(test_Text, "secret")
End Sub

'@testmethod WebHelpers.Cryptography.EdgeCases
Private Sub SHA256_OneMillionA()
    ' FIPS 180-2 appendix B.3.
    This.Assert.AreEqual "cdc76e5c9914fb9281a1c7e284d73e67f1809a48a497200e046d39ccc7112cd0", WebHelpers.SHA256(VBA.String$(1000000, "a"))
End Sub

'@testmethod WebHelpers.Cryptography.EdgeCases
Private Sub HMACSHA256_BytesOutput()
    ' Bytes format: 32 bytes, 0-based, same value as hex.
    Dim test_Bytes() As Byte
    Dim test_Hex As String
    Dim test_Index As Long
    
    test_Bytes = WebHelpers.HMACSHA256("test", "secret", vbWebEncodingBytes)
    This.Assert.AreEqual 0&, CLng(LBound(test_Bytes))
    This.Assert.AreEqual 31&, CLng(UBound(test_Bytes))
    For test_Index = LBound(test_Bytes) To UBound(test_Bytes)
        test_Hex = test_Hex & VBA.Right$("0" & VBA.Hex$(test_Bytes(test_Index)), 2)
    Next test_Index
    This.Assert.AreEqual "0329a06b62cd16b33eb6792be8c60b158d89a2ee3a876fce9a881ebb488c0914", VBA.LCase$(test_Hex)
End Sub

' ============================================= '
' Initialize & Terminate Methods
' ============================================= '

'@TestInitialize
Private Sub TestInitialize()
    ' This method runs before every test in the module.
End Sub

'@TestCleanup
Private Sub TestCleanup()
    ' This method runs after every test in the module.
End Sub

'@ModuleInitialize
Private Sub ModuleInitialize()
    With This
        Set .Assert = CreateObject("Rubberduck.AssertClass")
        Set .Fakes = CreateObject("Rubberduck.FakesProvider")
    End With
End Sub

'@ModuleCleanup
Private Sub ModuleCleanup()
    With This
        Set .Assert = Nothing
        Set .Fakes = Nothing
    End With
End Sub
