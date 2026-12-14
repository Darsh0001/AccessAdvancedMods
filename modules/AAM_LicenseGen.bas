Option Compare Binary
Option Explicit

' =============================================================================
'  AccessAdvancedMods (AAM) - License Generator  (VENDOR ONLY)
'  File    : AAM_LicenseGen.bas
'  Version : 1.0
'
'  *** DO NOT SHIP THIS MODULE TO CLIENTS ***
'  Keep it only in your private "license authority" database. It mints the
'  signed license payloads that client deployments verify. Anyone who has this
'  module can mint licenses, so it stays in-house.
'
'  Requires AAM_Crypto.bas (for HMAC-SHA256 and UTF-8).
'
'  VAULT_LICENSE_PEPPER below MUST be identical to the value in AAM_Vault.bas.
'  Change both to a unique confidential value before your first real shipment.
'
'  Usage
'  -----
'      ? AAM_LicenseGen_Make(2, "2026-12-31", "ACME_CORP")
'      AAM_LicenseGen_Print 3, "2027-06-30", "CONTOSO_LTD"
'
'  The output is the PLAINTEXT license payload. To install it on a client,
'  run this once on that client (it is encrypted at rest by the Vault):
'      AAM_StoreSecret "LICENSE", "PAYLOAD", "<the payload string>"
'
'  Verify your build matches the client with:  AAM_LicenseGen_SelfTest
' =============================================================================

Private Const VAULT_LICENSE_PEPPER As String = "AAM$L1c3nse#Authority::v4"  ' MUST match AAM_Vault.bas


' -----------------------------------------------------------------------------
'  AAM_LicenseGen_Make
'  Builds a signed license payload:
'      TIER=<n>|EXPIRES=<yyyy-mm-dd>|CLIENT=<name>|SIG=<base64 HMAC-SHA256>
' -----------------------------------------------------------------------------
Public Function AAM_LicenseGen_Make(ByVal tier As Integer, _
                                    ByVal expires As String, _
                                    ByVal client As String) As String
    On Error GoTo ErrHandler
    Dim unsignedPayload As String
    Dim tag()           As Byte

    If tier < 1 Or tier > 4 Then Err.Raise vbObjectError + 5201, , "Tier must be 1-4."
    If InStr(1, client, "|") > 0 Or InStr(1, expires, "|") > 0 Then _
        Err.Raise vbObjectError + 5202, , "Fields must not contain '|'."

    unsignedPayload = "TIER=" & CStr(tier) & _
                      "|EXPIRES=" & expires & _
                      "|CLIENT=" & client

    tag = AAM_Crypto_HMAC_SHA256(AAM_Crypto_ToUtf8(VAULT_LICENSE_PEPPER), _
                                 AAM_Crypto_ToUtf8(unsignedPayload))

    AAM_LicenseGen_Make = unsignedPayload & "|SIG=" & AAM_LicenseGen_Base64(tag)
    Exit Function
ErrHandler:
    Debug.Print "[AAM_LicenseGen] Make failed: " & Err.Number & " " & Err.Description
    AAM_LicenseGen_Make = ""
End Function

' -----------------------------------------------------------------------------
'  AAM_LicenseGen_Print
'  Prints the payload plus the one-line install command for convenience.
' -----------------------------------------------------------------------------
Public Sub AAM_LicenseGen_Print(ByVal tier As Integer, _
                                ByVal expires As String, _
                                ByVal client As String)
    Dim p As String
    p = AAM_LicenseGen_Make(tier, expires, client)
    If Len(p) = 0 Then Exit Sub
    Debug.Print "License payload:"
    Debug.Print "  " & p
    Debug.Print "Install on the client by running:"
    Debug.Print "  AAM_StoreSecret ""LICENSE"", ""PAYLOAD"", """ & p & """"
End Sub

' -----------------------------------------------------------------------------
'  AAM_LicenseGen_SelfTest
'  Confirms this generator produces exactly the payload the Vault was verified
'  to accept (same pepper, same format).  Run:  AAM_LicenseGen_SelfTest
' -----------------------------------------------------------------------------
Public Sub AAM_LicenseGen_SelfTest()
    Dim got As String, want As String
    got = AAM_LicenseGen_Make(2, "2099-12-31", "ACME_CORP")
    want = "TIER=2|EXPIRES=2099-12-31|CLIENT=ACME_CORP|SIG=" & _
           "Wol/+MsfetFonPMVJpE/g1C5anVQXp0fYxjixPQXvWs="
    If StrComp(got, want, vbBinaryCompare) = 0 Then
        Debug.Print "PASS  Generator output matches the Vault-accepted vector."
        Debug.Print "RESULT: ALL PASS. Pepper matches; licenses will verify on clients."
    Else
        Debug.Print "FAIL  Generator output does NOT match."
        Debug.Print "  got : " & got
        Debug.Print "  want: " & want
        Debug.Print "RESULT: Check that VAULT_LICENSE_PEPPER matches AAM_Vault.bas."
    End If
End Sub

' -----------------------------------------------------------------------------
'  Private - Base64 (MSXML, late-bound) - self-contained so this tool needs
'  only AAM_Crypto, not the full Vault.
' -----------------------------------------------------------------------------
Private Function AAM_LicenseGen_Base64(ByRef dataBytes() As Byte) As String
    On Error GoTo ErrHandler
    Dim xmlDoc  As Object
    Dim xmlElem As Object
    Set xmlDoc = CreateObject("MSXML2.DOMDocument")
    Set xmlElem = xmlDoc.createElement("b64")
    xmlElem.DataType = "bin.base64"
    xmlElem.nodeTypedValue = dataBytes
    AAM_LicenseGen_Base64 = Replace(xmlElem.Text, vbLf, "")
    Set xmlElem = Nothing
    Set xmlDoc = Nothing
    Exit Function
ErrHandler:
    AAM_LicenseGen_Base64 = ""
End Function