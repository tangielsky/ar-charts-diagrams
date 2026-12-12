VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ArInfoForm 
   Caption         =   "Info"
   ClientHeight    =   4130
   ClientLeft      =   10
   ClientTop       =   -260
   ClientWidth     =   6610
   OleObjectBlob   =   "ArInfoForm.frx":0000
   StartUpPosition =   2  'Bildschirmmitte
End
Attribute VB_Name = "ArInfoForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit



Private Sub CommandButton1_Click()
Dim license As String

On Error Resume Next

  license = InputBox(Translate("LizenzcodeEingeben"), Translate("Lizenz"))
  If license <> "" Then
    'Lizenz prüfen
    If LicenseIsValid(license) = True Then
      MsgBox Translate("LizenzGültig"), vbInformation, Translate("Attention")
      ThisWorkbook.Sheets(SHEET_SETUP).Range("app_license_code") = license
      ThisWorkbook.Sheets(SHEET_SETUP).Range("app_license_name") = LicenseGetName(license)
      ThisWorkbook.Save
      TextBoxName.text = ThisWorkbook.Sheets(SHEET_SETUP).Range("app_license_name")
    Else
      MsgBox Translate("LizenzUngültig"), vbCritical, Translate("Attention")
      Exit Sub
    End If
    
  End If
  
  
End Sub




Private Sub Image1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  ActiveWorkbook.FollowHyperlink WEB_PAGE_OMO, , True
End Sub



Private Sub Image2_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  ActiveWorkbook.FollowHyperlink WEB_PAGE_ARCD_BLOGS, , True

End Sub

Private Sub Label2_Click()
  Call OpenHelpPage(HelpPageEnum.Updates)
  Unload Me
End Sub



Private Sub UserForm_Activate()
On Error Resume Next

  Label3.caption = Translate("appDescription")
  Label5.caption = Translate("appHelp")
  Label2.caption = WEB_PAGE
  LabelVersion.caption = "Version " + APP_VERSION
  Label6.caption = Translate("appLicense")
  
  ArInfoForm.left = Application.left + (Application.width - ArInfoForm.width) / 2
  ArInfoForm.top = Application.top + (Application.height - ArInfoForm.height) / 2
  
  TextBoxName.text = ThisWorkbook.Sheets(SHEET_SETUP).Range("app_license_name")

End Sub


