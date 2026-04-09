VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frm_Login"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private ui As New cUiMessageService
Private auth As New cAuthService
Private Nav As New cNavigationService
Private repo As New cUtentiRepo

Private Sub Entra_cmd_Click()
 Dim auth As New cAuthService
 Dim ui As New cUiMessageService
 Dim remServ As New cRememberMeService

 Dim res As cOpResult
 Set res = auth.Login(Nz(Me.Utente_txt, ""), Nz(Me.Password_txt, ""))

 If res.ok Then
  If Me.Ricordami_chk Then
   remServ.Save Nz(Me.Utente_txt, ""), Nz(Me.Password_txt, "")
  Else
   remServ.Clear
  End If

 Nav.NavigaVerso "frm_Home", Me.Name

 Else
  ui.ShowResult res
 End If
End Sub

Private Sub Form_Load()
 Dim remServ As New cRememberMeService
 Dim u As cUtente

 If remServ.HasSavedCredentials Then
  Set u = remServ.Load

  If Not u Is Nothing Then
   Me.Utente_txt = u.userName
   Me.Password_txt = u.password
   Me.Ricordami_chk = True
  End If
 End If

 Nav.SvuotaStack
End Sub

Private Sub Esci_cmd_Click()
 If MsgBox("Sei sicuro di voler uscire?", vbQuestion + vbYesNo, "USCITA") = vbYes Then
  DoCmd.Quit
 End If
End Sub
