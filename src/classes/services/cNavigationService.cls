VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cNavigationService"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

'========================================================
' cNavigationService
'--------------------------------------------------------
' Gestisce la navigazione tra maschere usando uno stack salvato su tabella locale t_NavStack.
'
' Stack = LIFO (Last In, First Out)
' - PUSH: memorizzo la form corrente prima di aprirne un'altra
' - POP : torno indietro aprendo l'ultima memorizzata e rimuovendola
'
' PARAMETRI / OPENARGS
' Gli argomenti vengono serializzati in formato: chiave=valore;chiave=valore;chiave=valore
'
' Esempio: mode=edit;IdPratica=10;IdFornitore=1
'
' Convenzione:
' - il primo elemento del ParamArray rappresenta il MODE
' - i successivi elementi sono coppie chiave/valore
'
' ---------------------------------------------------------------------------------------------------
' Esempio chiamata:
' ---------------------------------------------------------------------------------------------------
' Vai a una form senza stack e senza argomenti:
' Nav.NavigaVerso "frmHome", Me.Name
'
' Vai a una form con stack:
' Nav.NavigaVersoStack "frmPratica", Me.Name
'
' Vai a una form con argomenti:
' Nav.NavigaVersoArgs "frmPratica", Me.Name, ModeEdit, idPratica, 10, IdFornitore, 1
'
' Vai a una form con stack + argomenti:
' Nav.NavigaVersoStackArgs "frmPratica", Me.Name, ModeEdit, idPratica, 10, IdFornitore, 1
'
' Torna indietro consumando lo stack:
' Nav.TornaIndietroStack Me.Name
'
' Torna indietro consumando lo stack e passando parametri:
' Nav.TornaIndietroStackArgs Me.Name, ModeEdit, idPratica, 10
'
' Leggere i parametri nella form di destinazione:
'Private Sub Form_Load()
'Dim modo As String
'Dim praticaId As Long
'Dim fornitoreId As Long
'modo = Nav.LeggiModo(Me.openArgs)
'Select Case modo
'Case "new"
'MsgBox "Modalità nuovo"
'Case "edit"
'praticaId = CLng(Val(Nav.LeggiParametro(Me.openArgs, idPratica)))
'fornitoreId = CLng(Val(Nav.LeggiParametro(Me.openArgs, IdFornitore)))
'MsgBox "Edit - IdPratica=" & praticaId & " - IdFornitore=" & fornitoreId
'End Select
'End Sub
'
' Nav.NavigaVersoArgs "frmPratica", Me.Name, 2, 1, 10, 2, 5
'
' dove:
'   2 = ModeEdit
'   1 = IdPratica
'   10 = valore IdPratica
'   2 = IdFornitore
'   5 = valore IdFornitore
'
' NOTE IMPORTANTI:
' 1) La tabella t_NavStack deve essere LOCALE (front-end), così non servono SessionId e non ci sono conflitti multiutente.
' 2) Consigliato chiamare SvuotaStack all'avvio dell'app, per evitare residui in caso di crash/reset di Access.
'========================================================

Private Const TBL As String = "t_NavStack"

Private mUi As cUiMessageService

'--------------------------------------------------------
' Costruttore classe
'--------------------------------------------------------
Private Sub Class_Initialize()
 Set mUi = New cUiMessageService
End Sub

'========================================================
'====================== METODI PUBBLICI =================
'========================================================

'--------------------------------------------------------
' NavigaVerso
'--------------------------------------------------------
' 1) Apre la form destinazione
' 2) Chiude la form corrente
' 3) Non salva nulla nello stack
' 4) Non passa argomenti
'--------------------------------------------------------
Public Sub NavigaVerso(ByVal nomeFormDestinazione As String, ByVal nomeFormCorrente As String)
 On Error GoTo EH

 ApriFormSicuro nomeFormDestinazione
 DoCmd.Close acForm, nomeFormCorrente

 Exit Sub
EH:
 mUi.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub

'--------------------------------------------------------
' NavigaVersoStackArgs
'--------------------------------------------------------
' 1) Salva la form corrente nello stack
' 2) Apre la form destinazione
' 3) Passa gli argomenti tramite OpenArgs
' 4) Chiude la form corrente
'--------------------------------------------------------
Public Sub NavigaVersoStackArgs(ByVal nomeFormDestinazione As String, ByVal nomeFormCorrente As String, Optional ByVal parametri As String = vbNullString)
 On Error GoTo EH

 StackPush nomeFormCorrente

 ApriFormSicuro nomeFormDestinazione, parametri
 DoCmd.Close acForm, nomeFormCorrente

 Exit Sub
EH:
 mUi.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub
'--------------------------------------------------------
' NavigaVersoStack
'--------------------------------------------------------
' 1) Salva la form corrente nello stack
' 2) Apre la form destinazione
' 3) Chiude la form corrente
'--------------------------------------------------------
Public Sub NavigaVersoStack(ByVal nomeFormDestinazione As String, ByVal nomeFormCorrente As String)
 On Error GoTo EH

 StackPush nomeFormCorrente
 ApriFormSicuro nomeFormDestinazione
 DoCmd.Close acForm, nomeFormCorrente

 Exit Sub
EH:
 mUi.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub
'--------------------------------------------------------
' NavigaVersoArgs
'--------------------------------------------------------
' 1) Apre la form destinazione
' 2) Passa gli argomenti tramite OpenArgs
' 3) Chiude la form corrente
' 4) Non salva nulla nello stack
'--------------------------------------------------------
Public Sub NavigaVersoArgs(ByVal nomeFormDestinazione As String, ByVal nomeFormCorrente As String, Optional ByVal parametri As String = vbNullString)
 On Error GoTo EH

 ApriFormSicuro nomeFormDestinazione, parametri
 DoCmd.Close acForm, nomeFormCorrente

 Exit Sub
EH:
 mUi.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub

'--------------------------------------------------------
' TornaIndietroStack
'--------------------------------------------------------
' 1) Legge l'ultima form nello stack e la rimuove
' 2) Apre la form letta
' 3) Chiude la form corrente
'--------------------------------------------------------
Public Sub TornaIndietroStack(ByVal nomeFormCorrente As String)
 On Error GoTo EH

 Dim nomeFormDestinazione As String

 nomeFormDestinazione = StackRead()
 If Len(nomeFormDestinazione) = 0 Then Exit Sub

 ApriFormSicuro nomeFormDestinazione
 StackDeleteLast
 DoCmd.Close acForm, nomeFormCorrente

 Exit Sub
EH:
 mUi.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub

'--------------------------------------------------------
' TornaIndietroStackArgs
'--------------------------------------------------------
' 1) Legge l'ultima form nello stack e la rimuove
' 2) Apre la form letta
' 3) Passa gli argomenti tramite OpenArgs
' 4) Chiude la form corrente
'--------------------------------------------------------
Public Sub TornaIndietroStackArgs(ByVal nomeFormCorrente As String, Optional ByVal parametri As String = vbNullString)
 On Error GoTo EH

 Dim nomeFormDestinazione As String

 nomeFormDestinazione = StackRead()
 If Len(nomeFormDestinazione) = 0 Then Exit Sub

 ApriFormSicuro nomeFormDestinazione, parametri
 StackDeleteLast
 DoCmd.Close acForm, nomeFormCorrente

 Exit Sub
EH:
 mUi.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub

'--------------------------------------------------------
' TornaIndietro
'--------------------------------------------------------
' 1) Legge l'ultima form nello stack SENZA rimuoverla
' 2) Apre la form letta
' 3) Chiude la form corrente
'--------------------------------------------------------
Public Sub TornaIndietro(ByVal nomeFormCorrente As String)
 On Error GoTo EH

 Dim nomeFormDestinazione As String

 nomeFormDestinazione = StackRead()
 If Len(nomeFormDestinazione) = 0 Then
  mUi.Show "Generale", "STACK_EMPTY"
  Exit Sub
 End If

 ApriFormSicuro nomeFormDestinazione

 If Len(Trim$(nomeFormCorrente)) > 0 Then
  DoCmd.Close acForm, nomeFormCorrente
 End If

 Exit Sub
EH:
 mUi.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub
'--------------------------------------------------------
' SalvaFormCorrente
'--------------------------------------------------------
' 1) Salva nello stack la form corrente SENZA navigare
' 2) Ritorna True se ok, False solo se errore DB
'--------------------------------------------------------
Public Function SalvaFormCorrente(ByVal nomeFormCorrente As String) As Boolean
 On Error GoTo EH

 StackPush nomeFormCorrente
 SalvaFormCorrente = True

 Exit Function
EH:
 SalvaFormCorrente = False
 mUi.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Function

'--------------------------------------------------------
' FormPrecedente
'--------------------------------------------------------
' 1) Ritorna l'ultima form nello stack senza rimuoverla
'--------------------------------------------------------
Public Function FormPrecedente() As String
 On Error GoTo EH

 FormPrecedente = StackRead()
 Exit Function

EH:
 FormPrecedente = vbNullString
 mUi.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Function

'--------------------------------------------------------
' ProvieneDa
'--------------------------------------------------------
' 1) True se l'ultima form nello stack coincide con quella passata
'--------------------------------------------------------
Public Function ProvieneDa(ByVal nomeForm As String) As Boolean
 On Error GoTo EH

 ProvieneDa = (StrComp(Nz(StackRead(), vbNullString), Nz(nomeForm, vbNullString), vbTextCompare) = 0)
 Exit Function

EH:
 ProvieneDa = False
 mUi.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Function

'--------------------------------------------------------
' NumeroFormMemorizzate
'--------------------------------------------------------
' 1) Quante voci ci sono nello stack
'--------------------------------------------------------
Public Function NumeroFormMemorizzate() As Long
 On Error GoTo EH

 NumeroFormMemorizzate = StackConta()
 Exit Function

EH:
 NumeroFormMemorizzate = 0
 mUi.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Function

'--------------------------------------------------------
' StackVuoto
'--------------------------------------------------------
' 1) True se lo stack non contiene elementi
'--------------------------------------------------------
Public Function StackVuoto() As Boolean
 On Error GoTo EH

 StackVuoto = (NumeroFormMemorizzate() = 0)
 Exit Function

EH:
 StackVuoto = True
 mUi.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Function

'--------------------------------------------------------
' PulisciStackFinoA
'--------------------------------------------------------
' 1) Cancello le form fino a trovare la maschera corrente
' 2) se true cancello anche la form corrente
'--------------------------------------------------------
Public Sub PulisciStackFinoA(ByVal nomeForm As String, Optional ByVal includiForm As Boolean = True)
 On Error GoTo EH

 If Not StackContiene(nomeForm) Then Exit Sub

 Dim frmTop As String

 Do While Not StackVuoto()
  frmTop = FormPrecedente()
  If Len(frmTop) = 0 Then Exit Do
  If StrComp(frmTop, nomeForm, vbTextCompare) = 0 Then
   If includiForm Then
    StackPop
   End If
   Exit Do
  Else
   StackPop
  End If
 Loop

 Exit Sub

EH:
 mUi.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub
'--------------------------------------------------------
' SvuotaStack
'--------------------------------------------------------
' 1) Elimina tutte le righe dello stack
' 2) Consigliato chiamarlo all'avvio applicazione o su Home
'--------------------------------------------------------
Public Sub SvuotaStack()
 On Error GoTo EH

 StackSvuota
 Exit Sub

EH:
 mUi.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Sub

'--------------------------------------------------------
' LeggiModo
'--------------------------------------------------------
' 1) Estrae il valore del parametro "mode" da OpenArgs
' 2) Esempio risultato: "new", "edit", "view"
'--------------------------------------------------------
Public Function LeggiModo(ByVal openArgs As Variant, Optional ByVal valoreDefault = vbNullString) As String
 On Error GoTo EH

 LeggiModo = LeggiParametro(openArgs, "mode", valoreDefault)
 Exit Function

EH:
 LeggiModo = vbNullString
 mUi.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Function

'--------------------------------------------------------
' LeggiParametro
'--------------------------------------------------------
' 1) Estrae da OpenArgs il valore associato alla chiave richiesta
' 2) La chiave può essere passata come stringa oppure come valore enum
'--------------------------------------------------------
Public Function LeggiParametro(ByVal openArgs As Variant, ByVal nomeParametro As String, Optional ByVal valoreDefault As String = vbNullString) As String
 On Error GoTo EH

 Dim testo As String
 Dim parti() As String
 Dim coppia() As String
 Dim elemento As Variant

 testo = Nz(openArgs, vbNullString)
 If Len(testo) = 0 Then
  LeggiParametro = valoreDefault
  Exit Function
 End If

 parti = Split(testo, ";")

 For Each elemento In parti
  If Len(CStr(elemento)) > 0 Then
   coppia = Split(CStr(elemento), "=")
   If UBound(coppia) >= 1 Then
    If StrComp(coppia(0), nomeParametro, vbTextCompare) = 0 Then
     LeggiParametro = coppia(1)
     Exit Function
    End If
   End If
  End If
 Next elemento

 LeggiParametro = valoreDefault
 Exit Function

EH:
 LeggiParametro = valoreDefault
 mUi.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Function

'--------------------------------------------------------
' EsisteParametro
'--------------------------------------------------------
' 1) True se in OpenArgs è presente la chiave richiesta
'--------------------------------------------------------
Public Function EsisteParametro(ByVal openArgs As Variant, ByVal chiave As Variant) As Boolean
 On Error GoTo EH

 EsisteParametro = (Len(LeggiParametro(openArgs, chiave)) > 0)
 Exit Function

EH:
 EsisteParametro = False
 mUi.Show "Generale", "DB_ERROR", vbCrLf, Err.Description
End Function

'========================================================
'===================== METODI PRIVATI ===================
'========================================================

'--------------------------------------------------------
' StackPush
'--------------------------------------------------------
' 1) Inserisce una form nello stack in posizione MAX(Pos)+1
'--------------------------------------------------------
Private Sub StackPush(ByVal nomeForm As String)
 On Error GoTo EH

 Dim db As DAO.Database: Set db = CurrentDb
 Dim qdf As DAO.QueryDef
 Dim nuovaPosizione As Long

 nomeForm = Trim$(nomeForm)
 If Len(nomeForm) = 0 Then Exit Sub

 nuovaPosizione = StackConta() + 1

 Set qdf = db.CreateQueryDef("", "INSERT INTO " & TBL & " (Pos, FormName) VALUES ([pPos], [pFrm]);")
 qdf.Parameters("[pPos]").Value = nuovaPosizione
 qdf.Parameters("[pFrm]").Value = nomeForm
 qdf.Execute dbFailOnError

 Set db = Nothing
 Exit Sub

EH:
 Set db = Nothing
 Err.Raise Err.Number, "cNavigationService.StackPush", Err.Description
End Sub
'--------------------------------------------------------
' StackRead
'--------------------------------------------------------
' 1) Legge l'ultima form nello stack senza rimuoverla
'--------------------------------------------------------
Private Function StackRead() As String
 On Error GoTo EH

 Dim db As DAO.Database: Set db = CurrentDb
 Dim rs As DAO.Recordset

 Set rs = db.OpenRecordset("SELECT TOP 1 FormName FROM " & TBL & " ORDER BY Pos DESC;", dbOpenSnapshot)

 If rs.EOF Then
  StackRead = vbNullString
 Else
  StackRead = Nz(rs!formName, vbNullString)
 End If

 rs.Close
 Set rs = Nothing
 Set db = Nothing

 Exit Function

EH:
 StackRead = vbNullString
 Err.Raise Err.Number, "cNavigationService.StackRead", Err.Description
End Function
'--------------------------------------------------------
' StackDeleteLast
'--------------------------------------------------------
' 1) Rimuove l'ultima form
'--------------------------------------------------------
Private Sub StackDeleteLast()
 On Error GoTo EH

 Dim db As DAO.Database: Set db = CurrentDb
 Dim ultimaPosizione As Long

 ultimaPosizione = StackConta()
 If ultimaPosizione = 0 Then Exit Sub

 Dim qdf As DAO.QueryDef
 Dim rs As DAO.Recordset

 Set qdf = db.CreateQueryDef("", "DELETE FROM " & TBL & " WHERE Pos=[pPos];")
 qdf.Parameters("[pPos]").Value = ultimaPosizione
 qdf.Execute dbFailOnError

 Set rs = Nothing
 Set qdf = Nothing
 Set db = Nothing
 Exit Sub

EH:
 Set db = Nothing
 Err.Raise Err.Number, "cNavigationService.StackDeleteLast", Err.Description
End Sub
'--------------------------------------------------------
' StackContiene
'--------------------------------------------------------
' 1) Controlla se una form è presente nello stack
'--------------------------------------------------------
Private Function StackContiene(ByVal nomeForm As String) As Boolean
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim qdf As DAO.QueryDef

    Set db = CurrentDb
    Set qdf = db.CreateQueryDef("", _
        "SELECT COUNT(*) AS Cnt FROM t_NavStack WHERE FormName=[pForm];")
    qdf.Parameters("[pForm]").Value = nomeForm

    Set rs = qdf.OpenRecordset(dbOpenSnapshot)

    StackContiene = (CLng(Nz(rs!Cnt, 0)) > 0)

    rs.Close
End Function
'--------------------------------------------------------
' StackPop
'--------------------------------------------------------
' 1) Ritorna e rimuove l'ultima form
'--------------------------------------------------------
Private Function StackPop() As String
 On Error GoTo EH

 Dim db As DAO.Database: Set db = CurrentDb
 Dim ultimaPosizione As Long

 ultimaPosizione = StackConta()
 If ultimaPosizione = 0 Then Exit Function

 Dim qdf As DAO.QueryDef
 Dim rs As DAO.Recordset

 ' 1) Leggo il nome della form
 Set qdf = db.CreateQueryDef("", "SELECT FormName FROM " & TBL & " WHERE Pos=[pPos];")
 qdf.Parameters("[pPos]").Value = ultimaPosizione

 Set rs = qdf.OpenRecordset(dbOpenSnapshot)
 If rs.EOF Then
  StackPop = vbNullString
  rs.Close
  Exit Function
 End If

 StackPop = Nz(rs!formName, vbNullString)
 rs.Close

 ' 2) Cancello la riga
 Set qdf = db.CreateQueryDef("", "DELETE FROM " & TBL & " WHERE Pos=[pPos];")
 qdf.Parameters("[pPos]").Value = ultimaPosizione
 qdf.Execute dbFailOnError

 Set rs = Nothing
 Set qdf = Nothing
 Set db = Nothing
 Exit Function

EH:
 Set rs = Nothing
 Set qdf = Nothing
 Set db = Nothing
 StackPop = vbNullString
 Err.Raise Err.Number, "cNavigationService.StackPop", Err.Description
End Function

'--------------------------------------------------------
' StackSvuota
'--------------------------------------------------------
' 1) Cancella tutte le righe della tabella stack
'--------------------------------------------------------
Private Sub StackSvuota()
 On Error GoTo EH

 Dim db As DAO.Database: Set db = CurrentDb

 db.Execute "DELETE FROM " & TBL, dbFailOnError

 Set db = Nothing
 Exit Sub

EH:
 Set db = Nothing
 Err.Raise Err.Number, "cNavigationService.StackSvuota", Err.Description
End Sub

'--------------------------------------------------------
' StackConta
'--------------------------------------------------------
' 1) Ritorna MAX(Pos) oppure 0 se vuoto
'--------------------------------------------------------
Private Function StackConta() As Long
 On Error GoTo EH

 Dim db As DAO.Database: Set db = CurrentDb
 Dim rs As DAO.Recordset

 Set rs = db.OpenRecordset("SELECT MAX(Pos) AS MaxPos FROM " & TBL & ";", dbOpenSnapshot)
 StackConta = CLng(Nz(rs!MaxPos, 0))
 rs.Close

 Set rs = Nothing
 Set db = Nothing

 Exit Function

EH:
 StackConta = 0
 Err.Raise Err.Number, "cNavigationService.StackConta", Err.Description
End Function

'--------------------------------------------------------
' ApriFormSicuro
'--------------------------------------------------------
' 1) Apre una form con o senza OpenArgs
'--------------------------------------------------------
Private Sub ApriFormSicuro(ByVal nomeForm As String, Optional ByVal parametri As String = vbNullString)
 On Error GoTo EH

 If Len(Nz(parametri, vbNullString)) = 0 Then
  DoCmd.OpenForm nomeForm
 Else
  DoCmd.OpenForm nomeForm, openArgs:=parametri
 End If

 Exit Sub
EH:
 Err.Raise Err.Number, "cNavigationService.ApriFormSicuro", Err.Description
End Sub

'--------------------------------------------------------
' CostruisciParametri
'--------------------------------------------------------
' 1) Converte il ParamArray nel formato OpenArgs
' 2) Primo elemento = mode
' 3) Successivi elementi = coppie chiave/valore
'
' Esempio:
'   2, 1, 10, 2, 5
' diventa:
'   mode=edit;IdPratica=10;IdFornitore=5
'--------------------------------------------------------
'Private Function CostruisciParametri(ByVal argomenti As Variant) As String
' On Error GoTo EH

' If IsEmpty(argomenti) Then Exit Function

' Dim n As Long
' n = UBound(argomenti) - LBound(argomenti) + 1

' If (n Mod 2) <> 0 Then
'  Err.Raise 5, "CostruisciParametri", "Servono coppie nome/valore."
' End If


' Dim indice As Long
' Dim ultimoIndice As Long
' Dim risultato As String
' Dim nomeChiave As String
' Dim valore As Variant
' Dim modo As String

' ultimoIndice = UBoundParamArray(argomenti)
' If ultimoIndice < 0 Then Exit Function

' modo = ModeToString(argomenti(0))
' If Len(modo) > 0 Then
'  risultato = "mode=" & CodificaToken(modo)
' End If

' indice = 1
' Do While indice <= ultimoIndice
'  If indice + 1 > ultimoIndice Then
'   Err.Raise vbObjectError + 2000, "cNavigationService.CostruisciParametri", "Gli argomenti devono essere passati a coppie chiave/valore."
'  End If

'  nomeChiave = ChiaveToString(argomenti(indice))
'  valore = ValueToString(argomenti(indice + 1))

'  If Len(nomeChiave) > 0 Then
'   If Len(risultato) > 0 Then risultato = risultato & ";"
'   risultato = risultato & CodificaToken(nomeChiave) & "=" & CodificaToken(valore)
'  End If

'  indice = indice + 2
' Loop

' CostruisciParametri = risultato
' Exit Function

'EH:
' Err.Raise Err.Number, "cNavigationService.CostruisciParametri", Err.Description
'End Function

'--------------------------------------------------------
' UBoundParamArray
'--------------------------------------------------------
' 1) Ritorna l'ultimo indice del ParamArray
' 2) Se il ParamArray è vuoto ritorna -1
'--------------------------------------------------------
'Private Function UBoundParamArray(ByRef argomenti() As Variant) As Long
' On Error GoTo EH

' UBoundParamArray = UBound(argomenti)
' Exit Function

'EH:
' UBoundParamArray = -1
'End Function

'--------------------------------------------------------
' ModeToString
'--------------------------------------------------------
' 1) Converte il valore numerico/stringa del mode
' 2) Personalizza qui la mappatura dei tuoi Enum
'
' Convenzione proposta:
'   1 = new
'   2 = edit
'   3 = view
'--------------------------------------------------------
'Private Function ModeToString(ByVal valore As Variant) As String
' Select Case True
'  Case VarType(valore) = vbString
'   ModeToString = LCase$(Trim$(CStr(valore)))
'  Case IsNumeric(valore)
'   Select Case CLng(valore)
'    Case 1
'     ModeToString = "new"
'    Case 2
'     ModeToString = "edit"
'    Case 3
'     ModeToString = "view"
'    Case Else
'     ModeToString = CStr(valore)
'   End Select
'  Case Else
'   ModeToString = CStr(valore)
' End Select
'End Function

'--------------------------------------------------------
' ChiaveToString
'--------------------------------------------------------
' 1) Converte il valore numerico/stringa della chiave
' 2) Personalizza qui la mappatura dei tuoi Enum
'
' Convenzione proposta:
'   1 = IdPratica
'   2 = IdFornitore
'   3 = IdCliente
'--------------------------------------------------------
'Private Function ChiaveToString(ByVal valore As Variant) As String
' Select Case True
'  Case VarType(valore) = vbString
'   ChiaveToString = Trim$(CStr(valore))
'  Case IsNumeric(valore)
'   Select Case CLng(valore)
'    Case 1
'     ChiaveToString = "IdPratica"
'    Case 2
'     ChiaveToString = "IdFornitore"
'    Case 3
'     ChiaveToString = "IdCliente"
'    Case Else
'     ChiaveToString = "K" & CStr(valore)
'   End Select
'  Case Else
'   ChiaveToString = CStr(valore)
' End Select
'End Function

'--------------------------------------------------------
' ValueToString
'--------------------------------------------------------
' 1) Converte un valore Variant in stringa
'--------------------------------------------------------
'Private Function ValueToString(ByVal valore As Variant) As String
' If IsNull(valore) Then
'  ValueToString = vbNullString
' Else
'  ValueToString = CStr(valore)
' End If
'End Function

'--------------------------------------------------------
' CodificaToken
'--------------------------------------------------------
' 1) Codifica i caratteri speciali usati nel formato OpenArgs
'--------------------------------------------------------
'Private Function CodificaToken(ByVal testo As String) As String
' Dim S As String

' S = testo
' S = Replace(S, "%", "%25")
' S = Replace(S, ";", "%3B")
' S = Replace(S, "=", "%3D")

' CodificaToken = S
'End Function

'--------------------------------------------------------
' DecodificaToken
'--------------------------------------------------------
' 1) Decodifica i caratteri speciali usati nel formato OpenArgs
'--------------------------------------------------------
'Private Function DecodificaToken(ByVal testo As String) As String
' Dim S As String

' S = testo
' S = Replace(S, "%3D", "=")
' S = Replace(S, "%3B", ";")
' S = Replace(S, "%25", "%")

' DecodificaToken = S
'End Function

'--------------------------------------------------------
' Helper per capire se il ParamArray è vuoto
'--------------------------------------------------------
'Private Function ParamArrayVuoto(ByVal argomenti As Variant) As Boolean
'    On Error GoTo EH

'    Dim x As Long
'    x = UBound(argomenti)
'    ParamArrayVuoto = False
'    Exit Function

'EH:
'    ParamArrayVuoto = True
'End Function
