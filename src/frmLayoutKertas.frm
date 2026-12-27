VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmLayoutKertas 
   Caption         =   "UserForm1"
   ClientHeight    =   2316
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   3624
   OleObjectBlob   =   "frmLayoutKertas.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmLayoutKertas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents optA4 As MSForms.OptionButton
Attribute optA4.VB_VarHelpID = -1
Private WithEvents optA5 As MSForms.OptionButton
Attribute optA5.VB_VarHelpID = -1
Private WithEvents optA6 As MSForms.OptionButton
Attribute optA6.VB_VarHelpID = -1
Private WithEvents txtJarak As MSForms.TextBox
Attribute txtJarak.VB_VarHelpID = -1
Private WithEvents btnProses As MSForms.CommandButton
Attribute btnProses.VB_VarHelpID = -1
Private WithEvents btnGaris As MSForms.CommandButton
Attribute btnGaris.VB_VarHelpID = -1
Private WithEvents btnBleed As MSForms.CommandButton
Attribute btnBleed.VB_VarHelpID = -1
Private WithEvents txtBleed As MSForms.TextBox
Attribute txtBleed.VB_VarHelpID = -1
Private chkPaskan As MSForms.CheckBox
Private chkGaris As MSForms.CheckBox
Private lblInfo As MSForms.Label

Private Sub UserForm_Initialize()
    Dim fraUkuran As Object, fraSet As Object

    Me.Caption = "Auto Layout A3+ (325 x 485 mm)"
    Me.Width = 330
    Me.Height = 372
    Me.Font.Name = "Segoe UI"
    Me.Font.Size = 9

    ' ----- kotak pilihan ukuran -----
    Set fraUkuran = Buat(Me, "Forms.Frame.1", " Ukuran (mm) ", 12, 8, 294, 54)
    Set optA4 = Buat(fraUkuran, "Forms.OptionButton.1", "A4 210x297", 12, 12, 88, 18)
    Set optA5 = Buat(fraUkuran, "Forms.OptionButton.1", "A5 148x210", 106, 12, 88, 18)
    Set optA6 = Buat(fraUkuran, "Forms.OptionButton.1", "A6 105x148", 200, 12, 88, 18)

    ' ----- kotak pengaturan -----
    Set fraSet = Buat(Me, "Forms.Frame.1", " Pengaturan ", 12, 72, 294, 126)
    Buat fraSet, "Forms.Label.1", "Jarak antar desain (mm)", 14, 15, 150, 14
    Set txtJarak = fraSet.Controls.Add("Forms.TextBox.1")
    txtJarak.Move 200, 11, 76, 20
    txtJarak.TextAlign = 2
    txtJarak.Text = "10"

    Buat fraSet, "Forms.Label.1", "Bleed / lebihan (mm)", 14, 41, 150, 14
    Set txtBleed = fraSet.Controls.Add("Forms.TextBox.1")
    txtBleed.Move 200, 37, 76, 20
    txtBleed.TextAlign = 2
    txtBleed.Text = "4"

    Set chkPaskan = Buat(fraSet, "Forms.CheckBox.1", "Paskan ukuran desain", 14, 66, 200, 18)
    Set chkGaris = Buat(fraSet, "Forms.CheckBox.1", "Buat garis potong", 14, 88, 200, 18)
    chkPaskan.Value = True
    chkGaris.Value = True

    ' ----- info hasil -----
    Set lblInfo = Buat(Me, "Forms.Label.1", "", 12, 208, 294, 42)
    lblInfo.TextAlign = 2

    ' ----- tombol -----
    Set btnProses = Buat(Me, "Forms.CommandButton.1", "PROSES LAYOUT", 12, 256, 294, 36)
    btnProses.Font.Bold = True
    Set btnBleed = Buat(Me, "Forms.CommandButton.1", "Tambah Bleed Saja", 12, 300, 143, 28)
    Set btnGaris = Buat(Me, "Forms.CommandButton.1", "Garis Potong Saja", 163, 300, 143, 28)

    optA5.Value = True
    Info
End Sub

Private Function Buat(induk As Object, jenis As String, teks As String, _
                      l As Single, t As Single, w As Single, h As Single) As Object
    Dim c As Object
    Set c = induk.Controls.Add(jenis)
    c.Caption = teks
    c.Move l, t, w, h
    Set Buat = c
End Function

Private Sub Ukuran(pw As Double, ph As Double)
    If optA4.Value Then
        pw = 210: ph = 297
    ElseIf optA5.Value Then
        pw = 148: ph = 210
    Else
        pw = 105: ph = 148
    End If
End Sub

Private Function jarak() As Double
    jarak = Val(Replace(txtJarak.Text, ",", "."))
    If jarak < 0 Then jarak = 0
    If jarak > 30 Then jarak = 30
End Function

Private Function bleed() As Double
    bleed = Val(Replace(txtBleed.Text, ",", "."))
    If bleed < 0 Then bleed = 0
    If bleed > BLEED_MAKS Then bleed = BLEED_MAKS
End Function

Private Sub Info()
    Dim pw As Double, ph As Double, w As Double, h As Double
    Dim k As Long, b As Long
    If lblInfo Is Nothing Or txtBleed Is Nothing Then Exit Sub
    Ukuran pw, ph
    HitungLayout pw, ph, jarak, w, h, k, b
    lblInfo.Caption = "Hasil: " & k & " x " & b & " = " & k * b & " pcs" & vbCrLf & _
                      "Posisi: " & IIf(w > h, "melebar (landscape)", "tegak (portrait)")
    If bleed > jarak / 2 Then
        lblInfo.Caption = lblInfo.Caption & vbCrLf & "Bleed jadi " & jarak / 2 & " mm (ikut jarak)"
    End If
End Sub

Private Sub optA4_Click()
    Info
End Sub

Private Sub optA5_Click()
    Info
End Sub

Private Sub optA6_Click()
    Info
End Sub

Private Sub txtJarak_Change()
    Info
End Sub

Private Sub txtBleed_Change()
    Info
End Sub

Private Sub btnBleed_Click()
    Dim b As Double
    b = bleed
    Unload Me
    TambahBleedSaja b
End Sub

Private Sub btnProses_Click()
    Dim pw As Double, ph As Double, j As Double, bl As Double
    Dim paskan As Boolean, garis As Boolean
    Ukuran pw, ph
    j = jarak
    bl = bleed
    paskan = chkPaskan.Value
    garis = chkGaris.Value
    Unload Me
    ProsesLayout pw, ph, j, paskan, garis, bl
End Sub

Private Sub btnGaris_Click()
    Unload Me
    GarisPotongSaja
End Sub

