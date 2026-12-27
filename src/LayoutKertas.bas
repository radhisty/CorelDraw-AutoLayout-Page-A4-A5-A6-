Attribute VB_Name = "Module1"
Option Explicit

Public Const KERTAS_W As Double = 325
Public Const KERTAS_H As Double = 485
Public Const MARGIN_MIN As Double = 5     ' tepi kosong minimal (mm)
Public Const PANJANG_GARIS As Double = 6  ' panjang garis potong (mm)
Public Const BLEED_MAKS As Double = 5     ' bleed maksimal (mm)

' ====== JALANKAN MACRO INI ======
Public Sub AutoLayoutKertas()
    If Documents.Count = 0 Then
        MsgBox "Buka dokumen dulu.", vbExclamation
        Exit Sub
    End If
    frmLayoutKertas.Show
End Sub

' Cari orientasi yang muat paling banyak
Public Sub HitungLayout(ByVal pw As Double, ByVal ph As Double, ByVal jarak As Double, _
                        w As Double, h As Double, kolom As Long, baris As Long)
    Dim k1 As Long, b1 As Long, k2 As Long, b2 As Long
    k1 = Int((KERTAS_W - 2 * MARGIN_MIN + jarak + 0.001) / (pw + jarak))
    b1 = Int((KERTAS_H - 2 * MARGIN_MIN + jarak + 0.001) / (ph + jarak))
    k2 = Int((KERTAS_W - 2 * MARGIN_MIN + jarak + 0.001) / (ph + jarak))
    b2 = Int((KERTAS_H - 2 * MARGIN_MIN + jarak + 0.001) / (pw + jarak))

    If k2 * b2 > k1 * b1 Then
        w = ph: h = pw: kolom = k2: baris = b2
    Else
        w = pw: h = ph: kolom = k1: baris = b1
    End If
End Sub

Public Sub ProsesLayout(ByVal pw As Double, ByVal ph As Double, ByVal jarak As Double, _
                        ByVal paskan As Boolean, ByVal pakaiGaris As Boolean, _
                        ByVal bleed As Double)
    Dim sr As ShapeRange, hasil As New ShapeRange
    Dim s As Shape, d As Shape
    Dim w As Double, h As Double, kolom As Long, baris As Long
    Dim r As Long, c As Long
    Dim x0 As Double, y0 As Double, cx As Double, cy As Double
    Dim putar As Boolean, sw As Double, sh As Double

    ActiveDocument.Unit = cdrMillimeter
    Set sr = ActiveSelectionRange
    If sr.Count = 0 Then
        MsgBox "Pilih dulu desainnya.", vbExclamation
        Exit Sub
    End If

    If SudahBleed(sr(1)) Then
        MsgBox "Desain ini sudah ada bleed-nya. Pilih desain asli (tanpa bleed).", vbExclamation
        Exit Sub
    End If
    ' bleed antar desain tidak boleh saling menimpa
    If bleed > jarak / 2 Then bleed = jarak / 2

    HitungLayout pw, ph, jarak, w, h, kolom, baris

    ' cek apakah desain perlu diputar dan apakah proporsinya cocok
    sw = sr.SizeWidth
    sh = sr.SizeHeight
    putar = (sw > sh) <> (w > h)
    If putar Then
        sw = sr.SizeHeight
        sh = sr.SizeWidth
    End If
    If paskan And Abs((sw / sh) / (w / h) - 1) > 0.03 Then
        If MsgBox("Proporsi desain beda dengan ukuran kertas, desain akan gepeng/melar." & vbCrLf & _
                  "Tetap lanjut?", vbYesNo + vbQuestion) = vbNo Then Exit Sub
    End If

    ActiveDocument.BeginCommandGroup "Auto Layout Kertas"
    On Error GoTo Gagal
    Application.Optimization = True

    ActivePage.SetSize KERTAS_W, KERTAS_H

    If sr.Count > 1 Then
        Set s = sr.Group
    Else
        Set s = sr(1)
    End If

    If putar Then s.Rotate 90
    If paskan Then
        s.SetSize w, h
    Else
        w = s.SizeWidth
        h = s.SizeHeight
        If kolom * w + (kolom - 1) * jarak > KERTAS_W Or _
           baris * h + (baris - 1) * jarak > KERTAS_H Then
            MsgBox "Desain lebih besar dari ukuran yang dipilih. Centang 'Paskan ukuran'.", vbExclamation
            GoTo Selesai
        End If
    End If

    ' bleed dibuat sekali, lalu ikut diduplikat
    If bleed > 0 Then Set s = BuatBleed(s, bleed)

    ' posisi kiri atas, supaya seluruh susunan ada di tengah kertas
    x0 = ActivePage.LeftX + (KERTAS_W - (kolom * w + (kolom - 1) * jarak)) / 2
    y0 = ActivePage.TopY - (KERTAS_H - (baris * h + (baris - 1) * jarak)) / 2

    For r = 0 To baris - 1
        For c = 0 To kolom - 1
            cx = x0 + c * (w + jarak) + w / 2
            cy = y0 - r * (h + jarak) - h / 2
            If r = 0 And c = 0 Then
                Set d = s
            Else
                Set d = s.Duplicate
            End If
            d.CenterX = cx
            d.CenterY = cy
            hasil.Add d
        Next c
    Next r

    If pakaiGaris Then BuatGaris hasil
    hasil.CreateSelection

Selesai:
    Application.Optimization = False
    ActiveDocument.EndCommandGroup
    ActiveWindow.Refresh
    Exit Sub
Gagal:
    MsgBox "Error: " & Err.Description, vbCritical
    Resume Selesai
End Sub

' ====== GARIS POTONG SAJA (dipanggil dari tombol di popup) ======
Public Function GarisPotongSaja()
    Dim sr As ShapeRange
    If Documents.Count = 0 Then Exit Function
    ActiveDocument.Unit = cdrMillimeter
    Set sr = ActiveSelectionRange
    If sr.Count = 0 Then
        MsgBox "Pilih semua desain yang mau diberi garis potong." & vbCrLf & _
               "Tiap desain harus sudah di-Group.", vbExclamation
        Exit Function
    End If
    ActiveDocument.BeginCommandGroup "Garis Potong"
    BuatGaris sr
    ActiveDocument.EndCommandGroup
    ActiveWindow.Refresh
End Function

Private Sub BuatGaris(sr As ShapeRange)
    Dim s As Shape
    Dim x As Double, y As Double, w As Double, h As Double
    Dim kiri As Double, kanan As Double, bawah As Double, atas As Double
    Dim xs As New Collection, ys As New Collection
    Dim garis As New ShapeRange
    Dim v As Variant, p As Double

    kiri = 1E+30: bawah = 1E+30
    kanan = -1E+30: atas = -1E+30

    For Each s In sr
        KotakPotong s, x, y, w, h
        If x < kiri Then kiri = x
        If y < bawah Then bawah = y
        If x + w > kanan Then kanan = x + w
        If y + h > atas Then atas = y + h
        TambahUnik xs, x
        TambahUnik xs, x + w
        TambahUnik ys, y
        TambahUnik ys, y + h
    Next s

    ' garis tegak di atas dan bawah susunan
    For Each v In xs
        p = Panjang(ActivePage.TopY - atas)
        If p > 0 Then garis.Add Garis1(CDbl(v), atas, CDbl(v), atas + p)
        p = Panjang(bawah - ActivePage.BottomY)
        If p > 0 Then garis.Add Garis1(CDbl(v), bawah, CDbl(v), bawah - p)
    Next v

    ' garis datar di kiri dan kanan susunan
    For Each v In ys
        p = Panjang(kiri - ActivePage.LeftX)
        If p > 0 Then garis.Add Garis1(kiri, CDbl(v), kiri - p, CDbl(v))
        p = Panjang(ActivePage.RightX - kanan)
        If p > 0 Then garis.Add Garis1(kanan, CDbl(v), kanan + p, CDbl(v))
    Next v

    If garis.Count > 1 Then
        garis.Group.Name = "GarisPotong"
    End If
End Sub

Private Function Panjang(ByVal ruang As Double) As Double
    If ruang < 1 Then
        Panjang = 0
    ElseIf ruang < PANJANG_GARIS Then
        Panjang = ruang
    Else
        Panjang = PANJANG_GARIS
    End If
End Function

Private Function Garis1(x1 As Double, y1 As Double, x2 As Double, y2 As Double) As Shape
    Dim l As Shape
    Set l = ActiveLayer.CreateLineSegment(x1, y1, x2, y2)
    l.Outline.SetProperties 0.176   ' 0.5 pt
    l.Outline.Color.CMYKAssign 0, 0, 0, 100
    Set Garis1 = l
End Function

Private Sub TambahUnik(col As Collection, ByVal nilai As Double)
    Dim v As Variant
    For Each v In col
        If Abs(v - nilai) < 0.1 Then Exit Sub
    Next v
    col.Add nilai
End Sub

' ====== BLEED SAJA (tiap objek terpilih = 1 desain) ======
Public Sub TambahBleedSaja(ByVal bleed As Double)
    Dim sr As ShapeRange, hasil As New ShapeRange
    Dim s As Shape
    If Documents.Count = 0 Or bleed <= 0 Then Exit Sub
    ActiveDocument.Unit = cdrMillimeter
    Set sr = ActiveSelectionRange
    If sr.Count = 0 Then
        MsgBox "Pilih dulu desainnya (sudah di-Group).", vbExclamation
        Exit Sub
    End If
    ActiveDocument.BeginCommandGroup "Tambah Bleed"
    On Error GoTo Gagal
    Application.Optimization = True
    For Each s In sr
        If SudahBleed(s) Then
            hasil.Add s
        Else
            hasil.Add BuatBleed(s, bleed)
        End If
    Next s
    hasil.CreateSelection
Selesai:
    Application.Optimization = False
    ActiveDocument.EndCommandGroup
    ActiveWindow.Refresh
    Exit Sub
Gagal:
    MsgBox "Error: " & Err.Description, vbCritical
    Resume Selesai
End Sub

' Cerminkan tepi desain ke luar (8 bagian: 4 sisi + 4 sudut)
Private Function BuatBleed(s As Shape, ByVal b As Double) As Shape
    Const TUMPUK As Double = 0.05   ' supaya tidak ada celah putih
    Dim x As Double, y As Double, w As Double, h As Double
    Dim rx As Double, ry As Double, rw As Double, rh As Double
    Dim cx As Double, cy As Double
    Dim ix As Long, iy As Long
    Dim bingkai As Shape, salin As Shape, trim_ As Shape, g As Shape
    Dim bagian As New ShapeRange

    s.GetBoundingBox x, y, w, h, False

    For ix = -1 To 1
        For iy = -1 To 1
            If ix <> 0 Or iy <> 0 Then
                Select Case ix
                    Case -1: rx = x - b: rw = b + TUMPUK
                    Case 0:  rx = x: rw = w
                    Case 1:  rx = x + w - TUMPUK: rw = b + TUMPUK
                End Select
                Select Case iy
                    Case -1: ry = y - b: rh = b + TUMPUK
                    Case 0:  ry = y: rh = h
                    Case 1:  ry = y + h - TUMPUK: rh = b + TUMPUK
                End Select

                Set bingkai = ActiveLayer.CreateRectangle2(rx, ry, rw, rh)
                bingkai.Fill.ApplyNoFill
                bingkai.Outline.SetNoOutline

                Set salin = s.Duplicate
                cx = x + w / 2
                cy = y + h / 2
                If ix <> 0 Then
                    salin.Flip cdrFlipHorizontal
                    cx = cx + ix * w
                End If
                If iy <> 0 Then
                    salin.Flip cdrFlipVertical
                    cy = cy + iy * h
                End If
                salin.CenterX = cx
                salin.CenterY = cy
                salin.AddToPowerClip bingkai, cdrFalse
                bagian.Add bingkai
            End If
        Next iy
    Next ix

    ' kotak tak terlihat sebagai penanda ukuran potong
    Set trim_ = ActiveLayer.CreateRectangle2(x, y, w, h)
    trim_.Fill.ApplyNoFill
    trim_.Outline.SetNoOutline
    trim_.Name = "TRIM"
    bagian.Add trim_

    s.OrderToFront
    bagian.Add s
    Set g = bagian.Group
    g.Name = "DESAIN_BLEED"
    Set BuatBleed = g
End Function

Private Function SudahBleed(s As Shape) As Boolean
    SudahBleed = (s.Name = "DESAIN_BLEED")
End Function

' Ukuran potong: pakai penanda TRIM kalau ada bleed
Private Sub KotakPotong(s As Shape, x As Double, y As Double, w As Double, h As Double)
    Dim anak As Shape
    If SudahBleed(s) Then
        For Each anak In s.Shapes
            If anak.Name = "TRIM" Then
                anak.GetBoundingBox x, y, w, h, False
                Exit Sub
            End If
        Next anak
    End If
    s.GetBoundingBox x, y, w, h, False
End Sub

