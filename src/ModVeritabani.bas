Attribute VB_Name = "ModVeritabani"
Option Explicit

Private Const SAYFA_ARACLAR_INDEKS As Long = 2
Private Const SAYFA_BAKIM_INDEKS As Long = 3

Public Function PlakaTemizle(ByVal plaka As String) As String
    PlakaTemizle = UCase$(Trim$(plaka))
End Function

Private Function SonSatir(ByVal ws As Worksheet, ByVal kolon As String) As Long
    SonSatir = ws.Cells(ws.Rows.Count, kolon).End(xlUp).Row
    If SonSatir < 2 Then SonSatir = 1
End Function

Public Function AracVarMi(ByVal plaka As String) As Boolean
    Dim ws As Worksheet
    Dim i As Long
    Dim aranienPlaka As String

    aranienPlaka = PlakaTemizle(plaka)
    If aranienPlaka = "" Then Exit Function

    Set ws = ThisWorkbook.Worksheets(SAYFA_ARACLAR_INDEKS)
    For i = 2 To SonSatir(ws, "A")
        If PlakaTemizle(CStr(ws.Cells(i, "A").Value)) = aranienPlaka Then
            AracVarMi = True
            Exit Function
        End If
    Next i
End Function

Public Function AracEkle(ByVal plaka As String, ByVal marka As String, ByVal model As String, ByVal yil As String, ByVal aktif As String) As Boolean
    Dim ws As Worksheet
    Dim satir As Long
    Dim yilSayi As Integer

    plaka = PlakaTemizle(plaka)
    If plaka = "" Then Err.Raise vbObjectError + 1000, "CarFreak", "Plaka boş olamaz."
    If AracVarMi(plaka) Then Err.Raise vbObjectError + 1001, "CarFreak", "Bu plakada kayıtlı bir araç var."

    If Trim$(yil) <> "" Then
        If Not IsNumeric(yil) Then Err.Raise vbObjectError + 1002, "CarFreak", "Yıl sayısal olmalı."
        yilSayi = CInt(yil)
        If yilSayi < 1900 Or yilSayi > 2100 Then Err.Raise vbObjectError + 1003, "CarFreak", "Yıl 1900 ile 2100 arasında olmalı."
    End If

    Set ws = ThisWorkbook.Worksheets(SAYFA_ARACLAR_INDEKS)
    satir = SonSatir(ws, "A") + 1
    ws.Cells(satir, "A").Value = plaka
    ws.Cells(satir, "B").Value = Trim$(marka)
    ws.Cells(satir, "C").Value = Trim$(model)
    If Trim$(yil) <> "" Then ws.Cells(satir, "D").Value = yilSayi
    If Trim$(aktif) = "" Then
        ws.Cells(satir, "E").Value = "Evet"
    Else
        ws.Cells(satir, "E").Value = Trim$(aktif)
    End If
    AracEkle = True
End Function

Public Function BakimEkle(ByVal tarih As String, ByVal plaka As String, ByVal bakimTuru As String, ByVal aciklama As String, ByVal kilometre As String, ByVal maliyet As String, ByVal servis As String) As Boolean
    Dim ws As Worksheet
    Dim satir As Long

    plaka = PlakaTemizle(plaka)
    If plaka = "" Then Err.Raise vbObjectError + 1010, "CarFreak", "Plaka boş olamaz."
    If Not AracVarMi(plaka) Then Err.Raise vbObjectError + 1011, "CarFreak", "Bu plakada kayıtlı araç yok. Önce aracı ekleyin."
    If Not IsDate(tarih) Then Err.Raise vbObjectError + 1012, "CarFreak", "Tarih geçerli değil. Örnek: 31.12.2025"
    If Trim$(bakimTuru) = "" Then Err.Raise vbObjectError + 1013, "CarFreak", "Bakım türü boş olamaz."
    If Trim$(kilometre) <> "" Then
        If Not IsNumeric(kilometre) Then Err.Raise vbObjectError + 1014, "CarFreak", "Kilometre sayısal olmalı."
    End If
    If Trim$(maliyet) <> "" Then
        If Not IsNumeric(maliyet) Then Err.Raise vbObjectError + 1015, "CarFreak", "Maliyet sayısal olmalı."
    End If

    Set ws = ThisWorkbook.Worksheets(SAYFA_BAKIM_INDEKS)
    satir = SonSatir(ws, "A") + 1
    ws.Cells(satir, "A").Value = CDate(tarih)
    ws.Cells(satir, "A").NumberFormat = "dd.mm.yyyy"
    ws.Cells(satir, "B").Value = plaka
    ws.Cells(satir, "C").Value = Trim$(bakimTuru)
    ws.Cells(satir, "D").Value = Trim$(aciklama)
    If Trim$(kilometre) <> "" Then ws.Cells(satir, "E").Value = CDbl(kilometre)
    If Trim$(maliyet) <> "" Then
        ws.Cells(satir, "F").Value = CDbl(maliyet)
        ws.Cells(satir, "F").NumberFormat = "#,##0.00"
    End If
    ws.Cells(satir, "G").Value = Trim$(servis)
    BakimEkle = True
End Function

Public Sub BakimGecmisiDoldur(ByVal wsAs As Worksheet, ByVal plaka As String)
    Dim wsKayit As Worksheet
    Dim i As Long
    Dim satir As Long
    Dim bulunan As Long

    plaka = PlakaTemizle(plaka)
    If plaka = "" Then Exit Sub

    Set wsKayit = ThisWorkbook.Worksheets(SAYFA_BAKIM_INDEKS)
    wsAs.Range("I10").Value = plaka
    wsAs.Range("G13:L212").ClearContents
    satir = 13
    bulunan = 0

    For i = SonSatir(wsKayit, "A") To 2 Step -1
        If PlakaTemizle(CStr(wsKayit.Cells(i, "B").Value)) = plaka Then
            If satir > 212 Then Exit For
            wsAs.Cells(satir, "G").Value = wsKayit.Cells(i, "A").Value
            wsAs.Cells(satir, "G").NumberFormat = "dd.mm.yyyy"
            wsAs.Cells(satir, "H").Value = wsKayit.Cells(i, "C").Value
            wsAs.Cells(satir, "I").Value = wsKayit.Cells(i, "D").Value
            wsAs.Cells(satir, "J").Value = wsKayit.Cells(i, "E").Value
            wsAs.Cells(satir, "K").Value = wsKayit.Cells(i, "F").Value
            wsAs.Cells(satir, "K").NumberFormat = "#,##0.00"
            wsAs.Cells(satir, "L").Value = wsKayit.Cells(i, "G").Value
            satir = satir + 1
            bulunan = bulunan + 1
        End If
    Next i

    If bulunan = 0 Then
        wsAs.Range("G13").Value = "Bu araca ait bakım kaydı bulunmuyor."
    End If
End Sub
