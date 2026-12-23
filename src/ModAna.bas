Attribute VB_Name = "ModAna"
Option Explicit

Public Sub Auto_Open()
    ThisWorkbook.Worksheets("CarFreak").Activate
End Sub

Public Sub AnaPanelGoster()
    ThisWorkbook.Worksheets("CarFreak").Activate
End Sub

Public Sub YeniAracEkle()
    Dim plaka As String
    Dim marka As String
    Dim model As String
    Dim yil As String
    Dim aktif As String

    On Error GoTo Hata
    plaka = InputBox("Plakayı girin:", "Yeni Araç", "")
    If plaka = "" Then Exit Sub
    marka = InputBox("Markayı girin:", "Yeni Araç", "")
    model = InputBox("Modeli girin:", "Yeni Araç", "")
    yil = InputBox("Yılı girin (boş bırakılabilir):", "Yeni Araç", "")
    aktif = InputBox("Aktif mi? (Evet/Hayır)", "Yeni Araç", "Evet")

    If Not AracEkle(plaka, marka, model, yil, aktif) Then Err.Raise vbObjectError + 1100, "CarFreak", "Araç eklenemedi."
    MsgBox "Araç eklendi.", vbInformation, "CarFreak"
    AnaPanelGoster
    Exit Sub
Hata:
    MsgBox Err.Description, vbExclamation, "CarFreak"
End Sub

Public Sub YeniBakimKaydet()
    Dim tarih As String
    Dim plaka As String
    Dim bakimTuru As String
    Dim aciklama As String
    Dim kilometre As String
    Dim maliyet As String
    Dim servis As String

    On Error GoTo Hata
    tarih = InputBox("Bakım tarihini girin (gg.aa.yyyy):", "Yeni Bakım", Format$(Date, "dd.mm.yyyy"))
    If tarih = "" Then Exit Sub
    plaka = InputBox("Plakayı girin:", "Yeni Bakım", "")
    If plaka = "" Then Exit Sub
    bakimTuru = InputBox("Bakım türünü girin:", "Yeni Bakım", "")
    If bakimTuru = "" Then Exit Sub
    aciklama = InputBox("Yapılan işlemleri açıklayın:", "Yeni Bakım", "")
    kilometre = InputBox("Kilometreyi girin (boş bırakılabilir):", "Yeni Bakım", "")
    maliyet = InputBox("Maliyeti girin (boş bırakılabilir):", "Yeni Bakım", "")
    servis = InputBox("Servisi girin (boş bırakılabilir):", "Yeni Bakım", "")

    If Not BakimEkle(tarih, plaka, bakimTuru, aciklama, kilometre, maliyet, servis) Then Err.Raise vbObjectError + 1101, "CarFreak", "Bakım kaydı eklenemedi."
    BakimGecmisiDoldur ThisWorkbook.Worksheets("CarFreak"), plaka
    MsgBox "Bakım kaydı eklendi.", vbInformation, "CarFreak"
    AnaPanelGoster
    Exit Sub
Hata:
    MsgBox Err.Description, vbExclamation, "CarFreak"
End Sub
