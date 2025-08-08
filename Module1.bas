' =================================================================================
' KOD BLOĞU 1: MODULE İÇİN (GÜNCELLENMİŞ HALİ)
' =================================================================================
Sub RaporUygulamasiniBaslat()
    ' Formun, arkadaki Excel'i kilitlememesi için "vbModeless" kipinde açılır.
    frmReportOptions.Show vbModeless
End Sub

Sub AnaRaporlamaMotoru(ByVal kaynakWb As Workbook, ByVal kaynakWsName As String, ByVal baslangicTarihi As Date, ByVal bitisTarihi As Date, ByVal tarihSutunHarfi As String, ByVal tutarSutunHarfi As String)
    Dim kaynakWs As Worksheet
    Set kaynakWs = kaynakWb.Worksheets(kaynakWsName)
    
    Dim sonSatir As Long, i As Long
    Dim veriArabellegi As Variant
    Dim hamTarihDegeri As Date, gunlukAnahtar As Date, tutarDegeri As Double
    Dim gunlukToplamlar As Object: Set gunlukToplamlar = CreateObject("Scripting.Dictionary")
    Dim hamDeger As Variant
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    
    ' --- AŞAMA 1: HESAPLAMA ---
    sonSatir = kaynakWs.Cells(kaynakWs.Rows.Count, tarihSutunHarfi).End(xlUp).Row
    If sonSatir < 2 Then GoTo CikisNoktasi

    veriArabellegi = kaynakWs.Range(kaynakWs.Cells(1, kaynakWs.Columns(tarihSutunHarfi).Column), kaynakWs.Cells(sonSatir, kaynakWs.Columns(tutarSutunHarfi).Column)).Value
    Dim tarihSutunIndex As Long: tarihSutunIndex = 1
    Dim tutarSutunIndex As Long: tutarSutunIndex = kaynakWs.Columns(tutarSutunHarfi).Column - kaynakWs.Columns(tarihSutunHarfi).Column + 1
    
    For i = 2 To UBound(veriArabellegi, 1)
        hamDeger = veriArabellegi(i, tarihSutunIndex)
        If IsDate(hamDeger) And IsNumeric(veriArabellegi(i, tutarSutunIndex)) Then
            On Error Resume Next
            hamTarihDegeri = CDate(hamDeger)
            If Err.Number <> 0 Then
                Err.Clear
                GoTo SonrakiDondu
            End If
            On Error GoTo 0
            
            ' <-- GÜNCELLEME: Overflow hatasını önlemek için karşılaştırma mantığı değiştirildi.
            If DateValue(hamTarihDegeri) >= baslangicTarihi And DateValue(hamTarihDegeri) <= bitisTarihi Then
                gunlukAnahtar = DateValue(hamTarihDegeri)
                tutarDegeri = CDbl(veriArabellegi(i, tutarSutunIndex))
                If gunlukToplamlar.Exists(gunlukAnahtar) Then
                    gunlukToplamlar(gunlukAnahtar) = gunlukToplamlar(gunlukAnahtar) + tutarDegeri
                Else
                    gunlukToplamlar.Add gunlukAnahtar, tutarDegeri
                End If
            End If
        End If
SonrakiDondu:
    Next i
    
    If gunlukToplamlar.Count = 0 Then
        MsgBox "Belirtilen tarih aralığında hiç veri bulunamadı.", vbInformation
        GoTo CikisNoktasi
    End If
    
    ' --- AŞAMA 2: ARA TOPLAMLARI YAZMA ---
    sonSatir = kaynakWs.Cells(kaynakWs.Rows.Count, tarihSutunHarfi).End(xlUp).Row
    
    For i = sonSatir To 2 Step -1
        Dim mevcutTarih As Date
        Dim sonrakiTarihDegeri As Variant
        
        If IsDate(kaynakWs.Cells(i, tarihSutunHarfi).Value) Then
            mevcutTarih = DateValue(kaynakWs.Cells(i, tarihSutunHarfi).Value)
            
            If i = sonSatir Then
                sonrakiTarihDegeri = mevcutTarih
            Else
                sonrakiTarihDegeri = kaynakWs.Cells(i + 1, tarihSutunHarfi).Value
            End If
            
            If i = sonSatir Or (IsDate(sonrakiTarihDegeri) And mevcutTarih <> DateValue(sonrakiTarihDegeri)) Then
                If gunlukToplamlar.Exists(mevcutTarih) Then
                    kaynakWs.Rows(i + 1).Insert
                    With kaynakWs.Cells(i + 1, tutarSutunHarfi)
                        .Value = gunlukToplamlar(mevcutTarih)
                        .NumberFormat = "#,##0.00 TL"
                        .Font.Bold = True
                    End With
                    With kaynakWs.Cells(i + 1, kaynakWs.Columns(tutarSutunHarfi).Column - 1)
                        .Value = Format(mevcutTarih, "dd.mm.yyyy") & " Toplamı"
                        .Font.Bold = True
                        .HorizontalAlignment = xlRight
                    End With
                End If
            End If
        End If
    Next i
    
    MsgBox "İşlem tamamlandı! Ara toplamlar kaynak dosyaya eklendi.", vbInformation

CikisNoktasi:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
End Sub
