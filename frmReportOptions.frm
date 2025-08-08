' =================================================================================
' KOD BLOĞU 2: USERFORM İÇİN (GÜNCELLENMİŞ HALİ)
' =================================================================================

Private Sub UserForm_Initialize()
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        Me.cmbWorkbook.AddItem wb.Name
    Next wb
    
    Dim i As Integer
    For i = 1 To 26
        Me.cmbDateColumn.AddItem Chr(64 + i)
        Me.cmbAmountColumn.AddItem Chr(64 + i)
    Next i
    
    Me.cmbDateColumn.Value = "D"
    Me.cmbAmountColumn.Value = "E"
    Me.txtStartDate.Value = Format(Date - 30, "dd.mm.yyyy")
    Me.txtEndDate.Value = Format(Date, "dd.mm.yyyy")
    
    If Me.cmbWorkbook.ListCount > 0 Then
        Me.cmbWorkbook.ListIndex = 0
        Call cmbWorkbook_Change
    End If
End Sub

Private Sub cmbWorkbook_Change()
    Me.cmbSheet.Clear
    Dim wb As Workbook
    On Error Resume Next
    Set wb = Application.Workbooks(Me.cmbWorkbook.Value)
    If Not wb Is Nothing Then
        Dim ws As Worksheet
        For Each ws In wb.Worksheets
            Me.cmbSheet.AddItem ws.Name
        Next ws
        If Me.cmbSheet.ListCount > 0 Then Me.cmbSheet.ListIndex = 0
    End If
    On Error GoTo 0
End Sub

Private Sub chkAllDates_Click()
    ' "Tüm Tarihleri İşle" kutusu işaretlendiğinde tarih kutularını devre dışı bırak/etkinleştir
    If Me.chkAllDates.Value = True Then
        Me.txtStartDate.Enabled = False
        Me.txtEndDate.Enabled = False
    Else
        Me.txtStartDate.Enabled = True
        Me.txtEndDate.Enabled = True
    End If
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

Private Sub btnCreateReport_Click()
    Dim basTarih As Date, bitTarih As Date
    
    ' --- Kontroller ---
    If Me.cmbWorkbook.Value = "" Then MsgBox "Lütfen işlem yapılacak bir dosya seçin.", vbExclamation: Exit Sub
    If Me.cmbSheet.Value = "" Then MsgBox "Lütfen işlem yapılacak bir sayfa seçin.", vbExclamation: Exit Sub
    
    ' "Tüm Tarihleri İşle" işaretli değilse tarih formatını kontrol et
    If Me.chkAllDates.Value = False Then
        If Not IsDate(Me.txtStartDate.Value) Or Not IsDate(Me.txtEndDate.Value) Then
            MsgBox "Lütfen geçerli tarihler girin.", vbExclamation: Exit Sub
        End If
    End If
    
    If Me.cmbDateColumn.Value = "" Or Me.cmbAmountColumn.Value = "" Then MsgBox "Lütfen sütunları seçin.", vbExclamation: Exit Sub
    If Me.cmbDateColumn.Value = Me.cmbAmountColumn.Value Then MsgBox "Tarih ve Tutar sütunları aynı olamaz.", vbExclamation: Exit Sub
    
    ' --- Tarih Aralığını Ayarla ---
    If Me.chkAllDates.Value = True Then
        ' Eğer tüm tarihler seçiliyse, çok geniş bir aralık vererek filtrelemeyi etkisiz kıl.
        basTarih = CDate("01/01/1900")
        bitTarih = CDate("31/12/9999")
    Else
        basTarih = CDate(Me.txtStartDate.Value)
        bitTarih = CDate(Me.txtEndDate.Value)
    End If
    
    ' --- Diğer Değişkenleri Ata ---
    Dim hedefWb As Workbook: Set hedefWb = Application.Workbooks(Me.cmbWorkbook.Value)
    Dim hedefWsName As String: hedefWsName = Me.cmbSheet.Value
    Dim tarihSutun As String: tarihSutun = Me.cmbDateColumn.Value
    Dim tutarSutun As String: tutarSutun = Me.cmbAmountColumn.Value
    
    ' --- Ana Motoru Çağır ---
    Call AnaRaporlamaMotoru(hedefWb, hedefWsName, basTarih, bitTarih, tarihSutun, tutarSutun)
End Sub
