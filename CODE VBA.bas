Option Explicit

Private Sub cmd_reset_Click()
    UserForm_Initialize
End Sub

Private Sub cmd_thoat_Click()
    Unload Me
End Sub

Private Sub UserForm_Initialize()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim BaoCao As Variant
    Dim i As Long, j As Long
    Dim pDate As Variant, pMaKH As String, pTenKH As String
    Dim tMaHH As String, tTenHH As String
    Dim foundItems As Boolean
    
    ' 1. Khoi tao Sheet va vung du lieu
    Set ws = ActiveSheet
    lastRow = ws.Range("A5").End(xlDown).row
    If lastRow < 5 Then Exit Sub

    BaoCao = ws.Range("A5:K" & lastRow).Value
    
    ListBox1.Clear
    ListBox1.ColumnCount = 1
    
    Const colNgay = 1
    Const colHD = 2
    Const colMaHH = 4
    Const colTenHH = 3
    Const colSL = 6
    Const colGia = 7
    Const colMaKH = 10
    Const colTenKH = 11
    
    Dim maKM As String
    Dim processedOrders As String: processedOrders = "|"
    Dim isMatch As Boolean
    Dim prefix As String
    
    ' 2. Duyet mang tim don hang co Khuyen Mai
    For i = 1 To UBound(BaoCao, 1)
        maKM = CStr(BaoCao(i, colMaHH))
        ' Dieu kien: La hang KM (VIMATT hoac ALIAS) co gia <= 1000
        If (maKM = "920206045065" Or maKM = "92020604506512") And val(BaoCao(i, colGia)) <= 1000 Then
            pDate = BaoCao(i, colNgay)
            'kiem tra ngay KM nam trong khoang thoi gian quy dinh
            If Not IsDate(pDate) Then GoTo SkipRow1
            If CDate(pDate) < DateSerial(2026, 6, 15) Or CDate(pDate) > DateSerial(2026, 7, 31) Then GoTo SkipRow1

            'lay thong tin khac
            pMaKH = CStr(BaoCao(i, colMaKH))
            pTenKH = CStr(BaoCao(i, colTenKH))

            'tao ma don hang (processedOrders, Ngay_HD_MaKH, dung de tinh tong don hang)
            Dim pHD As String
            pHD = CStr(BaoCao(i, colHD))
            Dim orderKey As String
            orderKey = pDate & "_" & pMaKH & "_" & pHD
            If InStr(1, processedOrders, "|" & orderKey & "|") > 0 Then GoTo SkipRow1
            processedOrders = processedOrders & orderKey & "|"
            
            Dim Quota_Vimatt As Long: Quota_Vimatt = 0
            Dim Quota_Alias As Long: Quota_Alias = 0
            Dim SL_SeeFly As Long: SL_SeeFly = 0
            Dim KM_Vimatt As Double: KM_Vimatt = 0
            Dim KM_Alias As Double: KM_Alias = 0
            
            ' Tinh tong khuyen mai va quota trong don hang
            For j = 1 To UBound(BaoCao, 1)
                If BaoCao(j, colNgay) = pDate And CStr(BaoCao(j, colMaKH)) = pMaKH And CStr(BaoCao(j, colHD)) = pHD Then
                    tMaHH = CStr(BaoCao(j, colMaHH))
                    tTenHH = CStr(BaoCao(j, colTenHH))
                    
                    ' Tinh hang KM mien phi
                    If val(BaoCao(j, colGia)) <= 1000 Then
                        If tMaHH = "920206045065" Then KM_Vimatt = KM_Vimatt + val(BaoCao(j, colSL))
                        If tMaHH = "92020604506512" Then KM_Alias = KM_Alias + val(BaoCao(j, colSL))
                    Else
                        ' Hang mua tinh tien, kiem tra quota
                        prefix = Left(tMaHH, 2)
                        
                        If prefix = "91" Then
                            If InStr(1, tTenHH, "ST", vbTextCompare) > 0 Or InStr(1, tTenHH, "CT", vbTextCompare) > 0 Or _
                               InStr(1, tTenHH, "TP", vbTextCompare) > 0 Or InStr(1, tTenHH, "TM", vbTextCompare) > 0 Or _
                               InStr(1, tTenHH, "TMD", vbTextCompare) > 0 Or InStr(1, tTenHH, "PI", vbTextCompare) > 0 Or _
                               InStr(1, tTenHH, "CI", vbTextCompare) > 0 Then
                                Quota_Vimatt = Quota_Vimatt + val(BaoCao(j, colSL)) 'tong ga bo KM ruot goi vimatt
                            ElseIf InStr(1, tTenHH, "SD", vbTextCompare) > 0 Or InStr(1, tTenHH, "TE", vbTextCompare) > 0 Or InStr(1, tTenHH, "TD", vbTextCompare) > 0 Then
                                Quota_Alias = Quota_Alias + val(BaoCao(j, colSL)) 'tong ga bo KM ruot goi alias
                            End If
                        ElseIf prefix >= "60" And prefix <= "67" Then
                            If InStr(1, tTenHH, "rex", vbTextCompare) = 0 Then
                                If InStr(1, tTenHH, "See", vbTextCompare) > 0 Or InStr(1, tTenHH, "FLY", vbTextCompare) > 0 Then
                                    SL_SeeFly = SL_SeeFly + val(BaoCao(j, colSL)) 'tong dem bong see, fly mua de tinh KM
                                Else
                                    Quota_Vimatt = Quota_Vimatt + val(BaoCao(j, colSL)) 'tong dem bong khac mua de tinh KM
                                End If
                            End If
                        ElseIf prefix = "13" Or prefix = "68" Or prefix = "69" Or prefix = "77" Or prefix = "79" Then
                            Quota_Vimatt = Quota_Vimatt + val(BaoCao(j, colSL)) 'tong tat ca cac loai dem khac mua de tinh KM
                        ElseIf prefix = "80" Then
                            If Left(tMaHH, 4) = "8030" Then
                                Quota_Vimatt = Quota_Vimatt + val(BaoCao(j, colSL))
                            End If
                        ElseIf prefix = "78" Then
                            If Left(tMaHH, 4) = "7800" Then
                                Quota_Vimatt = Quota_Vimatt + val(BaoCao(j, colSL))
                            End If
                        ElseIf prefix = "81" Then
                            If Left(tMaHH, 4) = "8175" Or Left(tMaHH, 4) = "8176" Or Left(tMaHH, 4) = "8138" Or Left(tMaHH, 4) = "8171" Then
                                Quota_Vimatt = Quota_Vimatt + val(BaoCao(j, colSL))
                            End If
                        End If
                    End If
                End If
            Next j
            
            ' Cong them quota tu d?m See va FLY (Mua 2 tang 1)
            Quota_Vimatt = Quota_Vimatt + Int(SL_SeeFly / 2)
            
            ' In ra thong tin
            ListBox1.AddItem Format(pDate, "dd/MM/yyyy") & "|" & pHD & "|" & pMaKH & "|" & pTenKH
            If KM_Vimatt > 0 Then ListBox1.AddItem "                      KM: " & KM_Vimatt & " ruét gèi VIMATT"
            If KM_Alias > 0 Then ListBox1.AddItem "                      KM: " & KM_Alias & " ruét gèi ALIAS"
            
            foundItems = False
            
            ' Liet ke cac mat hang da mua
            For j = 1 To UBound(BaoCao, 1)
                If BaoCao(j, colNgay) = pDate And CStr(BaoCao(j, colMaKH)) = pMaKH And CStr(BaoCao(j, colHD)) = pHD And val(BaoCao(j, colGia)) > 1000 Then
                    tMaHH = CStr(BaoCao(j, colMaHH))
                    tTenHH = CStr(BaoCao(j, colTenHH))
                    isMatch = False
                    prefix = Left(tMaHH, 2)
                    
                    If prefix = "91" Then
                        If InStr(1, tTenHH, "ST", vbTextCompare) > 0 Or InStr(1, tTenHH, "CT", vbTextCompare) > 0 Or _
                           InStr(1, tTenHH, "TP", vbTextCompare) > 0 Or InStr(1, tTenHH, "TM", vbTextCompare) > 0 Or _
                           InStr(1, tTenHH, "TMD", vbTextCompare) > 0 Or InStr(1, tTenHH, "PI", vbTextCompare) > 0 Or _
                           InStr(1, tTenHH, "CI", vbTextCompare) > 0 Or _
                           InStr(1, tTenHH, "SD", vbTextCompare) > 0 Or InStr(1, tTenHH, "TE", vbTextCompare) > 0 Or InStr(1, tTenHH, "TD", vbTextCompare) > 0 Then
                            isMatch = True
                        End If
                    ElseIf prefix >= "60" And prefix <= "67" Then
                        If InStr(1, tTenHH, "rex", vbTextCompare) = 0 Then isMatch = True
                    ElseIf prefix = "13" Or prefix = "68" Or prefix = "69" Or prefix = "77" Or prefix = "79" Then
                        isMatch = True
                    ElseIf prefix = "80" Then
                        If Left(tMaHH, 4) = "8030" Then isMatch = True
                    ElseIf prefix = "78" Then
                        If Left(tMaHH, 4) = "7800" Then isMatch = True
                    ElseIf prefix = "81" Then
                        If Left(tMaHH, 4) = "8175" Or Left(tMaHH, 4) = "8176" Or Left(tMaHH, 4) = "8138" Or Left(tMaHH, 4) = "8171" Then isMatch = True
                    End If
                    
                    If isMatch Then
                        foundItems = True
                        ListBox1.AddItem "     + §· mua: " & tMaHH & " - " & tTenHH & " | SL: " & BaoCao(j, colSL)
                    End If
                End If
            Next j
            
            If Not foundItems Then
                ListBox1.AddItem "      + (Kh«ng t×m thÊy s¶n phÈm khíp ®iÒu kiÖn)"
            End If
            
            ' Kiem tra logic tang qua
            Dim errVimatt As String, errAlias As String
            errVimatt = ""
            errAlias = ""
            
            If KM_Vimatt > Quota_Vimatt Then errVimatt = " (Sai VIMATT: Cã " & Quota_Vimatt & " quota nh­ng KM " & KM_Vimatt & ")"
            If KM_Alias > Quota_Alias Then errAlias = " (Sai ALIAS: Cã " & Quota_Alias & " quota nh­ng KM " & KM_Alias & ")"
            
            If errVimatt = "" And errAlias = "" Then
                ListBox1.AddItem "   =>                                                                                                                                              ChÝnh x¸c"
            Else
                ListBox1.AddItem "   => " & String(40, "#") & "Kh«ng chÝnh x¸c" & errVimatt & errAlias & String(40, "#")
            End If
            
            ListBox1.AddItem String(80, "-")
SkipRow1:
        End If
    Next i
    
    If ListBox1.ListCount = 0 Then
        ListBox1.AddItem "=> Kh«ng t×m thÊy d÷ liÖu khuyÕn m¹i nµo trong kho¶ng thêi gian nµy."
    End If
End Sub

'==================================================================================================

Private Sub cmd_check_Click()
    Dim ws As Worksheet
    Dim BaoCao As Variant
    Dim lastRow As Long
    Dim i As Long, j As Long
    Dim pMaKH As String, pTenKH As String
    Dim maKM As String, pDate As Variant
    Dim countLoi As Long
    
    Set ws = ActiveSheet
    lastRow = ws.Range("A5").End(xlDown).row
    If lastRow < 5 Then Exit Sub
    
    BaoCao = ws.Range("A5:K" & lastRow).Value
    
    ListBox1.Clear
    ListBox1.ColumnCount = 1
    ListBox1.ColumnWidths = "100 pt"
    
    Const colNgay = 1
    Const colHD = 2
    Const colMaHH = 4
    Const colTenHH = 3
    Const colSL = 6
    Const colGia = 7
    Const colMaKH = 10
    Const colTenKH = 11
    
    ListBox1.AddItem String(50, "=")
    ListBox1.AddItem "  B¸o c¸o khuyÕn m·i bÞ tÝnh tiÒn"
    ListBox1.AddItem String(50, "=")
    ListBox1.AddItem ""
    
    countLoi = 0
    Dim processedOrders As String: processedOrders = "|"
    Dim prefix As String, tMaHH As String, tTenHH As String
    
    For i = 1 To UBound(BaoCao, 1)
        maKM = CStr(BaoCao(i, colMaHH))
        
        ' Kiem tra neu Hang KM bi tinh tien > 1000
        If (maKM = "920206045065" Or maKM = "92020604506512") And val(BaoCao(i, colGia)) > 1000 Then
            pDate = BaoCao(i, colNgay)
            
            If Not IsDate(pDate) Then GoTo SkipRow2
            If CDate(pDate) < DateSerial(2026, 6, 15) Or CDate(pDate) > DateSerial(2026, 7, 31) Then GoTo SkipRow2
            
            pMaKH = CStr(BaoCao(i, colMaKH))
            pTenKH = CStr(BaoCao(i, colTenKH))
            Dim pHD As String
            pHD = CStr(BaoCao(i, colHD))
            
            Dim orderKey As String
            orderKey = pDate & "_" & pMaKH & "_" & pHD & "_" & maKM
            If InStr(1, processedOrders, "|" & orderKey & "|") > 0 Then GoTo SkipRow2
            processedOrders = processedOrders & orderKey & "|"
            
            Dim Quota_Vimatt As Long: Quota_Vimatt = 0
            Dim Quota_Alias As Long: Quota_Alias = 0
            Dim SL_SeeFly As Long: SL_SeeFly = 0
            Dim KM_Vimatt_Free As Double: KM_Vimatt_Free = 0
            Dim KM_Alias_Free As Double: KM_Alias_Free = 0
            Dim KM_Vimatt_Charged As Double: KM_Vimatt_Charged = 0
            Dim KM_Alias_Charged As Double: KM_Alias_Charged = 0
            
            For j = 1 To UBound(BaoCao, 1)
                If BaoCao(j, colNgay) = pDate And CStr(BaoCao(j, colMaKH)) = pMaKH And CStr(BaoCao(j, colHD)) = pHD Then
                    tMaHH = CStr(BaoCao(j, colMaHH))
                    tTenHH = CStr(BaoCao(j, colTenHH))
                    
                    If tMaHH = "920206045065" Then
                        If val(BaoCao(j, colGia)) <= 1000 Then KM_Vimatt_Free = KM_Vimatt_Free + val(BaoCao(j, colSL)) Else KM_Vimatt_Charged = KM_Vimatt_Charged + val(BaoCao(j, colSL))
                    End If
                    If tMaHH = "92020604506512" Then
                        If val(BaoCao(j, colGia)) <= 1000 Then KM_Alias_Free = KM_Alias_Free + val(BaoCao(j, colSL)) Else KM_Alias_Charged = KM_Alias_Charged + val(BaoCao(j, colSL))
                    End If
                    
                    If val(BaoCao(j, colGia)) > 1000 Then
                        prefix = Left(tMaHH, 2)
                        If prefix = "91" Then
                            If InStr(1, tTenHH, "ST", vbTextCompare) > 0 Or InStr(1, tTenHH, "CT", vbTextCompare) > 0 Or _
                               InStr(1, tTenHH, "TP", vbTextCompare) > 0 Or InStr(1, tTenHH, "TM", vbTextCompare) > 0 Or _
                               InStr(1, tTenHH, "TMD", vbTextCompare) > 0 Or InStr(1, tTenHH, "PI", vbTextCompare) > 0 Or _
                               InStr(1, tTenHH, "CI", vbTextCompare) > 0 Then
                                Quota_Vimatt = Quota_Vimatt + val(BaoCao(j, colSL))
                            ElseIf InStr(1, tTenHH, "SD", vbTextCompare) > 0 Or InStr(1, tTenHH, "TE", vbTextCompare) > 0 Or InStr(1, tTenHH, "TD", vbTextCompare) > 0 Then
                                Quota_Alias = Quota_Alias + val(BaoCao(j, colSL))
                            End If
                        ElseIf prefix >= "60" And prefix <= "67" Then
                            If InStr(1, tTenHH, "rex", vbTextCompare) = 0 Then
                                If InStr(1, tTenHH, "See", vbTextCompare) > 0 Or InStr(1, tTenHH, "FLY", vbTextCompare) > 0 Then
                                    SL_SeeFly = SL_SeeFly + val(BaoCao(j, colSL))
                                Else
                                    Quota_Vimatt = Quota_Vimatt + val(BaoCao(j, colSL))
                                End If
                            End If
                        ElseIf prefix = "13" Or prefix = "68" Or prefix = "69" Or prefix = "77" Or prefix = "79" Then
                            Quota_Vimatt = Quota_Vimatt + val(BaoCao(j, colSL))
                        ElseIf prefix = "80" Then
                            If Left(tMaHH, 4) = "8030" Then
                                Quota_Vimatt = Quota_Vimatt + val(BaoCao(j, colSL))
                            End If
                        ElseIf prefix = "78" Then
                            If Left(tMaHH, 4) = "7800" Then
                                Quota_Vimatt = Quota_Vimatt + val(BaoCao(j, colSL))
                            End If
                        ElseIf prefix = "81" Then
                            If Left(tMaHH, 4) = "8175" Or Left(tMaHH, 4) = "8176" Or Left(tMaHH, 4) = "8138" Or Left(tMaHH, 4) = "8171" Then
                                Quota_Vimatt = Quota_Vimatt + val(BaoCao(j, colSL))
                            End If
                        End If
                    End If
                End If
            Next j
            
            Quota_Vimatt = Quota_Vimatt + Int(SL_SeeFly / 2)
            
            Dim hasError As Boolean: hasError = False
            Dim errMsg As String: errMsg = ""
            
            If maKM = "920206045065" And Quota_Vimatt > KM_Vimatt_Free And KM_Vimatt_Charged > 0 Then
                hasError = True
                errMsg = "=> Lçi: §· mua " & Quota_Vimatt & " SP (hoÆc " & SL_SeeFly & " SP nhãm See/Fly), nh­ng chØ ®îc " & KM_Vimatt_Free & " KM miªn phÝ." & vbCrLf & _
                         "=> BÞ tÝnh tiÒn sai m· VIMATT (Tæng SL bÞ tÝnh tiÒn: " & KM_Vimatt_Charged & ")"
            End If
            If maKM = "92020604506512" And Quota_Alias > KM_Alias_Free And KM_Alias_Charged > 0 Then
                hasError = True
                errMsg = "=> Lçi: §· mua " & Quota_Alias & " SP, nh­ng chØ ®îc " & KM_Alias_Free & " KM miªn phÝ." & vbCrLf & _
                         "=> BÞ tÝnh tiÒn sai m· ALIAS (Tæng SL bÞ tÝnh tiÒn: " & KM_Alias_Charged & ")"
            End If
            
            If hasError Then
                countLoi = countLoi + 1
                ListBox1.AddItem Format(pDate, "dd/MM/yyyy") & "|" & pHD & "|" & pMaKH & "|" & pTenKH
                Dim lines() As String, line As Variant
                lines = Split(errMsg, vbCrLf)
                For Each line In lines
                    ListBox1.AddItem line
                Next line
                ListBox1.AddItem ""
            End If
SkipRow2:
        End If
    Next i
    
    If countLoi = 0 Then
        ListBox1.AddItem "Kh«ng ph¸t hiÖn lçi tÝnh tiÒn khuyÕn m¹i."
    Else
        ListBox1.AddItem "C¶nh b¸o! §· ph¸t hiÖn " & countLoi & " tr­êng hîp bÞ tÝnh tiÒn khuyÕn m¹i."
    End If
    
    ListBox1.AddItem String(50, "=")
End Sub

Private Sub ListBox1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim selText As String
    Dim idx As Long
    
    If ListBox1.ListIndex >= 0 Then
        idx = ListBox1.ListIndex
        
        ' Quet nguoc len tren de tim dong chua thong tin
        Do While idx >= 0
            selText = ListBox1.List(idx)
            If selText Like "##/##/####|*" Then Exit Do
            idx = idx - 1
        Loop
        
        If idx >= 0 Then
            Dim pNgay As String, pHD As String, pMaKH As String
            On Error GoTo ErrHandler
            
            Dim arr() As String
            arr = Split(selText, "|")
            
            pNgay = Trim(arr(0))
            pHD = Trim(arr(1))
            pMaKH = Trim(arr(2))
            
            Dim ws As Worksheet
            Set ws = ActiveSheet
            Dim r As Long
            Dim lastRow As Long
            Dim data As Variant
            lastRow = ws.Range("A5").End(xlDown).row
            data = ws.Range("A1:L" & lastRow).Value
            
            For r = 5 To lastRow
                If data(r, 1) = pNgay And _
                   data(r, 2) = pHD And _
                   data(r, 10) = pMaKH Then
                   
                    ws.Rows(r).Select
                    
                    With frm_chi_tiet_hd
                        Load frm_chi_tiet_hd
                        .hienThiCach2 pNgay, pHD, pMaKH
                        '.Show
                    End With
                    
                    Exit Sub
                End If
            Next r
            
            MsgBox "Kh«ng t×m thÊy d÷ liÖu ho¸ ®¬n nµy trªn Sheet!", vbExclamation
            Exit Sub
ErrHandler:
            MsgBox "Lçi ®äc th«ng tin tõ dßng nµy.", vbExclamation
        End If
    End If
End Sub

'==================================================================================================

Private Sub cmd_check_selection_Click()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    
    Dim area As Range, rw As Range
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    ' Thu thap cac dong doc nhat tu vung chon
    If TypeName(Selection) <> "Range" Then
        MsgBox "Vui lßng chän d÷ liÖu trªn b¶ng tÝnh."
        Exit Sub
    End If
    
    For Each area In Selection.Areas
        For Each rw In area.Rows
            If rw.row >= 5 Then
                If Not dict.exists(rw.row) Then
                    dict.Add rw.row, True
                End If
            End If
        Next rw
    Next area
    
    If dict.count = 0 Then
        MsgBox "Ch­a chän d÷ liÖu hoÆc d÷ liÖu kh«ng hîp lÖ."
        Exit Sub
    End If
    
    Const colMaHH = 4
    Const colTenHH = 3
    Const colSL = 6
    Const colGia = 7
    
    Dim Quota_Vimatt As Long: Quota_Vimatt = 0
    Dim Quota_Alias As Long: Quota_Alias = 0
    Dim SL_SeeFly As Long: SL_SeeFly = 0
    Dim KM_Vimatt_Free As Double: KM_Vimatt_Free = 0
    Dim KM_Alias_Free As Double: KM_Alias_Free = 0
    Dim KM_Vimatt_Charged As Double: KM_Vimatt_Charged = 0
    Dim KM_Alias_Charged As Double: KM_Alias_Charged = 0
    
    Dim tMaHH As String, tTenHH As String, prefix As String
    Dim vGia As Double, vSL As Double
    Dim r As Variant
    Dim isMatch As Boolean
    
    ListBox1.Clear
    ListBox1.ColumnCount = 1
    ListBox1.ColumnWidths = "100 pt"
    ListBox1.AddItem String(50, "=")
    ListBox1.AddItem "  KiÓm tra trªn vïng chän (Gép tæng)"
    ListBox1.AddItem String(50, "=")
    ListBox1.AddItem "Sè dßng ®· chän: " & dict.count
    ListBox1.AddItem ""
    
    For Each r In dict.Keys
        tMaHH = CStr(ws.Cells(r, colMaHH).Value)
        tTenHH = CStr(ws.Cells(r, colTenHH).Value)
        vGia = val(CStr(ws.Cells(r, colGia).Value))
        vSL = val(CStr(ws.Cells(r, colSL).Value))
        
        If tMaHH = "920206045065" Then
            If vGia <= 1000 Then KM_Vimatt_Free = KM_Vimatt_Free + vSL Else KM_Vimatt_Charged = KM_Vimatt_Charged + vSL
        End If
        If tMaHH = "92020604506512" Then
            If vGia <= 1000 Then KM_Alias_Free = KM_Alias_Free + vSL Else KM_Alias_Charged = KM_Alias_Charged + vSL
        End If
        
        If vGia > 1000 Then
            prefix = Left(tMaHH, 2)
            isMatch = False
            If prefix = "91" Then
                If InStr(1, tTenHH, "ST", vbTextCompare) > 0 Or InStr(1, tTenHH, "CT", vbTextCompare) > 0 Or _
                   InStr(1, tTenHH, "TP", vbTextCompare) > 0 Or InStr(1, tTenHH, "TM", vbTextCompare) > 0 Or _
                   InStr(1, tTenHH, "TMD", vbTextCompare) > 0 Or InStr(1, tTenHH, "PI", vbTextCompare) > 0 Or _
                   InStr(1, tTenHH, "CI", vbTextCompare) > 0 Then
                    Quota_Vimatt = Quota_Vimatt + vSL
                    isMatch = True
                ElseIf InStr(1, tTenHH, "SD", vbTextCompare) > 0 Or InStr(1, tTenHH, "TE", vbTextCompare) > 0 Or InStr(1, tTenHH, "TD", vbTextCompare) > 0 Then
                    Quota_Alias = Quota_Alias + vSL
                    isMatch = True
                End If
            ElseIf prefix >= "60" And prefix <= "67" Then
                If InStr(1, tTenHH, "rex", vbTextCompare) = 0 Then
                    isMatch = True
                    If InStr(1, tTenHH, "See", vbTextCompare) > 0 Or InStr(1, tTenHH, "FLY", vbTextCompare) > 0 Then
                        SL_SeeFly = SL_SeeFly + vSL
                    Else
                        Quota_Vimatt = Quota_Vimatt + vSL
                    End If
                End If
            ElseIf prefix = "13" Or prefix = "68" Or prefix = "69" Or prefix = "77" Or prefix = "79" Then
                Quota_Vimatt = Quota_Vimatt + vSL
                isMatch = True
            ElseIf prefix = "80" Then
                If Left(tMaHH, 4) = "8030" Then
                    Quota_Vimatt = Quota_Vimatt + vSL
                    isMatch = True
                End If
            ElseIf prefix = "78" Then
                If Left(tMaHH, 4) = "7800" Then
                    Quota_Vimatt = Quota_Vimatt + vSL
                    isMatch = True
                End If
            ElseIf prefix = "81" Then
                If Left(tMaHH, 4) = "8175" Or Left(tMaHH, 4) = "8176" Or Left(tMaHH, 4) = "8138" Or Left(tMaHH, 4) = "8171" Then
                    Quota_Vimatt = Quota_Vimatt + vSL
                    isMatch = True
                End If
            End If
            
            If isMatch Then
                ListBox1.AddItem "     + §· mua: " & tMaHH & " - " & tTenHH & " | SL: " & vSL
            End If
        End If
    Next r
    
    Quota_Vimatt = Quota_Vimatt + Int(SL_SeeFly / 2)
    
    Dim hasError As Boolean: hasError = False
    
    ListBox1.AddItem "=> Tæng quota VIMATT: " & Quota_Vimatt & " (KM ®îc nhËn: " & KM_Vimatt_Free & ")"
    If Quota_Vimatt > KM_Vimatt_Free And KM_Vimatt_Charged > 0 Then
        ListBox1.AddItem String(30, "#") & "   !!! Lçi: Cßn thiÕu " & (Quota_Vimatt - KM_Vimatt_Free) & " KM nh­ng l¹i bÞ tÝnh tiÒn " & KM_Vimatt_Charged & " c¸i." & String(30, "#")
        hasError = True
    End If
    If Quota_Vimatt < KM_Vimatt_Free Then
        ListBox1.AddItem String(30, "#") & "   !!! C¶nh b¸o: TÆng thõa " & (KM_Vimatt_Free - Quota_Vimatt) & " c¸i so víi quota." & String(30, "#")
        hasError = True
    End If
    
    ListBox1.AddItem ""
    ListBox1.AddItem "=> Tæng quota ALIAS: " & Quota_Alias & " (KM ®îc nhËn: " & KM_Alias_Free & ")"
    If Quota_Alias > KM_Alias_Free And KM_Alias_Charged > 0 Then
        ListBox1.AddItem String(30, "#") & "   !!! Lçi: Cßn thiÕu " & (Quota_Alias - KM_Alias_Free) & " KM nh­ng l¹i bÞ tÝnh tiÒn " & KM_Alias_Charged & " c¸i." & String(30, "#")
        hasError = True
    End If
    If Quota_Alias < KM_Alias_Free Then
        ListBox1.AddItem String(30, "#") & "   !!! C¶nh b¸o: TÆng thõa " & (KM_Alias_Free - Quota_Alias) & " c¸i so víi quota." & String(30, "#")
        hasError = True
    End If
    
    If Not hasError Then
        ListBox1.AddItem ""
        ListBox1.AddItem "   => Khíp chÝnh x¸c! Kh«ng cã lçi tÝnh tiÒn."
    End If
    
    ListBox1.AddItem String(50, "=")
End Sub




