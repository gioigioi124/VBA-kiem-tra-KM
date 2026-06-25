Option Explicit

Private Sub cmd_thoat_Click()
frm_chi_tiet_hd.Hide
End Sub

Sub hienThiCach1()
    Dim i As Long, lr As Long, a As Long
    Dim data As Variant, data_kq() As Variant
    Dim valNgay As Variant, valSoHD As Variant, valMaKH As Variant
    
    'lay gia tri so sanh
    With Sheet1
        valNgay = .Range("A" & Selection.row).Value
        valSoHD = .Range("B" & Selection.row).Value
        valMaKH = .Range("J" & Selection.row).Value
    End With

   'gan du lieu
    lr = Sheet2.Cells(Sheet2.Rows.count, "A").End(xlUp).row
    data = Sheet2.Range("A1:J" & lr).Value
    ' Duyet qua mang
    ReDim data_kq(1 To 50, 1 To 8)
    a = 1
            data_kq(a, 1) = "Ngµy"
            data_kq(a, 2) = "Sè H§"
            data_kq(a, 3) = "Néi dung"
            data_kq(a, 6) = "SL"
            data_kq(a, 7) = "§¬n gi¸"
            data_kq(a, 8) = "Thµnh tiÒn"
    For i = 1 To lr
        If data(i, 1) = valNgay And data(i, 2) = valSoHD And data(i, 10) = valMaKH Then
            a = a + 1
            data_kq(a, 1) = Format(data(i, 1), "dd/mm/yyyy")
            data_kq(a, 2) = data(i, 2)
            data_kq(a, 3) = data(i, 3)
            data_kq(a, 4) = data(i, 4)
            data_kq(a, 5) = data(i, 5)
            data_kq(a, 6) = Format(data(i, 6), "#,##")
            data_kq(a, 7) = Format(data(i, 7), "#,##")
            data_kq(a, 8) = Format(data(i, 8), "#,##")
        End If
    Next i

'dua data vào listbox
    If a > 0 Then
        lst_hoa_don.Clear
        lst_hoa_don.List = data_kq
    Else
        lst_hoa_don.Clear
    End If
End Sub

Public Sub hienThiCach2(ByVal pNgay As String, ByVal pHD As String, ByVal pMaKH As String)
    Dim i As Long, lr As Long, a As Long
    Dim data As Variant, data_kq() As Variant
    
    ' Quet du lieu tu Sheet2
    lr = Sheet2.Cells(Sheet2.Rows.count, "A").End(xlUp).row
    data = Sheet2.Range("A1:J" & lr).Value
    
    ' Khoi tao mang ket qua
    ReDim data_kq(1 To 50, 1 To 8)
    a = 1
    data_kq(a, 1) = "Ngµy"
    data_kq(a, 2) = "Sè H§"
    data_kq(a, 3) = "Néi dung"
    data_kq(a, 6) = "SL"
    data_kq(a, 7) = "§¬n gi¸"
    data_kq(a, 8) = "Thµnh tiÒn"
            
    ' Duyet qua mang de tim cac dong trung voi dieu kien truyen vao
    For i = 2 To lr
        ' Toi uu toc do: Dung Nested If vi VBA khong ho tro short-circuit (ngat quang khi dung And).
        ' Kiem tra So HD va Ma KH truoc vi CStr rat nhanh so voi Format.
        If data(i, 2) = pHD Then
            If data(i, 10) = pMaKH Then
                ' Kiem tra Ngay cuoi cung, de chi Format() cho nhung dong da khop HD va KH
                If data(i, 1) = pNgay Then
                    a = a + 1
                    data_kq(a, 1) = pNgay ' Dung luon pNgay thay vi Format lai
                    data_kq(a, 2) = data(i, 2)
                    data_kq(a, 3) = data(i, 3)
                    data_kq(a, 4) = data(i, 4)
                    data_kq(a, 5) = data(i, 5)
                    data_kq(a, 6) = Format(data(i, 6), "#,##")
                    data_kq(a, 7) = Format(data(i, 7), "#,##")
                    data_kq(a, 8) = Format(data(i, 8), "#,##")
                End If
            End If
        End If
    Next i

    ' Dua data vao listbox
    If a > 1 Then
        lst_hoa_don.Clear
        lst_hoa_don.List = data_kq
        frm_chi_tiet_hd.Show
    Else
        lst_hoa_don.Clear
        MsgBox "No data", vbInformation
        Exit Sub
    End If
End Sub

