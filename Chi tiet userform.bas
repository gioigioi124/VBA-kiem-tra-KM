Option Explicit

Private Sub cmd_thoat_Click()
frm_chi_tiet_hd.Hide
End Sub

Private Sub UserForm_Activate()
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

