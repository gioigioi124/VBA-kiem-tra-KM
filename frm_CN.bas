Option Explicit

Dim bIgnoreActivate As Boolean

Private Sub cmd_thoat_Click()
Frm_CN.Hide
End Sub

Private Sub lst_cn_Change()
    If lst_cn.ListIndex = -1 Then
    Else
        lb_noi_dung = lst_cn.List(lst_cn.ListIndex, 3)
    End If
End Sub

Private Sub lst_cn_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim pNgay As String, pHD As String, pMaKH As String
    
    If lst_cn.ListIndex < 4 Then Exit Sub
    pNgay = CStr(lst_cn.List(lst_cn.ListIndex, 1))
    pHD = CStr(lst_cn.List(lst_cn.ListIndex, 2))
    pMaKH = CStr(lst_cn.List(0, 1))
    
    ' B?t c? này d? báo cho s? ki?n Activate bi?t r?ng form v?a quay l?i t? form chi ti?t
    ' Không c?n load l?i d? li?u làm gì cho m?t công
    bIgnoreActivate = True
    
    With frm_chi_tiet_hd
        Load frm_chi_tiet_hd
        .hienThiCach2 pNgay, pHD, pMaKH
        '.Show
    End With
End Sub

Private Sub lst_cn_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Select Case KeyCode
        Case 121:
            cmd_thoat_Click
        Case Else
    End Select
End Sub

Private Sub txt_tu_ngay_AfterUpdate()
txt_tu_ngay = Format(txt_tu_ngay, "dd/mm/yyyy")
End Sub
Private Sub txt_den_ngay_AfterUpdate()
txt_den_ngay = Format(txt_den_ngay, "dd/mm/yyyy")
End Sub
Private Sub txt_tu_ngay_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsDate(txt_tu_ngay) = False Then
        MsgBox "Dinh dang ngay thang dd/mm/yyyy", vbCritical, "Sai dinh dang"
        Cancel = True
    End If
End Sub
Private Sub txt_den_ngay_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsDate(txt_den_ngay) = False Then
        MsgBox "Dinh dang ngay thang dd/mm/yyyy", vbCritical, "Sai dinh dang"
        Cancel = True
    End If
End Sub
Private Sub txt_tu_ngay_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Select Case KeyCode
        Case 13:
            If Not IsDate(txt_tu_ngay) Then
                MsgBox "Dinh dang ngay thang bi sai", vbCritical
            Else
                cmd_cong_no_Click
            End If
        Case 121:
            cmd_thoat_Click
        Case Else
    End Select
End Sub
Private Sub txt_den_ngay_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
Select Case KeyCode
        Case 13:
            cmd_cong_no_Click
        Case 121:
            cmd_thoat_Click
    Case Else
    End Select
End Sub
Private Sub UserForm_Activate()
    ' N?u c? này dang b?t t?c là v?a t?t form chi ti?t, không du?c load l?i
    If bIgnoreActivate Then
        bIgnoreActivate = False
        Exit Sub
    End If
    
    txt_tu_ngay = Format(Sheet1.Range("B2").Value, "dd/mm/yyyy")
    txt_den_ngay = Format(Sheet1.Range("B3").Value, "dd/mm/yyyy")
    cmd_cong_no_Click
End Sub

Private Sub cmd_cong_no_Click()
    Dim data_congno As Variant
    Dim sh_congno As Worksheet
    Dim lr As Long, i As Long, j As Long, a As Long
    Dim ma_kh As String, ten_kh As String
    Dim du_dau As Double, tong_no As Double, tong_co As Double, tong_tich_luy As Double
    Dim tu_ngay As Date, den_ngay As Date
    Dim kq() As Variant
    Dim row_count As Long

    ' --- data ---
    Set sh_congno = Workbooks("Tong hop ban hang - Date").Sheets("Cong no")
    tu_ngay = DateValue(txt_tu_ngay)
    den_ngay = DateValue(txt_den_ngay)

    lr = sh_congno.Range("G" & sh_congno.Rows.count).End(xlUp).row
    data_congno = sh_congno.Range("A2:G" & lr).Value

    ' --- ma KH ---
    If Sheet1.Range("C3") = "+" Then
        ma_kh = Sheet1.Range("J" & Selection.row).Value
        ten_kh = Sheet1.Range("K" & Selection.row).Value
    Else
        ma_kh = Sheet1.Range("C3").Value
        ten_kh = Sheet1.Range("C2").Value
    End If

    ' --- Dem so dong chính xác ---
    row_count = 0
    For i = 1 To UBound(data_congno, 1)
        If data_congno(i, 7) = ma_kh And data_congno(i, 2) >= tu_ngay And data_congno(i, 2) <= den_ngay Then
            row_count = row_count + 1
        End If
    Next i

    ' khai bao mang, +4 dong tieu de, 3 dong ket qua)
    ReDim kq(0 To row_count + 7, 1 To 7)

    ' --- Duyet mang ---
    du_dau = WorksheetFunction.XLookup(ma_kh, sh_congno.Columns("K:K"), sh_congno.Columns("M:M"), 0)
    tong_no = 0
    tong_co = 0
    a = 4 'du lieu duoc ghi sau dong nay

    For i = 1 To UBound(data_congno, 1)
        If data_congno(i, 7) = ma_kh Then
            Dim ngay_i As Date
            ngay_i = data_congno(i, 2)

            If ngay_i < tu_ngay Then
                du_dau = du_dau + data_congno(i, 5) - data_congno(i, 6) 'tinh du dau ky
            ElseIf ngay_i >= tu_ngay And ngay_i <= den_ngay Then
                a = a + 1
                tong_no = tong_no + data_congno(i, 5)
                tong_co = tong_co + data_congno(i, 6)
                tong_tich_luy = du_dau + tong_no - tong_co

                kq(a, 1) = data_congno(i, 1)
                kq(a, 2) = Format(ngay_i, "dd/mm/yyyy")
                kq(a, 3) = data_congno(i, 3)
                kq(a, 4) = data_congno(i, 4)
                kq(a, 5) = Format(data_congno(i, 5), "#,##")
                kq(a, 6) = Format(data_congno(i, 6), "#,##")
                kq(a, 7) = IIf(tong_tich_luy = 0, "###HÕt nî###", Format(tong_tich_luy, "#,##"))
            End If
        End If
    Next i

    ' --- Tieu de ---
    kq(0, 2) = ma_kh
    kq(0, 4) = ten_kh
    kq(1, 4) = Format(tu_ngay, "dd/mm/yyyy") & " - " & Format(den_ngay, "dd/mm/yyyy")
    kq(2, 2) = "Ngµy": kq(2, 3) = "Sè phiÕu"
    kq(2, 4) = "DiÔn gi¶i": kq(2, 5) = "PS t¨ng": kq(2, 6) = "PS gi¶m": kq(2, 7) = "Lòy kÕ"
    kq(3, 4) = "§Çu kú"

    If du_dau >= 0 Then
        kq(3, 5) = Format(du_dau, "#,##")
    Else
        kq(3, 6) = Format(du_dau, "#,##")
    End If

    kq(a + 2, 4) = "Ph¸t sinh trong kú"
    kq(a + 2, 5) = Format(tong_no, "#,##")
    kq(a + 2, 6) = Format(tong_co, "#,##")
    kq(a + 3, 4) = "Cuèi kú"

    If tong_tich_luy >= 0 Then
        kq(a + 3, 5) = Format(tong_tich_luy, "#,##")
    Else
        kq(a + 3, 6) = Format(tong_tich_luy, "#,##")
    End If

    ' --- Hien thi vao listbox ---
    lst_cn.Clear
    lst_cn.List = kq
End Sub

