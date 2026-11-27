' ====================================================================
' سكريبت Excel VBA لنظام حجز القاعات والمختبرات - كلية علوم الحاسوب
' طريقة الاستخدام:
' 1. افتح ملف College_Bookings_Database.xlsx
' 2. اضغط Alt + F11 ثم Insert -> Module
' 3. الصق هذا الكود وأغلق المحرر، ثم شغّل الماكرو ImportBookingsCSV أو ValidateBookings
' ====================================================================

Option Explicit

Sub ImportBookingsCSV()
    Dim fd As FileDialog
    Dim filePath As String
    Dim ws As Worksheet
    Dim lineText As String
    Dim arr() As String
    Dim rowNum As Long
    Dim i As Integer
    Dim fNum As Integer

    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    fd.Title = "اختر ملف الحجوزات المصدر من المنصة (CSV)"
    fd.Filters.Clear
    fd.Filters.Add "CSV Files", "*.csv"

    If fd.Show <> -1 Then Exit Sub
    filePath = fd.SelectedItems(1)

    Set ws = ThisWorkbook.Sheets("سجل_الحجوزات")
    rowNum = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1

    fNum = FreeFile
    Open filePath For Input As #fNum
    If Not EOF(fNum) Then Line Input #fNum, lineText

    Do While Not EOF(fNum)
        Line Input #fNum, lineText
        If Trim(lineText) <> "" Then
            arr = Split(lineText, ",")
            For i = LBound(arr) To UBound(arr)
                ws.Cells(rowNum, i + 1).Value = Replace(arr(i), Chr(34), "")
            Next i
            rowNum = rowNum + 1
        End If
    Loop
    Close #fNum

    Call ValidateBookings
    MsgBox "تم استيراد وتحديث سجل الحجوزات بنجاح!", vbInformation, "نظام حجز القاعات"
End Sub

Sub ValidateBookings()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim maxCap As Long, students As Long
    Dim statusText As String

    Set ws = ThisWorkbook.Sheets("سجل_الحجوزات")
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    For r = 2 To lastRow
        maxCap = Val(ws.Cells(r, 5).Value)
        students = Val(ws.Cells(r, 6).Value)
        statusText = CStr(ws.Cells(r, 16).Value)

        If maxCap > 0 And students > maxCap Then
            ws.Cells(r, 16).Value = "مرفوض (تجاوز السعة)"
            ws.Rows(r).Interior.Color = RGB(254, 226, 226)
        ElseIf InStr(statusText, "محجوزة") > 0 Or InStr(statusText, "موافق") > 0 Then
            ws.Rows(r).Interior.Color = RGB(220, 252, 231)
        ElseIf InStr(statusText, "انتظار") > 0 Then
            ws.Rows(r).Interior.Color = RGB(254, 249, 195)
        ElseIf InStr(statusText, "مرفوض") > 0 Then
            ws.Rows(r).Interior.Color = RGB(254, 226, 226)
        End If
    Next r
End Sub