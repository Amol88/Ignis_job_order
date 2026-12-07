import io
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side, Protection
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

st.set_page_config(page_title="CNC Job Tracker Generator", layout="wide")
st.title("CNC Job Details - 3-Part Offline Excel Generator")

# Updated 16 Columns: Job photo moved right after Receiver Name (Col F)
HEADERS = [
    "Received Date",           # 1 (A) - Part 1 (Checkbox)
    "Party Name",              # 2 (B) - Part 1 (Dropdown)
    "Job Part Type",           # 3 (C) - Part 1 (Dropdown)
    "No of Qty",               # 4 (D) - Part 1
    "Receiver Name",           # 5 (E) - Part 1 (Dropdown)
    "Job photo",               # 6 (F) - Photo (Fit to cell)
    "Job Drawing",             # 7 (G) - Part 2 (Dropdown)
    "Program Start Date",      # 8 (H) - Part 2 (Checkbox)
    "Program Finish Date",     # 9 (I) - Part 2 (Checkbox)
    "Program Hand over To",    # 10 (J) - Part 2 (Dropdown)
    "Program Hand over Date",  # 11 (K) - Part 2 (Checkbox)
    "Job Start Date",          # 12 (L) - Part 3 (Checkbox)
    "Job Finished Date",       # 13 (M) - Part 3 (Checkbox)
    "Job Delivery",            # 14 (N) - Part 3 (Checkbox)
    "Deliver By",              # 15 (O) - Part 3 (Dropdown)
    "Invoice No",              # 16 (P) - Billing
]

DROPDOWN_COLS = {
    2: ("Party Name", "A"),
    3: ("Job Part Type", "B"),
    5: ("Receiver Name", "C"),
    7: ("Job Drawing", "D"),
    10: ("Program Hand over To", "E"),
    15: ("Deliver By", "F"),
}

CHECKBOX_COLS = [1, 8, 9, 11, 12, 13, 14]

st.sidebar.header("Admin & Sheet Settings")
admin_password = st.sidebar.text_input("Admin Password (Edit Lock ke liye)", value="admin123", type="password")
max_rows = st.sidebar.number_input("Template Rows", min_value=100, max_value=5000, value=500, step=100)

st.subheader("1. Dropdown Lists Setup (Har line me ek naam likhein)")
c1, c2, c3 = st.columns(3)

with c1:
    party_list = st.text_area("Party Name", "ABC Engineering\nXYZ Industries\nShree Enterprises", height=120)
    part_type_list = st.text_area("Job Part Type", "Shaft\nFlange\nBush\nHousing\nBracket", height=120)

with c2:
    receiver_list = st.text_area("Receiver Name", "Rajesh\nSuresh\nMahesh", height=120)
    drawing_list = st.text_area("Job Drawing", "Hard Copy\nPDF / WhatsApp\nCAD File\nSample Piece", height=120)

with c3:
    handover_list = st.text_area("Program Hand over To", "Operator 1\nOperator 2\nVMC Team\nCNC Turning Team", height=120)
    deliver_list = st.text_area("Deliver By", "Self Pickup\nTempo / Transport\nCourier\nStaff Delivery", height=120)


def parse_lines(text):
    return [line.strip() for line in text.splitlines() if line.strip()]


def build_excel(master_data, row_limit, password):
    wb = Workbook()

    thin_side = Side(style="thin", color="000000")
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    title_font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    header_font = Font(name="Calibri", size=11, bold=True, color="000000")

    title_fill_main = PatternFill("solid", fgColor="1F4E78")
    title_fill_details = PatternFill("solid", fgColor="2F5597")

    # Part-wise header colors for easy identification
    p1_fill = PatternFill("solid", fgColor="D9E1F2")      # Light Blue - Part 1
    photo_fill = PatternFill("solid", fgColor="FCE4D6")   # Light Peach - Photo
    p2_fill = PatternFill("solid", fgColor="E2EFDA")      # Light Green - Part 2
    p3_fill = PatternFill("solid", fgColor="FFF2CC")      # Light Yellow - Part 3
    inv_fill = PatternFill("solid", fgColor="EDEDED")     # Light Grey - Invoice
    checkbox_fill = PatternFill("solid", fgColor="F5F9FF")

    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)

    col_widths = {
        1: 23,   # Received Date
        2: 22,   # Party Name
        3: 18,   # Job Part Type
        4: 11,   # No of Qty
        5: 18,   # Receiver Name
        6: 26,   # Job photo (wider so photo is clearly visible)
        7: 18,   # Job Drawing
        8: 23,   # Program Start Date
        9: 23,   # Program Finish Date
        10: 22,  # Program Hand over To
        11: 23,  # Program Hand over Date
        12: 23,  # Job Start Date
        13: 23,  # Job Finished Date
        14: 23,  # Job Delivery
        15: 18,  # Deliver By
        16: 16,  # Invoice No
    }

    # --- Sheet 1: Main Entry ---
    ws_main = wb.active
    ws_main.title = "Main Entry"
    ws_main.merge_cells("A1:P1")
    ws_main["A1"] = "Main Entry | Checkbox & Photo cell par DOUBLE-CLICK karein | Part complete hote hi data Job Details me lock ho jayega"
    ws_main["A1"].font = title_font
    ws_main["A1"].fill = title_fill_main
    ws_main["A1"].alignment = center_align
    ws_main.row_dimensions[1].height = 28
    ws_main.row_dimensions[2].height = 30

    # --- Sheet 2: Job Details ---
    ws_details = wb.create_sheet("Job Details")
    ws_details.merge_cells("A1:P1")
    ws_details["A1"] = "Job Details"
    ws_details["A1"].font = title_font
    ws_details["A1"].fill = title_fill_details
    ws_details["A1"].alignment = center_align
    ws_details.row_dimensions[1].height = 28
    ws_details.row_dimensions[2].height = 30

    # --- Sheet 3: Master_Lists ---
    ws_master = wb.create_sheet("Master_Lists")
    master_headers = [
        "Party Name",
        "Job Part Type",
        "Receiver Name",
        "Job Drawing",
        "Program Hand over To",
        "Deliver By",
    ]
    for idx, h in enumerate(master_headers, start=1):
        cell = ws_master.cell(row=1, column=idx, value=h)
        cell.font = header_font
        cell.fill = p1_fill
        cell.alignment = center_align
        cell.border = border_all
        ws_master.column_dimensions[get_column_letter(idx)].width = 24

        for r_idx, item in enumerate(master_data.get(h, []), start=2):
            m_cell = ws_master.cell(row=r_idx, column=idx, value=item)
            m_cell.border = border_all
            m_cell.protection = Protection(locked=False)

    # Headers & Column Widths
    for col_idx, header in enumerate(HEADERS, start=1):
        col_letter = get_column_letter(col_idx)
        ws_main.column_dimensions[col_letter].width = col_widths[col_idx]
        ws_details.column_dimensions[col_letter].width = col_widths[col_idx]

        if 1 <= col_idx <= 5:
            h_fill = p1_fill
        elif col_idx == 6:
            h_fill = photo_fill
        elif 7 <= col_idx <= 11:
            h_fill = p2_fill
        elif 12 <= col_idx <= 15:
            h_fill = p3_fill
        else:
            h_fill = inv_fill

        for ws in (ws_main, ws_details):
            hc = ws.cell(row=2, column=col_idx, value=header)
            hc.font = header_font
            hc.fill = h_fill
            hc.alignment = center_align
            hc.border = border_all
            hc.protection = Protection(locked=True)

    # Populate Data Rows
    end_row = row_limit + 2
    for r in range(3, end_row + 1):
        ws_main.row_dimensions[r].height = 24
        ws_details.row_dimensions[r].height = 24
        for c in range(1, 17):
            mc = ws_main.cell(row=r, column=c)
            dc = ws_details.cell(row=r, column=c)

            mc.border = border_all
            dc.border = border_all
            mc.protection = Protection(locked=False)
            dc.protection = Protection(locked=True)

            if c in CHECKBOX_COLS:
                mc.value = "☐"
                mc.font = Font(name="Segoe UI Symbol", size=12)
                mc.alignment = center_align
                mc.fill = checkbox_fill
                dc.number_format = "dd-mm-yyyy hh:mm AM/PM"
                dc.alignment = center_align
            elif c == 4:
                mc.alignment = center_align
                dc.alignment = center_align
                mc.number_format = "0"
                dc.number_format = "0"
            elif c == 6:
                mc.alignment = center_align
                dc.alignment = center_align
            else:
                mc.alignment = left_align
                dc.alignment = left_align

    # Dropdown Validations
    for col_idx, (_, master_col_letter) in DROPDOWN_COLS.items():
        dv = DataValidation(
            type="list",
            formula1=f"=Master_Lists!${master_col_letter}$2:${master_col_letter}$200",
            allow_blank=True,
        )
        ws_main.add_data_validation(dv)
        col_let = get_column_letter(col_idx)
        dv.add(f"{col_let}3:{col_let}{end_row}")

    ws_main.freeze_panes = "A3"
    ws_details.freeze_panes = "A3"

    ws_main.protection.sheet = True
    ws_main.protection.password = password
    ws_details.protection.sheet = True
    ws_details.protection.password = password

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def generate_vba_code(password):
    safe_pwd = password.replace('"', '""')
    return f'''Option Explicit

Private Const ADMIN_PASS As String = "{safe_pwd}"

Private Function IsCheckboxCol(colNum As Long) As Boolean
    Select Case colNum
        Case 1, 8, 9, 11, 12, 13, 14
            IsCheckboxCol = True
        Case Else
            IsCheckboxCol = False
    End Select
End Function

Private Function IsChecked(cellVal As Variant) As Boolean
    IsChecked = (Left(CStr(cellVal), 1) = ChrW(9745))
End Function

Private Function ExtractTimestamp(cellVal As Variant) As Variant
    Dim txt As String
    txt = Trim(Mid(CStr(cellVal), 2))
    If IsDate(txt) Then
        ExtractTimestamp = CDate(txt)
    Else
        ExtractTimestamp = txt
    End If
End Function

' Helper: Fit photo strictly inside target cell
Private Sub InsertFittedPhoto(ws As Worksheet, targetCell As Range, imgPath As String)
    Dim shp As Shape
    Dim scaleW As Double, scaleH As Double, scaleFinal As Double

    If ws.Rows(targetCell.Row).RowHeight < 80 Then ws.Rows(targetCell.Row).RowHeight = 80

    ' Remove existing photo in same cell
    For Each shp In ws.Shapes
        If Not Intersect(shp.TopLeftCell, targetCell) Is Nothing Then
            shp.Delete
        End If
    Next shp

    Set shp = ws.Shapes.AddPicture( _
        Filename:=imgPath, _
        LinkToFile:=msoFalse, _
        SaveWithDocument:=msoTrue, _
        Left:=targetCell.Left + 2, _
        Top:=targetCell.Top + 2, _
        Width:=-1, _
        Height:=-1)

    shp.LockAspectRatio = msoTrue
    scaleW = (targetCell.Width - 6) / shp.Width
    scaleH = (targetCell.Height - 6) / shp.Height
    scaleFinal = IIf(scaleW < scaleH, scaleW, scaleH)

    shp.Width = shp.Width * scaleFinal
    shp.Left = targetCell.Left + (targetCell.Width - shp.Width) / 2
    shp.Top = targetCell.Top + (targetCell.Height - shp.Height) / 2
    shp.Placement = xlMoveAndSize
End Sub

' Check 3 Parts & Transfer to Job Details only when a Part is 100% Complete
Private Sub CheckAndSyncParts(rowNum As Long)
    Dim wsDetails As Worksheet
    Dim c As Long
    Dim p1Done As Boolean, p2Done As Boolean, p3Done As Boolean

    Set wsDetails = ThisWorkbook.Sheets("Job Details")

    ' --- PART 1: Cols 1 (A) to 5 (E) ---
    p1Done = IsChecked(Me.Cells(rowNum, 1).Value) _
         And Trim(CStr(Me.Cells(rowNum, 2).Value)) <> "" _
         And Trim(CStr(Me.Cells(rowNum, 3).Value)) <> "" _
         And Trim(CStr(Me.Cells(rowNum, 4).Value)) <> "" _
         And Trim(CStr(Me.Cells(rowNum, 5).Value)) <> ""

    If p1Done And Trim(CStr(wsDetails.Cells(rowNum, 1).Value)) = "" Then
        With wsDetails.Cells(rowNum, 1)
            .Value = ExtractTimestamp(Me.Cells(rowNum, 1).Value)
            .NumberFormat = "dd-mm-yyyy hh:mm AM/PM"
        End With
        For c = 2 To 5
            wsDetails.Cells(rowNum, c).Value = Me.Cells(rowNum, c).Value
        Next c
        ' Lock Part 1 in Main Entry
        Me.Range(Me.Cells(rowNum, 1), Me.Cells(rowNum, 5)).Locked = True
    End If

    ' --- PART 2: Cols 7 (G) to 11 (K) ---
    p2Done = Trim(CStr(Me.Cells(rowNum, 7).Value)) <> "" _
         And IsChecked(Me.Cells(rowNum, 8).Value) _
         And IsChecked(Me.Cells(rowNum, 9).Value) _
         And Trim(CStr(Me.Cells(rowNum, 10).Value)) <> "" _
         And IsChecked(Me.Cells(rowNum, 11).Value)

    If p2Done And Trim(CStr(wsDetails.Cells(rowNum, 7).Value)) = "" Then
        wsDetails.Cells(rowNum, 7).Value = Me.Cells(rowNum, 7).Value
        wsDetails.Cells(rowNum, 10).Value = Me.Cells(rowNum, 10).Value
        For Each c In Array(8, 9, 11)
            With wsDetails.Cells(rowNum, c)
                .Value = ExtractTimestamp(Me.Cells(rowNum, c).Value)
                .NumberFormat = "dd-mm-yyyy hh:mm AM/PM"
            End With
        Next c
        ' Lock Part 2 in Main Entry
        Me.Range(Me.Cells(rowNum, 7), Me.Cells(rowNum, 11)).Locked = True
    End If

    ' --- PART 3: Cols 12 (L) to 15 (O) ---
    p3Done = IsChecked(Me.Cells(rowNum, 12).Value) _
         And IsChecked(Me.Cells(rowNum, 13).Value) _
         And IsChecked(Me.Cells(rowNum, 14).Value) _
         And Trim(CStr(Me.Cells(rowNum, 15).Value)) <> ""

    If p3Done And Trim(CStr(wsDetails.Cells(rowNum, 12).Value)) = "" Then
        For Each c In Array(12, 13, 14)
            With wsDetails.Cells(rowNum, c)
                .Value = ExtractTimestamp(Me.Cells(rowNum, c).Value)
                .NumberFormat = "dd-mm-yyyy hh:mm AM/PM"
            End With
        Next c
        wsDetails.Cells(rowNum, 15).Value = Me.Cells(rowNum, 15).Value
        ' Lock Part 3 in Main Entry
        Me.Range(Me.Cells(rowNum, 12), Me.Cells(rowNum, 15)).Locked = True
    End If

    ' --- Invoice No: Col 16 (P) ---
    If Trim(CStr(Me.Cells(rowNum, 16).Value)) <> "" And Trim(CStr(wsDetails.Cells(rowNum, 16).Value)) = "" Then
        wsDetails.Cells(rowNum, 16).Value = Me.Cells(rowNum, 16).Value
        Me.Cells(rowNum, 16).Locked = True
    End If
End Sub

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    Dim wsDetails As Worksheet
    Dim wasProtected As Boolean
    Dim fd As FileDialog
    Dim imgPath As String

    If Target.Row < 3 Or Target.Cells.Count > 1 Then Exit Sub

    Set wsDetails = ThisWorkbook.Sheets("Job Details")
    wasProtected = Me.ProtectContents

    ' --- 1. CHECKBOX DOUBLE-CLICK ---
    If IsCheckboxCol(Target.Column) Then
        Cancel = True

        If Target.Locked And wasProtected Then
            MsgBox "Ye part lock ho chuka hai. Change karne ke liye Admin password se Unprotect karein.", vbExclamation, "Admin Lock"
            Exit Sub
        End If

        On Error GoTo Cleanup
        Application.EnableEvents = False
        If wasProtected Then Me.Unprotect ADMIN_PASS
        wsDetails.Unprotect ADMIN_PASS

        ' Stamp Checkbox + Exact Date & Time
        Target.Value = ChrW(9745) & " " & Format(Now, "dd-mm-yyyy hh:mm AM/PM")
        Target.Font.Name = "Segoe UI Symbol"
        Target.Font.Size = 10
        Target.Font.Color = RGB(0, 128, 0)
        Target.Font.Bold = True

        CheckAndSyncParts Target.Row

        wsDetails.Protect ADMIN_PASS
        If wasProtected Then Me.Protect ADMIN_PASS
        Application.EnableEvents = True
        Exit Sub
    End If

    ' --- 2. JOB PHOTO DOUBLE-CLICK (COL F = 6) ---
    If Target.Column = 6 Then
        Cancel = True

        If Target.Locked And wasProtected Then
            MsgBox "Photo lock ho chuka hai. Change karne ke liye Admin password se Unprotect karein.", vbExclamation, "Admin Lock"
            Exit Sub
        End If

        Set fd = Application.FileDialog(msoFileDialogFilePicker)
        fd.Title = "Select Job Photo"
        fd.Filters.Clear
        fd.Filters.Add "Images", "*.jpg; *.jpeg; *.png; *.bmp"

        If fd.Show = -1 Then
            imgPath = fd.SelectedItems(1)
            On Error GoTo Cleanup
            Application.EnableEvents = False
            If wasProtected Then Me.Unprotect ADMIN_PASS
            wsDetails.Unprotect ADMIN_PASS

            ' Fit photo in BOTH Main Entry and Job Details
            InsertFittedPhoto Me, Target, imgPath
            InsertFittedPhoto wsDetails, wsDetails.Cells(Target.Row, 6), imgPath

            Target.Locked = True

            wsDetails.Protect ADMIN_PASS
            If wasProtected Then Me.Protect ADMIN_PASS
            Application.EnableEvents = True
        End If
        Exit Sub
    End If

    Exit Sub

Cleanup:
    wsDetails.Protect ADMIN_PASS
    If wasProtected Then Me.Protect ADMIN_PASS
    Application.EnableEvents = True
    MsgBox "Error: " & Err.Description, vbCritical
End Sub

Private Sub Worksheet_Change(ByVal Target As Range)
    Dim wsDetails As Worksheet
    Dim wasProtected As Boolean
    Dim cell As Range

    If Target.Row < 3 Or Target.Cells.Count > 50 Then Exit Sub

    Set wsDetails = ThisWorkbook.Sheets("Job Details")
    wasProtected = Me.ProtectContents

    On Error GoTo Cleanup
    Application.EnableEvents = False
    If wasProtected Then Me.Unprotect ADMIN_PASS
    wsDetails.Unprotect ADMIN_PASS

    For Each cell In Target
        If cell.Row >= 3 And cell.Column >= 1 And cell.Column <= 16 Then
            If Not IsCheckboxCol(cell.Column) And cell.Column <> 6 Then
                CheckAndSyncParts cell.Row
            End If
        End If
    Next cell

Cleanup:
    wsDetails.Protect ADMIN_PASS
    If wasProtected Then Me.Protect ADMIN_PASS
    Application.EnableEvents = True
End Sub
'''


master_data = {
    "Party Name": parse_lines(party_list),
    "Job Part Type": parse_lines(part_type_list),
    "Receiver Name": parse_lines(receiver_list),
    "Job Drawing": parse_lines(drawing_list),
    "Program Hand over To": parse_lines(handover_list),
    "Deliver By": parse_lines(deliver_list),
}

st.markdown("---")
st.subheader("2. Excel File Download Karein")

excel_bytes = build_excel(master_data, max_rows, admin_password)
st.download_button(
    label="Download CNC_Job_Tracker_v2.xlsx",
    data=excel_bytes,
    file_name="CNC_Job_Tracker_v2.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)

st.markdown("---")
st.subheader("3. Offline Automation ke liye One-Time VBA Code")
st.warning(
    "Important: File open karke 'Main Entry' tab par Right-Click -> 'View Code' me ye code paste karein, "
    "aur file ko 'Excel Macro-Enabled Workbook (.xlsm)' me Save karein. Dobara open karte waqt 'Enable Content' zaroor click karein."
)
st.code(generate_vba_code(admin_password), language="vbnet")
