import io
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side, Protection
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

st.set_page_config(page_title="CNC Job Tracker Generator", layout="wide")
st.title("CNC Job Details - Offline Excel Template Generator")

# Exact 16 columns from your layout
HEADERS = [
    "Received Date",
    "Party Name",
    "Job Part Type",
    "No of Qty",
    "Receiver Name",
    "Job Drawing",
    "Program Start Date",
    "Program Finish Date",
    "Program Hand over To",
    "Program Hand over Date",
    "Job Start Date",
    "Job Finished Date",
    "Job Delivery",
    "Deliver By",
    "Invoice No",
    "Job photo",
]

# 1-based column indices
DROPDOWN_COLS = {
    2: ("Party Name", "A"),
    3: ("Job Part Type", "B"),
    5: ("Receiver Name", "C"),
    6: ("Job Drawing", "D"),
    9: ("Program Hand over To", "E"),
    14: ("Deliver By", "F"),
}

CHECKBOX_COLS = [1, 7, 8, 10, 11, 12, 13]

# --- Sidebar Settings ---
st.sidebar.header("Admin & Sheet Settings")
admin_password = st.sidebar.text_input("Admin Password (Edit Lock ke liye)", value="admin123", type="password")
max_rows = st.sidebar.number_input("Template Rows (Offline entry ke liye)", min_value=100, max_value=5000, value=500, step=100)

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

    # Styles
    thin_side = Side(style="thin", color="000000")
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    title_font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    title_fill_main = PatternFill("solid", fgColor="1F4E78")
    title_fill_details = PatternFill("solid", fgColor="2F5597")

    header_font = Font(name="Calibri", size=11, bold=True, color="000000")
    header_fill = PatternFill("solid", fgColor="D9E1F2")
    checkbox_fill = PatternFill("solid", fgColor="F2F8FF")

    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)

    col_widths = {
        1: 20,  # Received Date
        2: 22,  # Party Name
        3: 18,  # Job Part Type
        4: 12,  # No of Qty
        5: 18,  # Receiver Name
        6: 18,  # Job Drawing
        7: 20,  # Program Start Date
        8: 20,  # Program Finish Date
        9: 22,  # Program Hand over To
        10: 22, # Program Hand over Date
        11: 20, # Job Start Date
        12: 20, # Job Finished Date
        13: 20, # Job Delivery
        14: 18, # Deliver By
        15: 16, # Invoice No
        16: 22, # Job photo
    }

    # --- Sheet 1: Main Entry ---
    ws_main = wb.active
    ws_main.title = "Main Entry"
    ws_main.merge_cells("A1:P1")
    ws_main["A1"] = "Main Entry (Date Checkbox pe Double-Click karein | Photo cell pe Double-Click karke Photo insert karein)"
    ws_main["A1"].font = title_font
    ws_main["A1"].fill = title_fill_main
    ws_main["A1"].alignment = center_align
    ws_main.row_dimensions[1].height = 28
    ws_main.row_dimensions[2].height = 28

    # --- Sheet 2: Job Details ---
    ws_details = wb.create_sheet("Job Details")
    ws_details.merge_cells("A1:P1")
    ws_details["A1"] = "Job Details"
    ws_details["A1"].font = title_font
    ws_details["A1"].fill = title_fill_details
    ws_details["A1"].alignment = center_align
    ws_details.row_dimensions[1].height = 28
    ws_details.row_dimensions[2].height = 28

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
        cell.fill = header_fill
        cell.alignment = center_align
        cell.border = border_all
        ws_master.column_dimensions[get_column_letter(idx)].width = 24

        items = master_data.get(h, [])
        for r_idx, item in enumerate(items, start=2):
            m_cell = ws_master.cell(row=r_idx, column=idx, value=item)
            m_cell.border = border_all
            m_cell.protection = Protection(locked=False)

    # Headers & Column Widths for Main Entry and Job Details
    for col_idx, header in enumerate(HEADERS, start=1):
        col_letter = get_column_letter(col_idx)
        ws_main.column_dimensions[col_letter].width = col_widths[col_idx]
        ws_details.column_dimensions[col_letter].width = col_widths[col_idx]

        c_main = ws_main.cell(row=2, column=col_idx, value=header)
        c_main.font = header_font
        c_main.fill = header_fill
        c_main.alignment = center_align
        c_main.border = border_all
        c_main.protection = Protection(locked=True)

        c_det = ws_details.cell(row=2, column=col_idx, value=header)
        c_det.font = header_font
        c_det.fill = header_fill
        c_det.alignment = center_align
        c_det.border = border_all
        c_det.protection = Protection(locked=True)

    # Populate Data Rows
    end_row = row_limit + 2
    for r in range(3, end_row + 1):
        ws_main.row_dimensions[r].height = 22
        ws_details.row_dimensions[r].height = 22
        for c in range(1, 17):
            mc = ws_main.cell(row=r, column=c)
            dc = ws_details.cell(row=r, column=c)

            mc.border = border_all
            dc.border = border_all

            # Main Entry cells initially unlocked so user/operator can fill once
            mc.protection = Protection(locked=False)
            # Job Details cells locked so nobody can directly edit
            dc.protection = Protection(locked=True)

            if c in CHECKBOX_COLS:
                mc.value = "☐"
                mc.font = Font(name="Segoe UI Symbol", size=13)
                mc.alignment = center_align
                mc.fill = checkbox_fill
                dc.number_format = "dd-mm-yyyy hh:mm AM/PM"
                dc.alignment = center_align
            elif c == 4:  # No of Qty
                mc.alignment = center_align
                dc.alignment = center_align
                mc.number_format = "0"
                dc.number_format = "0"
            elif c == 16:  # Job photo
                mc.alignment = center_align
                dc.alignment = center_align
            else:
                mc.alignment = left_align
                dc.alignment = left_align

    # Add Data Validations (Dropdowns) on Main Entry
    for col_idx, (_, master_col_letter) in DROPDOWN_COLS.items():
        dv = DataValidation(
            type="list",
            formula1=f"=Master_Lists!${master_col_letter}$2:${master_col_letter}$200",
            allow_blank=True,
        )
        ws_main.add_data_validation(dv)
        col_let = get_column_letter(col_idx)
        dv.add(f"{col_let}3:{col_let}{end_row}")

    # Freeze top 2 rows
    ws_main.freeze_panes = "A3"
    ws_details.freeze_panes = "A3"

    # Protect sheets with Admin Password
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

' Check if column is one of the 7 Date Checkbox columns
Private Function IsCheckboxCol(colNum As Long) As Boolean
    Select Case colNum
        Case 1, 7, 8, 10, 11, 12, 13
            IsCheckboxCol = True
        Case Else
            IsCheckboxCol = False
    End Select
End Function

' Double-click handler for Checkboxes (Cols A,G,H,J,K,L,M) and Job Photo (Col P)
Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    Dim wsDetails As Worksheet
    Dim wasProtected As Boolean
    Dim fd As FileDialog
    Dim imgPath As String
    Dim shp As Shape
    Dim destCell As Range
    Dim scaleW As Double, scaleH As Double, scaleFinal As Double

    If Target.Row < 3 Or Target.Cells.Count > 1 Then Exit Sub

    Set wsDetails = ThisWorkbook.Sheets("Job Details")
    wasProtected = Me.ProtectContents

    ' --- 1. CHECKBOX CLICK (AUTO DATE & TIME + LOCK) ---
    If IsCheckboxCol(Target.Column) Then
        Cancel = True

        If Target.Value = ChrW(9745) And wasProtected Then
            MsgBox "Ye detail lock ho chuki hai. Change karne ke liye Admin password se sheet unprotect karein.", vbExclamation, "Admin Lock"
            Exit Sub
        End If

        On Error GoTo Cleanup
        Application.EnableEvents = False

        If wasProtected Then Me.Unprotect ADMIN_PASS
        wsDetails.Unprotect ADMIN_PASS

        ' Tick Checkbox in Main Entry
        Target.Value = ChrW(9745) ' Checked box
        Target.Font.Name = "Segoe UI Symbol"
        Target.Font.Size = 13
        Target.Font.Color = RGB(0, 128, 0)
        Target.Font.Bold = True

        ' Update live Date & Time in Job Details
        With wsDetails.Cells(Target.Row, Target.Column)
            .Value = Now
            .NumberFormat = "dd-mm-yyyy hh:mm AM/PM"
        End With

        ' Lock this cell so operator cannot edit again
        Target.Locked = True

        wsDetails.Protect ADMIN_PASS
        If wasProtected Then Me.Protect ADMIN_PASS
        Application.EnableEvents = True
        Exit Sub
    End If

    ' --- 2. JOB PHOTO INSERT (FIT TO CELL + LOCK) ---
    If Target.Column = 16 Then
        Cancel = True

        If Trim(Target.Value) <> "" And wasProtected Then
            MsgBox "Photo already uploaded aur locked hai. Change karne ke liye Admin password se unprotect karein.", vbExclamation, "Admin Lock"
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

            ' Set row height so photo looks clear
            If wsDetails.Rows(Target.Row).RowHeight < 75 Then wsDetails.Rows(Target.Row).RowHeight = 75
            If Me.Rows(Target.Row).RowHeight < 30 Then Me.Rows(Target.Row).RowHeight = 30

            Set destCell = wsDetails.Cells(Target.Row, 16)

            ' Remove old photo in same cell if Admin is replacing it
            For Each shp In wsDetails.Shapes
                If Not Intersect(shp.TopLeftCell, destCell) Is Nothing Then
                    shp.Delete
                End If
            Next shp

            ' Insert embedded photo (offline safe)
            Set shp = wsDetails.Shapes.AddPicture( _
                Filename:=imgPath, _
                LinkToFile:=msoFalse, _
                SaveWithDocument:=msoTrue, _
                Left:=destCell.Left + 2, _
                Top:=destCell.Top + 2, _
                Width:=-1, _
                Height:=-1)

            shp.LockAspectRatio = msoTrue
            scaleW = (destCell.Width - 4) / shp.Width
            scaleH = (destCell.Height - 4) / shp.Height
            scaleFinal = IIf(scaleW < scaleH, scaleW, scaleH)

            shp.Width = shp.Width * scaleFinal
            shp.Left = destCell.Left + (destCell.Width - shp.Width) / 2
            shp.Top = destCell.Top + (destCell.Height - shp.Height) / 2
            shp.Placement = xlMoveAndSize

            Target.Value = "Photo Added " & ChrW(10004)
            Target.Font.Color = RGB(0, 128, 0)
            Target.Font.Bold = True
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

' Auto-sync Dropdowns, No of Qty, and Invoice No to Job Details + Auto-Lock
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim wsDetails As Worksheet
    Dim wasProtected As Boolean
    Dim cell As Range

    If Target.Row < 3 Then Exit Sub
    If Target.Cells.Count > 50 Then Exit Sub

    Set wsDetails = ThisWorkbook.Sheets("Job Details")
    wasProtected = Me.ProtectContents

    On Error GoTo Cleanup
    Application.EnableEvents = False

    If wasProtected Then Me.Unprotect ADMIN_PASS
    wsDetails.Unprotect ADMIN_PASS

    For Each cell In Target
        If cell.Row >= 3 And cell.Column >= 1 And cell.Column <= 15 Then
            If Not IsCheckboxCol(cell.Column) Then
                wsDetails.Cells(cell.Row, cell.Column).Value = cell.Value
                ' Lock cell once filled
                If Trim(CStr(cell.Value)) <> "" Then
                    cell.Locked = True
                End If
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
    label="Download CNC_Job_Tracker.xlsx",
    data=excel_bytes,
    file_name="CNC_Job_Tracker.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)

st.markdown("---")
st.subheader("3. Offline Automation ke liye One-Time VBA Code")
st.info(
    "Downloaded Excel file open karein -> 'Main Entry' tab par Right-Click -> 'View Code' -> "
    "Niche diya gaya code paste karein -> File ko 'Excel Macro-Enabled Workbook (.xlsm)' me Save karein."
)
st.code(generate_vba_code(admin_password), language="vbnet")
