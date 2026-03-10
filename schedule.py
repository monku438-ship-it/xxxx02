import openpyxl
from openpyxl.styles import Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from datetime import datetime

# schedule entries
entries = [
    ("09:00", "09:30", "報到", "無"),
    ("09:30", "09:40", "開場致詞", "王教授"),
    ("09:40", "10:05", "邁向6G 的AI-RAN及O-RAN 趨勢介紹", "劉教授"),
    ("10:05", "10:30", "下世代B5G/6G專網應用與未來趨勢", "陳教授"),
    ("10:30", "10:50", "Break", "無"),
    ("10:50", "11:20", "從O-RAN到AI-RAN 智慧通訊的節能應用", "教學團隊"),
    ("11:20", "12:00", "O-RAN環境和各模組化功能介紹", "教學團隊"),
    ("12:00", "13:30", "Lunch", "無"),
    ("13:30", "14:00", "O-RAN 的市場應用案例", "教學團隊"),
    ("14:00", "14:30", "O-RAN OSC環境建置教學", "教學團隊"),
    ("14:30", "14:50", "Break", "無"),
    ("14:50", "15:50", "O-RAN OSC第三方應用程式 xApps建置教學", "教學團隊"),
    ("15:50", "16:30", "現場討論時間", "教學團隊"),
]

# helper to parse HH:MM to minutes since midnight

def to_minutes(t):
    return int(t.split(":")[0]) * 60 + int(t.split(":")[1])

# build timeline boundaries
boundaries = sorted(set(v for entry in entries for v in (entry[0], entry[1])))
# convert to minutes for sorting and back to strings
boundaries = sorted(boundaries, key=to_minutes)

# create intervals as (start, end)
intervals = [(boundaries[i], boundaries[i + 1]) for i in range(len(boundaries) - 1)]

# detect overlaps
conflicts = []
for i, e1 in enumerate(entries):
    s1 = to_minutes(e1[0])
    e1_end = to_minutes(e1[1])
    for j, e2 in enumerate(entries):
        if j <= i:
            continue
        s2 = to_minutes(e2[0])
        e2_end = to_minutes(e2[1])
        if s1 < e2_end and s2 < e1_end:  # overlap
            conflicts.append((i, j))
            print(f"衝突：{e1[0]}~{e1[1]} ({e1[2]}) 與 {e2[0]}~{e2[1]} ({e2[2]}) 時間有重疊")

# create workbook
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Schedule"

# styles
center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
thin = Side(border_style="thin", color="000000")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

# header row (optional)
ws.append(["時間", "內容", "講者"])
for cell in ws[1]:
    cell.alignment = center_align
    cell.border = border

# map each entry to the interval rows it covers
entry_rows = {}
for idx, entry in enumerate(entries):
    s = to_minutes(entry[0])
    e = to_minutes(entry[1])
    covered = []
    for ridx, (istart, iend) in enumerate(intervals, start=2):  # +1 for header row
        if s <= to_minutes(istart) and e >= to_minutes(iend):
            covered.append(ridx)
    if covered:
        entry_rows[idx] = covered

# populate rows for each interval
for ridx, (istart, iend) in enumerate(intervals, start=2):
    ws.cell(row=ridx, column=1, value=f"{istart}~{iend}")
    ws.cell(row=ridx, column=1).alignment = center_align
    ws.cell(row=ridx, column=1).border = border
    # placeholder for content / speaker
    for c in (2, 3):
        ws.cell(row=ridx, column=c).border = border

# merge vertical cells for events spanning multiple intervals
for eid, rows in entry_rows.items():
    start_row = rows[0]
    end_row = rows[-1]
    content = entries[eid][2]
    speaker = entries[eid][3]
    # if speaker is '無' we will merge B and C horizontally
    if speaker == "無":
        ws.merge_cells(start_row=start_row, start_column=2, end_row=end_row, end_column=3)
        cell = ws.cell(row=start_row, column=2)
        cell.value = content
        cell.alignment = center_align
        cell.border = border
        if any(eid in pair for pair in conflicts):
            cell.fill = red_fill
    else:
        # normal: fill B with content and C with speaker; vertically merge if needed
        if start_row != end_row:
            ws.merge_cells(start_row=start_row, start_column=2, end_row=end_row, end_column=2)
            ws.merge_cells(start_row=start_row, start_column=3, end_row=end_row, end_column=3)
        ws.cell(row=start_row, column=2, value=content).alignment = center_align
        ws.cell(row=start_row, column=3, value=speaker).alignment = center_align
        if any(eid in pair for pair in conflicts):
            for c in (2, 3):
                ws.cell(row=start_row, column=c).fill = red_fill

# adjust column widths
ws.column_dimensions[get_column_letter(1)].width = 15
ws.column_dimensions[get_column_letter(2)].width = 40
ws.column_dimensions[get_column_letter(3)].width = 20

# save
wb.save("xxxx02.xlsx")
print("輸出檔案：xxxx02.xlsx")
