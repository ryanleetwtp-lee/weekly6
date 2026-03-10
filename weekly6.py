import bisect
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, PatternFill

# 定義事件列表
events = [
    {"time": "09:00~09:30", "content": "報到", "speaker": "無"},
    {"time": "09:30~09:40", "content": "開場致詞", "speaker": "王教授"},
    {"time": "09:40~10:05", "content": "邁向6G 的AI-RAN及O-RAN 趨勢介紹", "speaker": "劉教授"},
    {"time": "10:05~10:30", "content": "下世代B5G/6G專網應用與未來趨勢", "speaker": "陳教授"},
    {"time": "10:30~10:50", "content": "Break", "speaker": "無"},
    {"time": "10:50~11:20", "content": "從O-RAN到AI-RAN 智慧通訊的節能應用", "speaker": "教學團隊"},
    {"time": "11:20~12:00", "content": "O-RAN環境和各模組化功能介紹", "speaker": "教學團隊"},
    {"time": "12:00~13:30", "content": "Lunch", "speaker": "無"},
    {"time": "13:30~14:00", "content": "O-RAN 的市場應用案例", "speaker": "教學團隊"},
    {"time": "14:00~14:30", "content": "O-RAN OSC環境建置教學", "speaker": "教學團隊"},
    {"time": "14:30~14:50", "content": "Break", "speaker": "無"},
    {"time": "14:50~15:50", "content": "O-RAN OSC第三方應用程式 xApps建置教學", "speaker": "教學團隊"},
    {"time": "15:50~16:30", "content": "現場討論時間", "speaker": "教學團隊"},
]

# 定義時間軸欄位
columns = ["09:00", "09:30", "10:00", "10:30", "11:00", "11:30", "12:00", "12:30", "13:00", "13:30", "14:00", "14:30", "15:00", "15:30", "16:00", "16:30"]

# 解析時間函數
def parse_time(t):
    h, m = map(int, t.split(':'))
    return h * 60 + m

columns_times = [parse_time(t) for t in columns]

# 檢查衝突
occupied = []
conflict_columns = set()

for event in events:
    start, end = event['time'].split('~')
    start_min = parse_time(start)
    end_min = parse_time(end)
    conflict = any(s < end_min and e > start_min for s, e in occupied)
    if conflict:
        print(f"衝突: {event['content']} 與其他活動時間重疊")
    occupied.append((start_min, end_min))
    start_col = bisect.bisect_left(columns_times, start_min) + 1
    end_col = bisect.bisect_right(columns_times, end_min - 1) + 1
    for col in range(start_col, end_col):
        if conflict:
            conflict_columns.add(col)

# 創建工作簿
wb = Workbook()
sheet = wb.active
sheet.title = "時間表"

# 設置第一行（時間）
center_align = Alignment(wrap_text=True, horizontal='center', vertical='center')
thin = Side(style='thin')
border = Border(left=thin, right=thin, top=thin, bottom=thin)
red_fill = PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')

for i, t in enumerate(columns, start=1):
    sheet.cell(row=1, column=i).value = t
    sheet.cell(row=1, column=i).alignment = center_align
    sheet.cell(row=1, column=i).border = border

# 設置欄寬
for col in range(1, len(columns) + 1):
    sheet.column_dimensions[chr(64 + col)].width = 15

# 設置第二行（內容）
for event in events:
    start, end = event['time'].split('~')
    start_min = parse_time(start)
    end_min = parse_time(end)
    start_col = bisect.bisect_left(columns_times, start_min) + 1
    end_col = bisect.bisect_right(columns_times, end_min - 1) + 1
    content = event['content'] + '\n' + event['speaker']
    cell = sheet.cell(row=2, column=start_col)
    cell.value = content
    if start_col < end_col:
        sheet.merge_cells(start_row=2, start_column=start_col, end_row=2, end_column=end_col - 1)

# 設置第二行所有格子的樣式
for col in range(1, len(columns) + 1):
    cell = sheet.cell(row=2, column=col)
    cell.alignment = center_align
    cell.border = border
    if col in conflict_columns:
        cell.fill = red_fill

# 儲存檔案
wb.save('weekly6.xlsx')
