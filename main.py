from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side

wb = Workbook()
ws = wb.active
def styling(ws, cell_range, border_style="thin"):
	side = Side(style=border_style, color="000000")
	rows = list(ws[cell_range])
ws.merge_cells('A1:G1')
merged_cells = ws['A1']
Title = ['Kết quả khảo sát thời gian sử dụng thiết bị số mỗi ngày của học sinh khối 8']
merged_cells.value = (Title)
Note =  ['Ghi chú: Không tính giờ học ở trường']
ws.append(Note)
Data = [["TT", "Lớp", "Không sử dụng", "Dưới 1 giờ", "1-2 giờ", "3-2 giờ", "Từ 5 giờ trở lên"], 
        ["1", "8A1", "8", "12", "15", "7", "1"],
        ["2", "8A2", "7", "10", "17", "6"],
        ["3", "8A3", "6", "13", "15", "8", "2"],
        ["4", "8A4", "8", "11", "10", "9", "3"],
        ["5", "8A5", "8", "10", "12", "11"],
        ["6", "8A6", "7", "12", "14", "8"],
        ["7", "8A7", "5", "20", "15", "9"],
        ["8", "8A8", "9", "16", "17", "7"],
        ["9", "8A9", "6", "12", "15", "4", "2"],
        ["10", "8A10", "4", "15", "16", "3", "4"]]
for row in Data:
	ws.append(row)
styling(ws, "A1:G11", border_style="medium")
wb.save('KẾT QUẢ KHẢO SÁT THỜI GIAN SỬ DỤNG THIẾT BỊ SỐ MỖI NGÀY CỦA HỌC SINH KHỐI 8.xlsx')