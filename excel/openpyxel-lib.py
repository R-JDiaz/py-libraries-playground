from openpyxl import Workbook
wb = Workbook()

ws = wb.active 

ws.title = "Sheet1"

sheet2 = wb.create_sheet(title="Sheet2")
sheet3 = wb.create_sheet(title="Summary")


ws['A1'] = "This is sheet1"
sheet2['A1'] = "This is sheet2"
sheet3['A1'] = "This is sheet3"

ws.append([1, 2, 3])

import datetime
ws['A2'] = datetime.datetime.now()

wb.save("./excel/sample.xlsx")