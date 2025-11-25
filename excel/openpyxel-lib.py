from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
wb = Workbook()

ws = wb.active 

ws.title = "Sheet1"

sheet2 = wb.create_sheet(title="Sheet2")
sheet3 = wb.create_sheet(title="Summary")


ws['A1'] = "This is sheet1"
sheet2['A1'] = "This is sheet2"
sheet3['A1'] = "This is sheet3"

name_range = DefinedName('MyRange', attr_text='Sheet1!$A$1:$A$10')

wb.defined_names.add(name_range)

import datetime
ws['A2'] = datetime.datetime.now()

wb.save("./excel/sample.xlsx")