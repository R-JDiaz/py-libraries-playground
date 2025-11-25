from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

wb = Workbook()

ws = wb.active 

ws.title = "Sheet1"

sheet2 = wb.create_sheet(title="Sheet2")
sheet3 = wb.create_sheet(title="Summary")


ws['A1'] = "This is sheet1"
sheet2['A1'] = "This is sheet2"
sheet3['A1'] = "This is sheet3"

name_range = DefinedName(
    name="MyRange",
    attr_text="OFFSET(Sheet2!$A$2, 0, 0, COUNTA(Sheet2!$A:$A)-1, 1)"
)
name_range2 = DefinedName('RangeOne', attr_text='Sheet1!$A$1:$A$10')

dv = DataValidation(type="list", formula1="=MyRange", allow_blank=True)

ws.add_data_validation(dv)
dv.add('A1:A10')

wb.defined_names.add(name_range)
wb.defined_names.add(name_range2)

import datetime
ws['A2'] = datetime.datetime.now()

wb.save("./excel/sample.xlsx")