
import openpyxl, datetime
from openpyxl.styles import Font
wb = openpyxl.Workbook()
ws = wb.active; ws.title = 'Books'
ws.append(['Title','Author','Pages','Read on','Rating','Done','Link'])
ws.append(['Dune','Frank Herbert',412,datetime.date(2024,3,5),0.9,True,'site'])
ws.append(['A | B','Ann',100,datetime.datetime(2024,1,2,13,30),0.5,False,None])
ws.append(['Line1\nLine2',None,None,None,None,None,None])
ws.append(['Sum',None,'=C2+C3',None,None,None,None])
ws['G2'].hyperlink = 'https://example.org/dune'
ws['E2'].number_format = '0%'; ws['E3'].number_format = '0.0%'
ws2 = wb.create_sheet('Groups')
ws2.append(['', 'Q1', 'Q2'])
ws2.append(['North', 10, 20])
ws2.append(['', 11, 21])
ws2.merge_cells('A2:A3')
ws2.append(['南部', 1.1, 2.2])
ws3 = wb.create_sheet('Empty')
wb.save('test/fixtures/openpyxl.xlsx')
