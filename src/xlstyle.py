"""Shared styling helpers for the toolkit workbooks."""
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule,ColorScaleRule,FormulaRule
from openpyxl.chart import BarChart,Reference
INK,TEAL,SAND,LINE='1F2A2E','1F5C5C','F3EEE4','D5CFC2'
F=lambda **k:Font(name='Arial',size=k.pop('size',10),**k)
fill=lambda c:PatternFill('solid',fgColor=c)
bd=Border(*[Side(style='thin',color=LINE)]*4)
wb=Workbook()
def sheet(name,title,sub,widths,tab=TEAL,land=True):
    ws=wb.create_sheet(name); ws.sheet_view.showGridLines=False; ws.sheet_properties.tabColor=tab
    for i,w in enumerate(widths,1): ws.column_dimensions[L(i)].width=w
    ws['A1']=title; ws['A1'].font=F(size=16,bold=True,color=TEAL); ws.row_dimensions[1].height=26
    ws['A2']=sub; ws['A2'].font=F(italic=True,color='5B6568')
    ws.page_setup.orientation='landscape' if land else 'portrait'; ws.page_setup.paperSize=9
    ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0; ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.oddFooter.left.text='Fictional resort. All figures are dummy data.'; ws.oddFooter.right.text='&P / &N'
    return ws
def head(ws,r,vals,c=1,h=32):
    for i,v in enumerate(vals):
        x=ws.cell(r,c+i,v); x.font=F(bold=True,color='FFFFFF'); x.fill=fill(TEAL); x.border=bd
        x.alignment=Alignment(wrap_text=True,vertical='center',horizontal='center')
    ws.row_dimensions[r].height=h
def put(ws,r,c,v,inp=False,fmt=None,al=None,bold=False,link=False):
    x=ws.cell(r,c,v); x.border=bd
    x.font=F(bold=bold,color='0000FF' if inp else ('008000' if link else INK))
    if inp: x.fill=fill('FFFBE6')
    if fmt: x.number_format=fmt
    x.alignment=Alignment(wrap_text=True,vertical='center',horizontal=al)
    return x
def sec(ws,r,t):
    ws.cell(r,1,t).font=F(size=12,bold=True,color=TEAL); ws.row_dimensions[r].height=22
def dv(ws,rng,f,msg=None):
    d=DataValidation(type='list',formula1=f,allow_blank=True); d.error='Please choose from the list.'; d.showErrorMessage=True
    ws.add_data_validation(d); d.add(rng)
def dvn(ws,rng,a,b,t='whole'):
    d=DataValidation(type=t,operator='between',formula1=str(a),formula2=str(b),allow_blank=True); d.error=f'Enter a number from {a} to {b}.'; d.showErrorMessage=True
    ws.add_data_validation(d); d.add(rng)
wb.remove(wb.active)
