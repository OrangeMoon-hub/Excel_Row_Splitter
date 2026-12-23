from pathlib import Path
from io import BytesIO
from zipfile import ZipFile
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.comments import Comment
from datetime import datetime, timedelta

def example(path, count, offset):
    wb = Workbook()
    s=wb.active
    s.title='明细'
    if offset:
        s.merge_cells('A1:G1')
        s['A1']='门店出货明细    /    12 月'
        s['A1'].font=Font(name='微软雅黑',bold=True,size=16,color='164B54')
        s.row_dimensions[1].height=35
        s['A2']='合成样本'
        s['B2']='表头 3，明细从 5 开始'
    h=3 if offset else 1
    start=5 if offset else 2
    for j,label in enumerate(('单号','门店','出货日期','数量','单价','金额','已签收'),1):
        cell=s.cell(h,j,label)
        cell.fill=PatternFill('solid',fgColor='14594E')
        cell.font=Font(name='微软雅黑',bold=True,color='FFFFFF')
        cell.alignment=Alignment(horizontal='center')
        s.column_dimensions[cell.column_letter].width=(17,17,19,13,14,16,14)[j-1]
    s.row_dimensions[h].height=26
    s.freeze_panes=f'B{start}'
    if offset:
        s['A4']='样例，不计数'
        s['B4']='示例'
        s['C4']=999
        s['B4'].comment=Comment('这一行每份都要保留','验收')
        s.column_dimensions['G'].hidden=True
    for i in range(1,count+1):
        r=start+i-1+int(offset and i>4)
        if offset and i==5:s.row_dimensions[r-1].height=9
        vals=(f'{i:06d}',('广州','成都','厦门')[(i-1)%3],datetime(2026,12,1)+timedelta(days=i%25),
              i%10, 2.5, f'=D{r}*E{r}',i%2==0)
        for j,v in enumerate(vals,1):
            c=s.cell(r,j,v)
            if j==3:c.number_format='yyyy-mm-dd'
            if j in (5,6):c.number_format='#,##0.00'
        if offset and i==6:s.cell(r,2).comment=Comment('第 6 条附注','验收')
    buffer=BytesIO()
    wb.save(buffer)
    wb.close()
    # openpyxl does not calculate formulas. Seed the known quantity × price results
    # for these synthetic fixtures so CSV can be tried without installing Excel.
    with ZipFile(buffer) as source, ZipFile(path,'w') as target:
        for info in source.infolist():
            raw=source.read(info)
            if info.filename=='xl/worksheets/sheet1.xml':
                import re
                amounts=iter(str(i%10*2.5).encode() for i in range(1,count+1))
                raw,n=re.subn(rb'</f><v(?: */>|></v>)',lambda m:b'</f><v>'+next(amounts)+b'</v>',raw)
                assert n==count
            target.writestr(info,raw)

def relay_example(path):
    """Third part deliberately needs recalculation. Opening and saving in Excel repairs it."""
    buf=BytesIO()
    example(buf,10003,False)
    with ZipFile(buf) as source, ZipFile(path,'w') as target:
        for info in source.infolist():
            raw=source.read(info)
            if info.filename=='xl/worksheets/sheet1.xml':
                marker=b'<f>D10002*E10002</f><v>2.5</v>'
                assert raw.count(marker)==1
                raw=raw.replace(marker,b'<f>D10002*E10002</f><v/>')
            target.writestr(info,raw)


if __name__=='__main__':
    d=Path(sys.argv[1])
    example(d/'01-默认设置-10003条.xlsx',10003,False)
    example(d/'02-表头3起始5-共12条.xlsx',12,True)
    relay_example(d/'03-拆分接力-第三份中断.xlsx')
