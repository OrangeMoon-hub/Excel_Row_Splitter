import csv
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase, main
from unittest.mock import patch
from zipfile import ZipFile
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill
from openpyxl.worksheet.table import Table
from openpyxl.chart import BarChart, Reference

import row_batches as tool
from make_examples import example


class BatchTests(TestCase):
    def setUp(self):
        tmp=TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir=Path(tmp.name)
        self.file=self.dir/'原样.xlsx'

    def source(self,rows,setup=None):
        book=Workbook()
        sheet=book.active
        sheet.title='门店'
        for row in rows:
            sheet.append(row)
        if setup:
            setup(sheet)
        book.save(self.file)
        book.close()

    def plan(self,h=1,s=2):
        return tool.inspect_source(self.file,'门店',h,s)

    def load(self,path):
        wb=load_workbook(path)
        self.addCleanup(wb.close)
        return wb.active

    def test_exact_and_duplicate_names(self):
        self.source([['ID']]+[[v] for v in ['001','002','002','004']])
        raw=self.file.read_bytes()
        plan=self.plan()
        one=tool.split(plan,2)
        two=tool.split(plan,2)
        self.assertEqual(two.name,'原样_按行拆分_2')
        for d in (one,two):
            self.assertEqual(sorted(f.name for f in d.iterdir()),['原样_01_1-2.xlsx','原样_02_3-4.xlsx'])
            self.assertEqual([r[0] for f in sorted(d.iterdir()) for r in list(self.load(f).values)[1:]],
                             ['001','002','002','004'])
        self.assertEqual(raw,self.file.read_bytes())

    def test_filename_matches_preview_and_skips_gaps(self):
        self.file=self.dir/'门店订单.12月.xlsx'
        self.source([['标题'],['编号'],['示例'],[1],[],[2],[3],[4],[5],[],[6],[7]])
        plan=self.plan(2,4)
        for ext in ('.xlsx','.csv','.txt'):
            names=[f'门店订单.12月_{span}{ext}' for span in ('01_1-3','02_4-6','03_7-7')]
            self.assertEqual([name for name,_ in plan.batches(3,ext)],names)
            output=tool.split(plan,3,output_format=ext)
            self.assertEqual(sorted(f.name for f in output.iterdir()),names)

    def test_file_numbers_sort_as_text(self):
        self.source([['编号']]+[[i] for i in range(100)])
        p=self.plan()
        for n,first,last in [(10,'原样_01_1-10.xlsx','原样_10_91-100.xlsx'),
                             (1,'原样_001_1-1.xlsx','原样_100_100-100.xlsx')]:
            names=[name for name,_ in p.batches(n)]
            self.assertEqual(names,sorted(names))
            self.assertEqual((names[0],names[-1]),(first,last))

    def test_10003(self):
        example(self.file,10003,False)
        p=tool.inspect_source(self.file,'明细',1,2)
        out=tool.split(p,5000)
        seen=[]
        for file,size in zip(sorted(out.iterdir()),[5000,5000,3],strict=True):
            b=load_workbook(file,read_only=True)
            data=list(b.active.values)[1:]
            b.close()
            self.assertEqual(len(data),size)
            seen.extend(r[0] for r in data)
            for n,r in enumerate(data,2):
                self.assertIsInstance(r[2],datetime)
                self.assertEqual(r[5],f'=D{n}*E{n}')
                self.assertIs(type(r[6]),bool)
        self.assertEqual(seen,[f'{i:06d}' for i in range(1,10004)])

    def test_gaps_zeros_hidden_and_types(self):
        def setup(s):
            s.row_dimensions[5].hidden=True
            s['A6'].fill=PatternFill('solid',fgColor='00FF00')
            s['A6'].comment=Comment('只属于本行','QA')
            s['A6'].hyperlink='https://example.org/'
            s['B6']='=1+1'
            s['B6'].data_type='s'
        self.source([['A','B'],[],[0],['  '],[False],['0004']],setup)
        plan=self.plan()
        self.assertEqual(plan.records,(3,5,6))
        out=tool.split(plan,2)
        s1,s2=[self.load(p) for p in sorted(out.iterdir())]
        self.assertEqual(s1['A2'].data_type,'n')
        self.assertEqual(s1['A3'].data_type,'b')
        self.assertTrue(s1.row_dimensions[3].hidden)
        self.assertEqual(s2['A2'].comment.text,'只属于本行')
        self.assertEqual(s2['A2'].hyperlink.ref,'A2')
        self.assertEqual(s2['A2'].fill.fgColor.rgb[-6:],'00FF00')
        self.assertEqual((s2['B2'].data_type,s2['B2'].value),('s','=1+1'))

    def test_offset_with_prefix(self):
        example(self.file,12,True)
        p=tool.inspect_source(self.file,'明细',3,5)
        out=tool.split(p,5)
        for i,f in enumerate(sorted(out.iterdir())):
            s=self.load(f)
            self.assertEqual(s.freeze_panes,'B5')
            self.assertEqual(len(s.sheet_view.selection),3)
            self.assertTrue(s.column_dimensions['G'].hidden)
            self.assertIn('A1:G1',s.merged_cells)
            self.assertEqual((s['B4'].value,s['C4'].value),('示例',999))
            self.assertEqual(s['A5'].value,f'{i*5+1:06d}')
            self.assertEqual(s['F5'].value,'=D5*E5')
            self.assertEqual(s.max_row,[9,9,6][i])
            self.assertEqual(s['C5'].number_format,'yyyy-mm-dd')

    def test_one_or_large(self):
        self.source([['A'],[7],[9]])
        for limit,names in [(1,['原样_01_1-1.xlsx','原样_02_2-2.xlsx']),(20,['原样_01_1-2.xlsx'])]:
            self.assertEqual(sorted(p.name for p in tool.split(self.plan(),limit).iterdir()),names)

    def test_invalid_empty_and_protected(self):
        self.source([['A'],[1]])
        for h,s in [(0,1),(1,1),(1,3),(4,5)]:
            with self.assertRaises(tool.InputError):
                self.plan(h,s)
        for n in [0,-1,1.5,True]:
            with self.assertRaises(tool.InputError):
                tool.split(self.plan(),n)
        self.source([['a']])
        with self.assertRaises(tool.InputError):
            self.plan()
        self.source([['a'],[1]],lambda s:setattr(s.protection,'sheet',True))
        with self.assertRaises(tool.InputError):
            tool.split(self.plan(),1)
        self.assertEqual(list(self.dir.iterdir()),[self.file])

    def test_cross_part_formula_no_partial_results(self):
        self.source([['A','B'],[1,'=A2*3'],[2,'=A2+A3']])
        original=self.file.read_bytes()
        with self.assertRaisesRegex(tool.InputError,'B3'):
            tool.split(self.plan(),1)
        self.assertEqual(list(self.dir.iterdir()),[self.file])
        self.assertEqual(self.file.read_bytes(),original)

    def test_cancel_and_error(self):
        self.source([['id'],[1],[2],[3]])
        started=[]
        with self.assertRaisesRegex(tool.InputError,'取消'):
            tool.split(self.plan(),1,lambda *args:started.append(args[0]),lambda:bool(started))
        self.assertEqual(started,[1])
        with patch.object(tool,'verify',side_effect=OSError('disk')):
            with self.assertRaises(OSError):
                tool.split(self.plan(),1)
        self.assertEqual(list(self.dir.iterdir()),[self.file])

    def test_changed_after_preview(self):
        self.source([['id'],[1]])
        p=self.plan()
        self.source([['id'],[2]])
        with self.assertRaisesRegex(tool.InputError,'更新'):
            tool.split(p,1)
        self.assertEqual(list(self.dir.iterdir()),[self.file])

    def test_other_sheet_selection_and_dependency(self):
        self.source([['a'],[12]],lambda s:s.parent.create_sheet('参数').append(['倍率']))
        self.assertEqual(tool.filesheets(self.file),['门店','参数'])
        out=tool.split(self.plan(),1)
        self.assertEqual(self.load(next(out.iterdir())).parent.sheetnames,['门店'])
        self.source([['a'],['=参数!A1']],lambda s:s.parent.create_sheet('参数').append([2]))
        with self.assertRaisesRegex(tool.InputError,'参数'):
            tool.split(self.plan(),1)

    def test_table_and_chart(self):
        def add(s):
            s.add_table(Table(displayName='Orders',ref='A1:B4'))
            chart=BarChart()
            chart.add_data(Reference(s,min_col=2,min_row=2,max_row=4))
            s.add_chart(chart,'D2')
        self.source([['ID','Amount'],['a',10],['b',20],['c',30]],add)
        out=tool.split(self.plan(),2)
        last=self.load(out/'原样_02_3-3.xlsx')
        self.assertEqual(last.tables['Orders'].ref,'A1:B2')
        self.assertIn('B2:B2',last._charts[0].series[0].val.numRef.f.replace('$',''))

    def test_bad_dimension(self):
        self.source([['编号'],[1],[2],[3]])
        other=self.dir/'改.xlsx'
        with ZipFile(self.file) as old, ZipFile(other,'w') as new:
            for name in old.namelist():
                raw=old.read(name)
                if name.endswith('sheet1.xml'):
                    raw=raw.replace(b'A1:A4',b'A1:A1')
                new.writestr(name,raw)
        self.file=other
        self.assertEqual(self.plan().records,(2,3,4))
        self.assertEqual(self.load(tool.split(self.plan(),2)/'改_02_3-3.xlsx')['A2'].value,3)

    def test_media_stops_before_backend_can_drop_it(self):
        self.source([['id'], [1]])
        with ZipFile(self.file, 'a') as z:
            z.writestr('xl/media/image1.png', b'test')
        with self.assertRaisesRegex(tool.InputError, '图片'):
            self.plan()

    def test_vertical_merge_stops_without_outputs(self):
        self.source([['A','B'],[1,2],[3,4]],lambda s:s.merge_cells('B2:B3'))
        with self.assertRaisesRegex(tool.InputError,'B2:B3'):
            tool.split(self.plan(),1)
        self.assertEqual(list(self.dir.iterdir()),[self.file])

    def test_csv_multiline_and_empty(self):
        f=self.dir/'门店.csv'
        rows=[['标题'],['ID','备注'],[],['0001','换行\n逗号,'],[],['0002','甲']]
        with f.open('w',newline='',encoding='utf-8-sig') as out:
            csv.writer(out).writerows(rows)
        d=tool.split(tool.inspect_source(f,'CSV',2,4),1)
        self.assertEqual(tool.csv_rows(d/'门店_01_1-1.csv'),tuple(map(tuple,rows[:4])))
        self.assertEqual(tool.csv_rows(d/'门店_02_2-2.csv')[-1],('0002','甲'))

    def test_excel_to_csv(self):
        self.source([['标题'],[],['编号','金额','备注','日期'],['示例'],
                     ['0001',0,'中文, "甲"\n乙',datetime(2026,3,2)],[],['0002',False],['0003',3.5]])
        plan=self.plan(3,5)
        out=tool.split(plan,2,output_format='.csv')
        self.assertEqual(sorted(f.name for f in out.iterdir()),['原样_01_1-2.csv','原样_02_3-3.csv'])
        a,b=[tool.csv_rows(f) for f in sorted(out.iterdir())]
        self.assertEqual(a[:4],b[:4])
        self.assertEqual(a[2],('编号','金额','备注','日期'))
        self.assertEqual(a[4:],(('0001','0','中文, "甲"\n乙','2026-03-02'),('0002','FALSE','','')))
        self.assertEqual(b[4:],(('0003','3.5','',''),))
        self.assertTrue(next(out.iterdir()).read_bytes().startswith(b'\xef\xbb\xbf'))
        self.assertEqual(next(plan.batches(2))[0],'原样_01_1-2.xlsx')

    def test_csv_to_excel_keeps_text(self):
        src=self.dir/'订单.csv'
        rows=[['编号','备注'],['00123','=1+2'],['12345678901234567890','#N/A']]
        with src.open('w',encoding='gb18030',newline='') as f:
            csv.writer(f).writerows(rows)
        plan=tool.inspect_source(src,'CSV',1,2)
        out=tool.split(plan,1,output_format='.xlsx')
        for i,f in enumerate(sorted(out.iterdir()),1):
            sheet=self.load(f)
            self.assertEqual(list(sheet.values),[tuple(rows[0]),tuple(rows[i])])
            self.assertEqual(sheet['B2'].data_type,'s')

    def test_csv_missing_cached_result(self):
        self.source([['金额'],[1],['=A2*2']])
        for ext in ('.csv','.txt'):
            with self.subTest(ext=ext), self.assertRaisesRegex(tool.InputError,'A3'):
                tool.split(self.plan(),1,output_format=ext)
        self.assertEqual(list(self.dir.iterdir()),[self.file])

    def test_csv_formula_values(self):
        example(self.file,12,True)
        p=tool.inspect_source(self.file,'明细',3,5)
        out=tool.split(p,5,output_format='.csv')
        rows=[r for f in sorted(out.iterdir()) for r in tool.csv_rows(f)[4:]]
        self.assertEqual([r[0] for r in rows],[f'{i:06d}' for i in range(1,13)])
        self.assertEqual([float(r[5]) for r in rows],[i%10*2.5 for i in range(1,13)])

    def test_excel_unicode_text_batches(self):
        example(self.file,12,True)
        raw=self.file.read_bytes()
        plan=tool.inspect_source(self.file,'明细',3,5)
        out=tool.split(plan,5,output_format='.txt')
        parts=sorted(out.iterdir())
        self.assertEqual([p.name for p in parts],['原样_01_1-5.txt','原样_02_6-10.txt','原样_03_11-12.txt'])
        seen=[]
        for part,n in zip(parts,[5,5,2],strict=True):
            data=part.read_bytes()
            self.assertEqual(data[:2],b'\xff\xfe')
            self.assertIn('单号\t门店\t出货日期\t数量\t单价\t金额\t已签收\r\n',data[2:].decode('utf-16-le'))
            with part.open(encoding='utf-16',newline='') as f:
                rows=list(csv.reader(f,dialect='excel-tab'))
            self.assertEqual(len(rows),n+4)
            self.assertEqual(rows[3][1:3],['示例','999'])
            seen.extend(rows[4:])
        self.assertEqual([r[0] for r in seen],[f'{i:06d}' for i in range(1,13)])
        self.assertEqual([float(r[5]) for r in seen],[i%10*2.5 for i in range(1,13)])
        self.assertEqual(seen[0][-1],'FALSE')
        self.assertEqual(self.file.read_bytes(),raw)

    def test_csv_unicode_text_escaping(self):
        src=self.dir/'订单.csv'
        rows=[['编号','备注','数值'],['001','甲\t乙, "引号"\r\n下行😀',''],[],['002','杭州','0']]
        with src.open('w',encoding='utf-8-sig',newline='') as f:
            csv.writer(f).writerows(rows)
        plan=tool.inspect_source(src,'CSV',1,2)
        out=tool.split(plan,1,output_format='.txt')
        for i,expected in enumerate([rows[1],rows[3]],1):
            part=out/f'订单_{i:02d}_{i}-{i}.txt'
            with part.open(encoding='utf-16',newline='') as f:
                self.assertEqual(list(csv.reader(f,dialect='excel-tab')),[rows[0],expected])
        with self.assertRaises(tool.InputError):
            tool.filesheets(part)
        self.assertEqual(next(plan.batches(1))[0],'订单_01_1-1.csv')

    def test_unicode_text_incomplete_second_part_blocks_delivery(self):
        self.source([['编号'],['0001'],['0002']])
        original=self.file.read_bytes()
        writer=csv.writer
        def broken(stream,*args,**kwargs):
            real=writer(stream,*args,**kwargs)
            if '_02_' not in str(stream.name):
                return real
            class ShortWriter:
                def writerows(self,rows):
                    real.writerows(list(rows)[:-1])
            return ShortWriter()
        with patch.object(csv,'writer',side_effect=broken):
            with self.assertRaisesRegex(tool.ProcessingError,'02_2-2.txt'):
                tool.split(self.plan(),1,output_format='.txt')
        self.assertEqual(list(self.dir.iterdir()),[self.file])
        self.assertEqual(self.file.read_bytes(),original)

    def test_source_change_during_split_blocks_delivery(self):
        self.source([['编号'],[1],[2]])
        def change(i,total,name):
            if i==2:
                self.source([['编号'],[3]])
        with self.assertRaisesRegex(tool.InputError,'拆分期间'):
            tool.split(self.plan(),1,progress=change,output_format='.txt')
        self.assertEqual(list(self.dir.iterdir()),[self.file])
        self.assertEqual(self.load(self.file)['A2'].value,3)

if __name__=='__main__':
    main()
