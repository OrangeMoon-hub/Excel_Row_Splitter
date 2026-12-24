"""Windows desktop entry point for 按行数拆分."""
import os
import errno
from datetime import datetime
from pathlib import Path
import queue
import sys
import threading
from time import monotonic
import tkinter as tk
from tkinter import font as tkfont
from openpyxl.utils import get_column_letter
from tkinter import filedialog, ttk, messagebox
from zipfile import BadZipFile

import row_batches as engine
from source_reader import lookup_excel
from excel_combiner.errors import ExcelCombinerError

BG, CARD, INK, GRAY = '#F2F5F6', '#FFFFFF', '#162E39', '#526772'
ACCENT, MINT, RED = '#086B5B', '#E5F4EF', '#AC3524'
FONT = 'Microsoft YaHei UI'


def nice_error(exc):
    if getattr(exc,'errno',None)==errno.ENOSPC or getattr(exc,'winerror',None)==112:
        return '磁盘空间不足，请释放空间后再试。'
    if isinstance(exc,FileExistsError):
        return str(exc)
    if isinstance(exc, ExcelCombinerError):
        return str(exc)
    if isinstance(exc, PermissionError):
        return '文件被占用或目录不可写。请关闭占用文件的程序，并确认有写入权限。'
    if isinstance(exc, FileNotFoundError):
        return '找不到原文件，请重新选择。'
    if isinstance(exc, BadZipFile):
        return '无法打开工作簿。请确认文件未加密且能用 Excel 正常打开。'
    return '处理失败，请检查原文件和磁盘空间。\n' + str(exc)[:240]


class App:
    def __init__(self, root):
        self.root = root
        root.title('按行数拆分   ·   '+engine.VERSION)
        root.configure(bg=BG)
        root.resizable(False, False)
        root.option_add('*Font', (FONT, 10))
        root.option_add('*TCombobox*Listbox.font', (FONT, 10))
        self.events = queue.Queue()
        self.stop = threading.Event()
        self.path, self.plan, self.out = None, None, None
        self.revision = 0
        self.busy = False
        self.delay = None
        self.reader_stop = threading.Event()
        self.lookup_stop = threading.Event()
        self.reading = False
        self.index = self.pending = self.digest = None
        self.prefix = ()
        self.extra = {}
        self.request = ()
        self.phase = ''
        self.last_tick = 0
        self.follow = True
        self.auto = False
        self.folder = Path(sys.executable if getattr(sys,'frozen',False) else __file__).parent
        self.header, self.start, self.limit = [tk.StringVar(value=v) for v in ('1','2','5000')]
        self.sheet = tk.StringVar()
        self.output_format = tk.StringVar(value='.xlsx')
        self.relay = tk.BooleanVar(value=False)
        self.relay_row = tk.StringVar()
        self.relay_folder = None
        self.inputs = []
        panel = tk.Frame(root,bg=BG,padx=20,pady=12)
        panel.pack(fill='both',expand=True)
        label(panel,'按行数拆分',15,True).pack(anchor='w',pady=(0,7))
        card=tk.Frame(panel,bg=CARD,padx=15,pady=10,highlightthickness=1,highlightbackground='#DEE6E7')
        card.pack(fill='x')
        top=tk.Frame(card,bg=CARD)
        top.pack(fill='x')
        self.pick=button(top,'选择文件…',self.choose,False)
        self.pick.pack(side='right')
        self.filename=label(top,'请选择 Excel 或 CSV 文件',11,True)
        self.filename.pack(side='left',anchor='w')
        self.sheetbar=tk.Frame(card,bg=CARD)
        label(self.sheetbar,'只输出此表',10,color=GRAY).pack(side='left')
        self.combo=ttk.Combobox(self.sheetbar,textvariable=self.sheet,state='readonly',width=32)
        self.combo.pack(side='left',padx=12)
        self.combo.bind('<<ComboboxSelected>>',self.change_sheet)
        self.line=tk.Frame(card,height=1,bg='#E3EBED')
        self.line.pack(fill='x',pady=(10,8))
        fields=tk.Frame(card,bg=CARD)
        fields.pack(fill='x')
        for i,(name,var) in enumerate([('表头行',self.header),('明细起始行',self.start),('每份明细条数',self.limit)]):
            fields.columnconfigure(i,weight=1,uniform='col')
            wrap=tk.Frame(fields,bg=CARD)
            wrap.grid(row=0,column=i,sticky='ew',padx=(0 if i==0 else 7,0 if i==2 else 7))
            label(wrap,name,10,True).pack(anchor='w',pady=(0,5))
            border=tk.Frame(wrap,bg='white',highlightbackground='#B8C9CC',highlightcolor=ACCENT,highlightthickness=1)
            border.pack(fill='x')
            entry=tk.Entry(border,width=15,textvariable=var,relief='flat',font=('Segoe UI',12),fg=INK,
                           bg=CARD,disabledbackground=BG,highlightthickness=0,selectbackground=ACCENT)
            entry.pack(fill='x',padx=7,pady=4)
            entry.bind('<FocusIn>',lambda e,b=border: b.config(highlightbackground=ACCENT))
            entry.bind('<FocusOut>',lambda e,b=border: b.config(highlightbackground='#B8C9CC'))
            entry.bind('<Control-a>',lambda e:(e.widget.select_range(0,'end'),'break')[1])
            self.inputs.append(entry)
        self.preview=RowPreview(card)
        self.preview.pack(fill='x',pady=(9,0))
        self.summary=label(card,'跳过空白行，计入隐藏明细。每份保留明细之前的内容。',9,color=GRAY)
        self.summary.pack(anchor='w',pady=(5,0))
        relaybar=tk.Frame(card,bg=CARD)
        relaybar.pack(fill='x',pady=(8,0))
        check=tk.Checkbutton(relaybar,text='拆分接力',variable=self.relay,command=self.toggle_relay,
                             bg=CARD,fg=INK,activebackground=CARD,font=(FONT,10,'bold'))
        check.pack(side='left')
        self.relaybox=tk.Frame(relaybar,bg=CARD)
        label(self.relaybox,'从原表第',10).pack(side='left',padx=(10,5))
        self.resume_entry=ttk.Entry(self.relaybox,textvariable=self.relay_row,width=9,font=('Segoe UI',11))
        self.resume_entry.pack(side='left')
        label(self.relaybox,'行继续（含该行）',10).pack(side='left',padx=5)
        self.inputs.extend([check,self.resume_entry])
        self.relay_hint=label(card,'请确认已交付部分未增删、未重排，保持每份条数不变。',9,color='#905418')
        self.destination=tk.Frame(card,bg=CARD)
        choose_folder=button(self.destination,'选择文件夹…',self.choose_relay_folder,False)
        choose_folder.pack(side='right')
        self.inputs.append(choose_folder)
        self.destination_text=label(self.destination,'',9,color=GRAY)
        self.destination_text.pack(side='left')
        formats=tk.Frame(card,bg=CARD)
        self.formats=formats
        formats.pack(fill='x',pady=(9,0))
        label(formats,'全部保存为',10,True).pack(side='left',padx=(0,12))
        for text,suffix in [('Excel (.xlsx)','.xlsx'),('CSV (UTF-8)','.csv'),('Unicode 文本 (.txt)','.txt')]:
            option=tk.Radiobutton(formats,text=text,value=suffix,variable=self.output_format,
                                  bg=CARD,fg=INK,activebackground=CARD,command=self.refresh)
            option.pack(side='left',padx=(0,8))
            self.inputs.append(option)
        self.box=tk.Frame(panel,bg=MINT,padx=15,pady=10)
        self.box.pack(fill='x',pady=(13,12))
        self.status=label(self.box,'等待选择文件',11,True,color=ACCENT)
        self.status.pack(anchor='w')
        self.activity=ttk.Progressbar(self.box,mode='indeterminate',length=100)
        self.detail=label(self.box,'默认第 1 行为表头，从第 2 行开始，每份 5000 条。',9,color=GRAY)
        self.detail.configure(justify='left',anchor='nw',height=2)
        self.detail.pack(fill='x',pady=(3,0))
        bottom=tk.Frame(panel,bg=BG)
        bottom.pack(fill='x')
        self.action=button(bottom,'开始拆分',self.run,True)
        self.start_cmd=self.action.cget('command')
        self.action.pack(side='right')
        self.secondary=button(bottom,'打开结果文件夹',self.aux,False)
        self.secondary.pack(side='right',padx=10)
        self.secondary.pack_forget()
        self.open_button=button(bottom,'打开结果文件夹',self.open_output,False)
        self.cancel_read=button(bottom,'取消读取',self.cancel_scan,False)
        self.action.config(state='disabled')
        root.update_idletasks()
        width=card.winfo_reqwidth()
        self.summary.configure(wraplength=width-36,justify='left')
        self.destination_text.configure(wraplength=width-choose_folder.winfo_reqwidth()-52,justify='left')
        self.detail.configure(wraplength=width-35)
        self.status.configure(wraplength=width-35,justify='left')
        self.filename.configure(wraplength=width-self.pick.winfo_reqwidth()-57,justify='left')
        self.header.trace_add('write',self.on_header)
        self.start.trace_add('write',self.on_start)
        self.limit.trace_add('write',self.refresh)
        self.relay_row.trace_add('write',self.refresh)
        root.protocol('WM_DELETE_WINDOW',self.close)
        root.after(75,self.poll)
        root.update_idletasks()
        x=max(0,(root.winfo_screenwidth()-root.winfo_reqwidth())//2)
        y=max(0,(root.winfo_screenheight()-root.winfo_reqheight())//2-80)
        root.geometry(f'+{x}+{y}')
        root.bind('<Configure>',self.keep_visible)
        if len(sys.argv)==2:
            root.after(150,lambda:self.select(Path(sys.argv[1])))

    def toggle_relay(self):
        if self.relay.get():
            self.relaybox.pack(side='left')
            self.relay_hint.pack(anchor='w',before=self.formats,pady=(4,0))
            self.destination.pack(fill='x',before=self.formats,pady=(4,0))
            self.show_relay_folder()
            self.resume_entry.focus_set()
            self.resume_entry.selection_range(0,'end')
        else:
            self.relay_folder=None
            self.destination.pack_forget()
            self.relaybox.pack_forget()
            self.relay_hint.pack_forget()
        self.refresh()

    def show_relay_folder(self):
        if self.relay_folder is None:
            text='接力到原结果文件夹，开始时可选择'
        else:
            path=str(self.relay_folder)
            text='接力到 '+(path if len(path)<=46 else path[:3]+'…'+path[-42:])
        self.destination_text.config(text=text)

    def choose_relay_folder(self):
        folder=filedialog.askdirectory(parent=self.root,title='选择原结果文件夹（不会覆盖同名文件）',
                                       initialdir=str(self.folder),mustexist=True)
        if not folder:
            return False
        self.relay_folder=Path(folder)
        self.show_relay_folder()
        return True

    def change_sheet(self,*_):
        self.invalidate()
        self.relay.set(False)
        self.relay_row.set('')
        self.toggle_relay()

    def on_header(self,*_):
        if self.follow and valid(self.header.get()):
            self.auto=True
            self.start.set(str(int(self.header.get())+1))
            self.auto=False
        self.refresh()

    def on_start(self,*_):
        if not self.auto:
            self.follow=valid(self.header.get()) and self.start.get()==str(int(self.header.get())+1)
            self.refresh()

    def choose(self):
        directory=self.folder/'样本' if not self.path and (self.folder/'样本').is_dir() else self.folder
        value=filedialog.askopenfilename(parent=self.root,initialdir=str(directory),title='选择要拆分的文件',
                                         filetypes=[('Excel 和 CSV','*.xlsx *.csv'),('Excel','*.xlsx'),('CSV','*.csv')])
        if value:
            self.select(Path(value))

    def select(self,path):
        if self.busy:
            return
        self.path=path
        self.sheetbar.pack_forget()
        self.sheet.set('')
        self.invalidate()
        self.relay.set(False)
        self.relay_row.set('')
        self.toggle_relay()
        self.output_format.set(path.suffix.lower())
        self.folder=path.parent
        self.secondary.pack_forget()
        self.filename.config(text=path.name if len(path.name)<34 else path.name[:14]+'…'+path.name[-16:])

    def show(self,title,detail,error=False,ready=False):
        self.status.configure(text=title,fg=RED if error else ACCENT)
        self.detail.configure(text=detail,height=0 if error or ready or self.busy else 2)
        self.action.configure(text='开始拆分',command=self.start_cmd,state='normal' if ready and not self.busy else 'disabled')

    def keep_visible(self,event):
        if event.widget is self.root:
            bottom=self.root.winfo_screenheight()-65
            if self.root.winfo_rooty()+event.height>bottom and self.root.winfo_y()>0:
                self.root.geometry(f'+{max(0,self.root.winfo_x())}+{max(0,bottom-event.height-36)}')

    def stop_lookup(self):
        if self.delay is not None:
            self.root.after_cancel(self.delay)
            self.delay=None
        self.lookup_stop.set()
        self.request=()

    def reset_source(self):
        self.revision+=1
        self.reader_stop.set()
        self.stop_lookup()
        self.index=self.pending=self.plan=self.digest=self.out=None
        self.prefix=()
        self.extra.clear()
        self.reading=False
        self.secondary.pack_forget()
        self.cancel_read.pack_forget()
        self.activity.stop()
        self.activity.pack_forget()
        self.preview.clear()
        self.summary.config(text='跳过空白行，计入隐藏明细。每份保留明细之前的内容。')

    def cancel_scan(self,reason=None):
        self.reset_source()
        self.show('读取已停止' if reason else '已取消读取',reason or '未生成文件。可以重新读取或选择其他文件。',True)
        self.action.config(text='重新读取',command=self.invalidate,state='normal')

    def invalidate(self):
        if not self.path or self.busy:
            return
        self.reset_source()
        self.reader_stop=threading.Event()
        self.started=monotonic()
        self.scanned=0
        self.reading=True
        self.phase='正在读取工作表'
        self.refresh()
        self.activity.pack(fill='x',before=self.detail,pady=(5,2))
        self.activity.start(35)
        self.cancel_read.pack(side='left')
        revision=self.revision
        def notify(key,value):
            self.events.put((revision,key,value))
        self.launch('index',engine.scan_source,self.path,self.sheet.get() or None,
                    notify=notify,cancelled=self.reader_stop.is_set)

    def progress_text(self):
        self.last_tick=monotonic()
        count=f'已读至原表第 {self.scanned:,} 行　' if self.scanned else ''
        self.show(self.phase+'…',f'{count}已用 {int(self.last_tick-self.started)} 秒\n可继续调整设置，检查完成后即可拆分。')

    def sample_row(self,n):
        if n is None:
            return None
        if n<=len(self.prefix):
            return self.prefix[n-1]
        if self.index and (n>self.index.last or self.index.csv_data):
            return self.index.lookup([n])[n]
        return self.extra.get(n)

    def fetch_rows(self):
        self.delay=None
        request=self.request
        token=self.lookup_stop
        path,sheet,digest=self.path,self.sheet.get(),self.digest
        def read():
            try:
                return token,lookup_excel(path,sheet,digest,request,token.is_set),None
            except Exception as exc:
                return token,None,nice_error(exc)
        self.launch('lookup',read)

    def render_rows(self):
        numbers=[]
        for var in (self.header,self.start):
            raw=var.get()
            numbers.append(int(raw) if valid(raw) and int(raw)<=1048576 else None)
        h,s=numbers
        missing=tuple(n for n in numbers if n and n>engine.PREVIEW_ROWS and self.digest
                      and self.sample_row(n) is None)
        if missing!=self.request:
            self.stop_lookup()
            if missing:
                self.request=missing
                self.lookup_stop=threading.Event()
                self.delay=self.root.after(220,self.fetch_rows)
        values=[self.sample_row(n) for n in numbers]
        notes=[]
        for i,(n,row) in enumerate(zip(numbers,values)):
            if not n:
                text='请输入有效行号'
            elif row is None:
                text='正在读取该行…'
            elif self.index and n>self.index.last:
                text='已超出原表范围'
            elif not engine.core._has_data(row):
                text='该行为空，请调整表头' if i==0 else '该行为空，统计时跳过'
            else:
                text=''
            notes.append(text)
        self.preview.update_rows(numbers,values,notes)
        if not h or not s or h>=s:
            summary='行号应为正整数，明细起始行须在表头之后。'
        else:
            keep='第 1 行' if s==2 else f'第 1 至 {s-1} 行'
            summary=f'每份保留{keep}。跳过空白行，计入隐藏明细。'
        self.summary.config(text=summary)
        return h,s,values

    def refresh(self,*_):
        if self.busy or not (self.reading or self.index):
            return
        self.plan=self.pending=self.out=None
        self.secondary.pack_forget()
        h,s,values=self.render_rows()
        if self.reading:
            self.progress_text()
            return
        if not h or not s or h>=s:
            self.show('请核对行号','明细起始行须在表头之后，行号范围为 1 至 1048576。',True)
            return
        if None in values:
            self.show('正在读取指定行…','完整统计已保留，可以继续修改行号。')
            return
        if not valid(self.limit.get()):
            self.show('请填写每份明细条数','请输入大于 0 的整数。',True)
            return
        n=int(self.limit.get())
        try:
            plan=self.index.plan(h,s,values[0])
            if self.relay.get():
                if not valid(self.relay_row.get()):
                    self.show('请填写接力行号','请按原表行号填写，文件名中的数字是明细序号。',True)
                    return
                plan=plan.resume_at(int(self.relay_row.get()))
        except engine.InputError as exc:
            self.show('请核对行号',str(exc),True)
            return
        self.pending=self.plan=plan
        count=plan.remaining
        size=(count+n-1)//n
        last=(count-1)%n+1
        first=next(plan.batches(n,self.output_format.get()))[0]
        start=plan.records[plan.offset]
        actual=f'跳过 {plan.offset:,} 条，从原表第 {start} 行接力' if self.relay.get() else f'首条明细在原表第 {start} 行'
        self.show(f'{count:,} 条待拆    →    {size:,} 份    ·    最后一份 {last:,} 条',
                  f'{actual}。结果另存，原文件不变。\n首份　{first}',ready=True)

    def launch(self,key,fn,*args,**kwargs):
        rev=self.revision
        def job():
            try:
                result=fn(*args,**kwargs)
            except Exception as exc:
                self.events.put((rev,'error',nice_error(exc)))
            else:
                self.events.put((rev,key,result))
        threading.Thread(target=job,daemon=True).start()

    def lock(self,flag):
        self.busy=flag
        for control in [self.pick,*self.inputs]:
            control.config(state='disabled' if flag else 'normal')
        self.combo.config(state='disabled' if flag else 'readonly')

    def run(self):
        if not self.pending or self.busy or self.reading or self.pending.sheet!=self.sheet.get():
            return
        n=int(self.limit.get())
        count=(self.pending.remaining-1)//n+1
        if count>100 and not messagebox.askokcancel('确认文件数量',f'将生成 {count:,} 个文件，可能需要较长时间。继续吗？',parent=self.root):
            return
        if self.relay.get():
            if self.relay_folder is not None and not self.relay_folder.is_dir():
                messagebox.showinfo('请选择接力位置','原结果文件夹已移动或删除，请重新选择文件夹。',parent=self.root)
                self.relay_folder=None
                self.show_relay_folder()
            if self.relay_folder is None and not self.choose_relay_folder():
                return
        self.delivery=engine.Delivery()
        self.lock(True)
        self.stop.clear()
        self.secondary.config(text='取消',state='normal')
        self.secondary.pack(side='right',padx=10)
        self.show('正在准备文件…','')
        def update(i,total,name):
            self.events.put((self.revision,'step',(i,total,name)))
        def notify(key,value):
            self.events.put((self.revision,key,value))
        self.launch('done',engine.split,self.pending,n,update,self.stop.is_set,self.output_format.get(),
                    delivery=self.delivery,notify=notify,relay_folder=self.relay_folder if self.relay.get() else None)

    def aux(self):
        if self.busy:
            self.stop.set()
            self.secondary.config(state='disabled')
            self.show('正在取消…','已交付的文件会保留，当前未交付的文件将停止处理。')
        else:
            self.open_output()

    def open_output(self):
        if self.out:
            try:
                os.startfile(self.out)
            except OSError:
                messagebox.showinfo('保存位置',str(self.out),parent=self.root)

    def close(self):
        if self.busy:
            self.aux()
        else:
            self.reader_stop.set()
            self.stop_lookup()
            self.root.destroy()

    def continue_from(self,row):
        if self.delivery.parts:
            self.relay_folder=self.delivery.folder
        self.invalidate()
        self.relay.set(True)
        self.relay_row.set(str(row))
        self.toggle_relay()

    def interrupted(self,reason):
        receipt=self.delivery
        remaining=self.pending.remaining-receipt.count
        title='已取消拆分' if self.stop.is_set() else '拆分中断'
        counts=f'本次已交付 {receipt.parts} 份，共 {receipt.count:,} 条。剩余 {remaining:,} 条。'
        row=receipt.next_row
        tip=f'解决问题后，使用「拆分接力」从原表第 {row} 行继续。'
        if self.stop.is_set():
            reason='已交付的文件可以继续使用。' if receipt.parts else '本次尚未交付文件。'
            tip=f'下次可用「拆分接力」从原表第 {row} 行继续。'
        elif '同名文件' in reason:
            tip=f'请先核对同名文件，避免重复导入。如需另存，从第 {row} 行接力并选择其他文件夹。'
        elif '变化' in reason or '更新' in reason:
            tip=f'原表已更改。请先核对顺序及行号，原计划从第 {row} 行接力。'
        elif '公式' in reason or '单元格' in reason:
            tip=f'请修复并保存底表，再用「拆分接力」从原表第 {row} 行继续。'
        if receipt.cleanup_warning:
            reason+='\n'+receipt.cleanup_warning
        self.show(title,counts+'\n'+tip,True)
        dialog=tk.Toplevel(self.root)
        dialog.withdraw()
        dialog.title(title)
        dialog.transient(self.root)
        dialog.resizable(False,False)
        dialog.configure(bg=CARD)
        wrap=tk.Frame(dialog,bg=CARD,padx=20,pady=18)
        wrap.pack()
        def line(text,size=10,bold=False,color=INK):
            item=label(wrap,text,size,bold,color=color)
            item.configure(wraplength=420,justify='left')
            item.pack(anchor='w',pady=(0,8))
        line(title,14,True,ACCENT if self.stop.is_set() else RED)
        line(counts,11,True)
        line(reason[:420])
        line(tip,11,True,ACCENT)
        line('请保留已导出部分的行号和顺序。接力时会重新读取底表。',9,color=GRAY)
        actions=tk.Frame(wrap,bg=CARD)
        actions.pack(fill='x',pady=(6,0))
        def resume():
            dialog.destroy()
            self.continue_from(row)
        def dismiss():
            dialog.destroy()
            self.action.config(text='重新读取',command=self.invalidate,state='normal')
        if self.out:
            button(actions,'打开结果文件夹',self.open_output,False).pack(side='left',padx=(0,10))
        button(actions,'拆分接力',resume,True).pack(side='right')
        button(actions,'关闭',dismiss,False).pack(side='right',padx=(0,10))
        dialog.protocol('WM_DELETE_WINDOW',dismiss)
        dialog.update_idletasks()
        x=max(0,self.root.winfo_rootx()+(self.root.winfo_width()-dialog.winfo_reqwidth())//2)
        y=max(0,self.root.winfo_rooty()+(self.root.winfo_height()-dialog.winfo_reqheight())//2)
        dialog.geometry(f'+{x}+{y}')
        dialog.deiconify()
        dialog.grab_set()

    def poll(self):
        while not self.events.empty():
            rev,key,value=self.events.get()
            if rev!=self.revision:
                continue
            if key=='sheets':
                names,selected=value
                self.combo.config(values=names)
                self.sheet.set(selected)
                if len(names)>1:
                    self.sheetbar.pack(fill='x',before=self.line,pady=(7,0))
                else:
                    self.sheetbar.pack_forget()
                self.phase='正在读取行预览'
                self.refresh()
            elif key=='identity':
                self.digest=value
            elif key=='encoding':
                self.prefix=()
                self.scanned=0
                self.phase='正在重新识别 CSV 编码'
                self.refresh()
            elif key=='preview':
                self.prefix=value
                self.phase='正在统计明细，跳过空白行'
                self.refresh()
            elif key=='progress':
                self.scanned=value
                self.progress_text()
            elif key in ('checks','fingerprint'):
                self.phase='正在检查工作簿中的特殊对象' if key=='checks' else '正在确认原文件未被修改'
                self.progress_text()
            elif key=='index':
                self.reading=False
                self.activity.stop()
                self.activity.pack_forget()
                self.cancel_read.pack_forget()
                self.index=value
                self.prefix=value.preview
                self.refresh()
            elif key=='lookup':
                token,rows,error=value
                if token is not self.lookup_stop or token.is_set():
                    continue
                if error:
                    self.cancel_scan(error)
                    continue
                self.extra.update(rows)
                while len(self.extra)>16:
                    oldest=next(n for n in self.extra if str(n) not in (self.header.get(),self.start.get()))
                    del self.extra[oldest]
                self.stop_lookup()
                self.refresh()
            elif key=='values' and not self.stop.is_set():
                self.show('正在准备文本数据…','正在读取原表的值和已保存的公式结果。')
            elif key=='verify' and not self.stop.is_set():
                i,total,name=value
                self.show(f'正在读回核对    {i} / {total}',f'{name}\n核对通过后才会放入结果文件夹。')
            elif key=='folder':
                self.out=value
                self.open_button.pack(side='left')
            elif key=='retry' and not self.stop.is_set():
                self.show('文件暂时被占用，正在自动重试…',f'{value}遇到占用，最多等待约 10 秒。已交付文件不受影响。')
            elif key=='step' and not self.stop.is_set():
                i,total,name=value
                self.show(f'正在写入    {i} / {total}',f'{name}\n已交付 {i-1} 份。结果文件夹中的正式文件可提前使用。')
            elif key in ('error','done'):
                was_busy=self.busy
                self.lock(False)
                self.open_button.pack_forget()
                self.secondary.pack_forget()
                if not was_busy:
                    self.cancel_scan(value)
                    continue
                receipt=self.delivery
                self.out=receipt.folder if receipt.parts else None
                if self.out:
                    self.secondary.config(text='打开结果文件夹',state='normal')
                    self.secondary.pack(side='right',padx=10)
                if key=='done':
                    detail=f'本次已核对并交付 {receipt.parts} 份，共 {receipt.count:,} 条。\n{value.name}'
                    if receipt.cleanup_warning:
                        detail+='\n'+receipt.cleanup_warning
                    self.show('拆分完成',detail,ready=True)
                else:
                    self.interrupted(value)
        if self.reading and monotonic()-self.last_tick>=0.5:
            self.progress_text()
        self.root.after(75,self.poll)


def sample_columns(header, values):
    """Use physical column indexes; only omit columns empty in both rows."""
    return sorted({i for row in (header,values) for i,v in enumerate(row)
                   if engine.core._has_data((v,))})


def sample_value(value):
    if value is None:
        return ''
    if isinstance(value,bool):
        return 'TRUE' if value else 'FALSE'
    if isinstance(value,datetime):
        return engine.csv_text(value)
    return ' '.join(str(getattr(value,'text',value)).split())


class RowPreview(tk.Frame):
    """Two virtual rows with a frozen row label. Only paint visible columns."""
    def __init__(self,parent):
        super().__init__(parent,bg=CARD)
        self.normal=tkfont.Font(family=FONT,size=9)
        self.bold=tkfont.Font(family=FONT,size=9,weight='bold')
        self.line=self.bold.metrics('linespace')+9
        self.top=self.line-5
        self.canvas=tk.Canvas(self,bg=CARD,bd=0,highlightthickness=0,width=1,
                              height=2*self.line+self.top+1,takefocus=True)
        self.canvas.pack(fill='x')
        self.scroll=ttk.Scrollbar(self,orient='horizontal',command=self.move)
        self.canvas.bind('<Configure>',lambda _:self.paint())
        self.canvas.bind('<MouseWheel>',lambda e:self.shift(-1 if e.delta>0 else 1))
        self.canvas.bind('<Left>',lambda _:self.shift(-1))
        self.canvas.bind('<Right>',lambda _:self.shift(1))
        self.canvas.bind('<Button-1>',lambda _:self.canvas.focus_set())
        self.visible=4
        self.offset=0
        self.clear()

    def clear(self):
        self.offset=0
        self.update_rows((None,None),((),()),('选择文件后显示字段','选择文件后显示明细'))

    def update_rows(self,numbers,rows,notes):
        cols=sample_columns(*(row or () for row in rows))
        if cols!=getattr(self,'cols',None) or numbers!=getattr(self,'numbers',None):
            self.offset=0
            # If the first populated detail cell is far to the right, bring it into view.
            if rows[1] and not notes[1]:
                first=next((j for j,c in enumerate(cols) if c<len(rows[1]) and
                            engine.core._has_data((rows[1][c],))),0)
                if first>=self.visible:
                    self.offset=first
        self.cols,self.numbers,self.rows,self.notes=cols,numbers,rows,notes
        self.paint()

    def move(self,action,value,unit=None):
        if action=='moveto':
            self.offset=round(float(value)*len(self.cols))
            self.paint()
        else:
            self.shift(int(value)*(self.visible if unit=='pages' else 1))

    def shift(self,step):
        self.offset+=step
        self.paint()

    def paint(self):
        canvas=self.canvas
        w=canvas.winfo_width()
        if w<50:
            return
        canvas.delete('all')
        left=self.bold.measure('起始 · 1000000 行')+18
        room=max(1,w-left-1)
        self.visible=max(1,min(5,room//(self.normal.measure('0000000000')+14)))
        count=len(self.cols)
        self.offset=max(0,min(self.offset,count-self.visible))
        if count>self.visible:
            self.scroll.pack(fill='x')
            self.scroll.set(self.offset/count,(self.offset+self.visible)/count)
        else:
            self.scroll.pack_forget()
        cols=self.cols[self.offset:self.offset+self.visible]
        width=room/max(1,len(cols))
        def cell(x,y,end,height,text,bg,fg,font,center=False):
            canvas.create_rectangle(x,y,end,y+height,fill=bg,outline='#D3E2E0')
            text=text[:60]+('…' if len(text)>60 else '')
            if font.measure(text)>end-x-12:
                while text and font.measure(text+'…')>end-x-12:
                    text=text[:-1]
                text+='…'
            canvas.create_text((end+x)/2 if center else x+6,y+height/2,text=text,
                               font=font,fill=fg,anchor='center' if center else 'w')
        cell(0,0,left,self.top,'原表预览',BG,GRAY,self.normal,True)
        if not cols:
            cell(left,0,w-1,self.top,'原表列',BG,GRAY,self.normal,True)
        for j,col in enumerate(cols):
            cell(left+width*j,0,left+width*(j+1),self.top,get_column_letter(col+1),
                 BG,GRAY,self.normal,True)
        for i,(n,row,note) in enumerate(zip(self.numbers,self.rows,self.notes)):
            y=self.top+self.line*i
            title=('表头','起始')[i]
            if n:
                title+=f' · 第 {n} 行'
            bg,font,fg=(MINT,self.bold,ACCENT) if i==0 else (CARD,self.normal,INK)
            cell(0,y,left,self.line,title,bg,fg,self.bold,True)
            if note:
                cell(left,y,w-1,self.line,note,bg,GRAY,self.normal)
                continue
            for j,col in enumerate(cols):
                value=sample_value(row[col]) if col<len(row) else ''
                cell(left+width*j,y,left+width*(j+1),self.line,value,bg,fg,font)


def label(parent,text,size,bold=False,color=INK):
    return tk.Label(parent,text=text,bg=parent['bg'],fg=color,anchor='w',bd=0,padx=0,pady=0,
                    font=(FONT,size,'bold' if bold else 'normal'))


def button(parent,text,cmd,primary):
    return tk.Button(parent,text=text,command=cmd,relief='flat',bd=0,padx=16,pady=7,
                     cursor='hand2',bg=ACCENT if primary else '#E2EDEE',fg='white' if primary else INK,
                     activebackground='#125447' if primary else '#CFE4E5',activeforeground='white' if primary else INK,
                     disabledforeground='#9DBDB6' if primary else '#819699',font=(FONT,10,'bold'))


def valid(value):
    return value.isascii() and value.isdecimal() and len(value)<=9 and int(value)>0


if __name__=='__main__':
    import ctypes
    ctypes.windll.user32.SetProcessDPIAware()
    app_root=tk.Tk()
    app=App(app_root)
    app_root.mainloop()
