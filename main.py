"""Windows desktop entry point for 按行数拆分."""
import os
from pathlib import Path
import queue
import sys
import threading
import tkinter as tk
from tkinter import filedialog, ttk, messagebox
from zipfile import BadZipFile

import row_batches as engine
from excel_combiner.errors import ExcelCombinerError

BG, CARD, INK, GRAY = '#F2F5F6', '#FFFFFF', '#162E39', '#526772'
ACCENT, MINT, RED = '#086B5B', '#E5F4EF', '#AC3524'
FONT = 'Microsoft YaHei UI'


def nice_error(exc):
    if isinstance(exc, ExcelCombinerError):
        return str(exc)
    if isinstance(exc, PermissionError):
        return '文件被占用或所在目录不可写。请关闭文件或选择可写目录中的副本。'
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
        self.busy = self.closing = False
        self.delay = None
        self.follow = True
        self.auto = False
        self.folder = Path(sys.executable if getattr(sys,'frozen',False) else __file__).parent
        self.header, self.start, self.limit = [tk.StringVar(value=v) for v in ('1','2','5000')]
        self.sheet = tk.StringVar()
        self.output_format = tk.StringVar(value='.xlsx')
        self.inputs = []
        panel = tk.Frame(root,bg=BG,padx=23,pady=18)
        panel.pack(fill='both',expand=True)
        label(panel,'按行数拆分',17,True).pack(anchor='w')
        label(panel,'按原顺序分成多份，每份都保留明细之前的内容。',10,color=GRAY).pack(anchor='w',pady=(2,14))
        card=tk.Frame(panel,bg=CARD,padx=17,pady=15,highlightthickness=1,highlightbackground='#DEE6E7')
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
        self.combo.bind('<<ComboboxSelected>>',self.invalidate)
        self.line=tk.Frame(card,height=1,bg='#E3EBED')
        self.line.pack(fill='x',pady=(14,12))
        fields=tk.Frame(card,bg=CARD)
        fields.pack(fill='x')
        for i,(name,var) in enumerate([('表头行',self.header),('明细起始行',self.start),('每份明细条数',self.limit)]):
            fields.columnconfigure(i,weight=1,uniform='col')
            wrap=tk.Frame(fields,bg=CARD)
            wrap.grid(row=0,column=i,sticky='ew',padx=(0 if i==0 else 7,0 if i==2 else 7))
            label(wrap,name,10,True).pack(anchor='w',pady=(0,5))
            border=tk.Frame(wrap,bg='white',highlightbackground='#B8C9CC',highlightcolor=ACCENT,highlightthickness=1)
            border.pack(fill='x')
            entry=tk.Entry(border,width=12,textvariable=var,relief='flat',font=('Segoe UI',12),fg=INK,
                           bg=CARD,disabledbackground=BG,highlightthickness=0,selectbackground=ACCENT)
            entry.pack(fill='x',padx=7,pady=4)
            entry.bind('<FocusIn>',lambda e,b=border: b.config(highlightbackground=ACCENT))
            entry.bind('<FocusOut>',lambda e,b=border: b.config(highlightbackground='#B8C9CC'))
            entry.bind('<Control-a>',lambda e:(e.widget.select_range(0,'end'),'break')[1])
            self.inputs.append(entry)
        label(card,'空白行跳过，隐藏明细也计入。文件名为「原名_份号_明细范围」。',9,color=GRAY).pack(anchor='w',pady=(9,0))
        formats=tk.Frame(card,bg=CARD)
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
        self.detail=label(self.box,'默认第 1 行为表头，从第 2 行开始，每份 5000 条。',9,color=GRAY)
        self.detail.configure(justify='left',anchor='nw',height=3)
        self.detail.pack(fill='x',pady=(3,0))
        bottom=tk.Frame(panel,bg=BG)
        bottom.pack(fill='x')
        self.action=button(bottom,'开始拆分',self.run,True)
        self.action.pack(side='right')
        self.secondary=button(bottom,'打开结果文件夹',self.aux,False)
        self.secondary.pack(side='right',padx=10)
        self.secondary.pack_forget()
        self.action.config(state='disabled')
        root.update_idletasks()
        width=card.winfo_reqwidth()
        self.detail.configure(wraplength=width-35)
        self.status.configure(wraplength=width-35,justify='left')
        self.filename.configure(wraplength=width-self.pick.winfo_reqwidth()-57,justify='left')
        self.header.trace_add('write',self.on_header)
        self.start.trace_add('write',self.on_start)
        self.limit.trace_add('write',self.refresh)
        root.protocol('WM_DELETE_WINDOW',self.close)
        root.after(75,self.poll)
        root.update_idletasks()
        x=max(0,(root.winfo_screenwidth()-root.winfo_reqwidth())//2)
        y=max(0,(root.winfo_screenheight()-root.winfo_reqheight())//2-32)
        root.geometry(f'+{x}+{y}')
        if len(sys.argv)==2:
            root.after(150,lambda:self.select(Path(sys.argv[1])))

    def on_header(self,*_):
        if self.follow and valid(self.header.get()):
            self.auto=True
            self.start.set(str(int(self.header.get())+1))
            self.auto=False
        self.invalidate()

    def on_start(self,*_):
        if not self.auto:
            self.follow=valid(self.header.get()) and self.start.get()==str(int(self.header.get())+1)
            self.invalidate()

    def choose(self):
        directory=self.folder/'样本' if not self.path and (self.folder/'样本').is_dir() else self.folder
        value=filedialog.askopenfilename(parent=self.root,initialdir=str(directory),title='选择要拆分的文件',
                                         filetypes=[('Excel 和 CSV','*.xlsx *.csv'),('Excel','*.xlsx'),('CSV','*.csv')])
        if value:
            self.select(Path(value))

    def select(self,path):
        if self.delay is not None:
            self.root.after_cancel(self.delay)
            self.delay=None
        self.path,self.plan,self.out=path,None,None
        self.output_format.set(path.suffix.lower())
        self.revision+=1
        self.folder=path.parent
        self.secondary.pack_forget()
        self.filename.config(text=path.name if len(path.name)<34 else path.name[:14]+'…'+path.name[-16:])
        self.sheetbar.pack_forget()
        self.sheet.set('')
        self.show('正在读取工作表…','')
        self.launch('sheets',engine.filesheets,path)

    def show(self,title,detail,error=False,ready=False):
        self.status.configure(text=title,fg=RED if error else ACCENT)
        self.detail.configure(text=detail,height=0 if error or ready else 3)
        self.action.configure(state='normal' if ready and not self.busy else 'disabled')

    def invalidate(self,*_):
        if not self.path or not self.sheet.get():
            return
        self.revision+=1
        self.plan=self.out=None
        self.secondary.pack_forget()
        if self.delay is not None:
            self.root.after_cancel(self.delay)
        self.show('正在核对行号…','')
        self.delay=self.root.after(320,self.inspect)

    def inspect(self):
        self.delay=None
        if not self.sheet.get():
            return
        h,s=self.header.get(),self.start.get()
        if not valid(h) or not valid(s) or not int(h)<int(s)<=1048576:
            self.show('请核对行号','表头行和明细起始行应为正整数，明细起始行须在表头之后。',True)
            return
        self.launch('inspect',engine.inspect_source,self.path,self.sheet.get(),int(h),int(s))

    def refresh(self,*_):
        if not self.plan or self.busy:
            return
        self.out=None
        self.secondary.pack_forget()
        if not valid(self.limit.get()):
            self.show('请填写每份明细条数','请输入大于 0 的整数。',True)
            return
        n=int(self.limit.get())
        count=len(self.plan.records)
        size=(count+n-1)//n
        last=(count-1)%n+1
        h='、'.join(str(v).strip() for v in self.plan.fields if v not in ('',None)).replace('\n',' ')
        h=h[:30]+('…' if len(h)>30 else '')
        prefix = '保留第 1 行' if self.plan.start==2 else f'保留第 1 至 {self.plan.start-1} 行'
        first = next(self.plan.batches(n,self.output_format.get()))[0]
        self.show(f'{count:,} 条明细    →    {size:,} 份    ·    最后一份 {last:,} 条',
                  f'字段　{h}\n首份　{first}\n{prefix}。结果另存，原文件不变。',ready=True)

    def launch(self,key,fn,*args):
        rev=self.revision
        def job():
            try:
                result=fn(*args)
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
        if not self.plan or self.busy:
            return
        n=int(self.limit.get())
        count=(len(self.plan.records)-1)//n+1
        if count>100 and not messagebox.askokcancel('确认文件数量',f'将生成 {count:,} 个文件，可能需要较长时间。继续吗？',parent=self.root):
            return
        self.requested_count=count
        self.lock(True)
        self.stop.clear()
        self.secondary.config(text='取消',state='normal')
        self.secondary.pack(side='right',padx=10)
        self.show('正在准备文件…','')
        def update(i,total,name):
            self.events.put((self.revision,'step',(i,total,name)))
        self.launch('done',engine.split,self.plan,n,update,self.stop.is_set,self.output_format.get())

    def aux(self):
        if self.busy:
            self.stop.set()
            self.secondary.config(state='disabled')
            self.show('正在取消…','当前文件处理完后清理临时结果。')
        elif self.out:
            try:
                os.startfile(self.out)
            except OSError:
                messagebox.showinfo('保存位置',str(self.out),parent=self.root)

    def close(self):
        if self.busy:
            self.closing=True
            self.aux()
        else:
            self.root.destroy()

    def poll(self):
        while not self.events.empty():
            rev,key,value=self.events.get()
            if rev!=self.revision:
                continue
            if key=='sheets':
                self.combo.config(values=value)
                self.sheet.set(value[0])
                if len(value)>1:
                    self.sheetbar.pack(fill='x',before=self.line,pady=(10,0))
                self.invalidate()
            elif key=='inspect':
                self.plan=value
                self.refresh()
            elif key=='step' and not self.stop.is_set():
                i,total,name=value
                self.show(f'正在拆分和核对    {i} / {total}',name)
            elif key in ('error','done'):
                was_busy=self.busy
                self.lock(False)
                if self.closing:
                    self.root.destroy()
                    return
                if key=='done':
                    self.out=value
                    self.secondary.config(text='打开结果文件夹',state='normal')
                    self.show('拆分完成',f'已核对 {len(self.plan.records):,} 条明细，生成 {self.requested_count} 份。\n{value.name}',ready=True)
                else:
                    self.secondary.pack_forget()
                    self.show('已取消' if self.stop.is_set() and was_busy else '请检查文件或设置',value,True,ready=bool(self.plan))
                    if was_busy and not self.stop.is_set() and len(value)>54:
                        messagebox.showerror('拆分未完成',value,parent=self.root)
        self.root.after(75,self.poll)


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
