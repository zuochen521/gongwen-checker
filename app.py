from document_input import FILE_TYPES, read_parts
from mixed_heading import mixed_boundary, formatted_runs
from body_rules import BodyRules
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
from pathlib import Path
import zipfile, xml.etree.ElementTree as ET, re, copy
import threading
import qwen_local

from format_audit import process

class App:
    def __init__(self, root):
        self.root=root; self.path=None
        root.title('公文校验系统'); scale = root.winfo_fpixels('1i') / 96
        width = min(round(1000 * scale), root.winfo_screenwidth() - 20)
        height = min(round(720 * scale), root.winfo_screenheight() - 85)
        root.geometry(f'{width}x{height}')
        root.minsize(min(width, round(780 * scale)), min(height, round(580 * scale)))
        root.configure(bg='#f2f5f9')
        style=ttk.Style(); style.theme_use('clam')
        style.configure('Primary.TButton', font=('Microsoft YaHei UI', 12, 'bold'), padding=(20, 11), background='#2457a7', foreground='white', borderwidth=0)
        style.map('Primary.TButton', background=[('active','#194785')])
        style.configure('Secondary.TButton', font=('Microsoft YaHei UI', 12), padding=(18, 10), background='#e8eef8', foreground='#234b80', borderwidth=0)
        style.map('Secondary.TButton', background=[('active','#d7e4f5')])
        header=tk.Frame(root,bg='#183b70',padx=30,pady=20); header.pack(fill='x')
        tk.Label(header,text='公文校验系统',font=('Microsoft YaHei UI',20,'bold'),fg='white',bg='#183b70').pack(anchor='w')
        tk.Label(header,text='离线处理  ·  公文格式检查与调整',font=('Microsoft YaHei UI',12),fg='#c6d8f3',bg='#183b70').pack(anchor='w',pady=(4,0))
        body=tk.Frame(root,bg='#f2f5f9',padx=28,pady=20); body.pack(fill='both',expand=True)
        card=tk.Frame(body,bg='white',padx=22,pady=18); card.pack(fill='x')
        tk.Label(card,text='选择待处理文件',font=('Microsoft YaHei UI',14,'bold'),fg='#203450',bg='white').pack(anchor='w')
        row=tk.Frame(card,bg='white'); row.pack(fill='x',pady=(12,0))
        ttk.Button(row,text='选择文档',style='Secondary.TButton',command=self.select).pack(side='left')
        self.label=tk.Label(row,text='尚未选择文件（支持 Word、WPS 和文本）',font=('Microsoft YaHei UI',12),fg='#445365',bg='white',anchor='w'); self.label.pack(side='left',fill='x',expand=True,padx=15)
        actions=tk.Frame(body,bg='#f2f5f9'); actions.pack(fill='x',pady=16)
        ttk.Button(actions,text='开始审核',style='Primary.TButton',command=self.audit).pack(side='left')
        ttk.Button(actions,text='本地模型辅助审核',style='Secondary.TButton',command=self.ai_review).pack(side='left',padx=2)
        ttk.Button(actions,text='生成调整后的副本',style='Secondary.TButton',command=self.fix).pack(side='left',padx=10)
        self.status=tk.Label(actions,text='等待选择文件',font=('Microsoft YaHei UI',11),fg='#445365',bg='#f2f5f9'); self.status.pack(side='right')
        results=tk.Frame(body,bg='white',padx=22,pady=18); results.pack(fill='both',expand=True)
        tk.Label(results,text='审核结果',font=('Microsoft YaHei UI',14,'bold'),fg='#203450',bg='white').pack(anchor='w')
        tk.Label(results,text='请检查自动识别的段落类型，并在 Word 中复核生成的副本。',font=('Microsoft YaHei UI',11),fg='#445365',bg='white').pack(anchor='w',pady=(4,12))
        self.out=scrolledtext.ScrolledText(results,wrap='word',font=('Microsoft YaHei UI',13),fg='#182536',bg='white',relief='flat',padx=14,pady=12,spacing3=5)
        ttk.Button(results,text='导出正确格式',style='Primary.TButton',command=self.export).pack(side='bottom',anchor='e',pady=6)
        self.out.pack(fill='both',expand=True)
        self.out.insert('end','欢迎使用公文校验系统。\n\n1. 选择需要处理的 Word 文件。\n2. 点击“开始审核”，查看识别结果。\n3. 点击“生成调整后的副本”，在原文件所在目录查看结果。\n\n文件仅在本机处理，原文件不会被覆盖。')
        tk.Label(root,text='本地离线运行  ·  处理完成后请人工复核字体、附件及分页',font=('Microsoft YaHei UI',11),fg='#445365',bg='#f2f5f9',pady=8).pack()
    def select(self):
        f=filedialog.askopenfilename(filetypes=FILE_TYPES)
        if f:
            self.path=f; self.label.config(text=f,fg='#263d5d'); self.status.config(text='文件已选择')
    def run(self,fix,destination=None):
        if not self.path:
            messagebox.showinfo('提示','请先选择文档')
            return
        try:
            findings,output=process(self.path,fix,destination)
            if output:
                findings,_=process(output)
            notes=[item for item in findings if item.startswith('人工复核')]
            issues=[item for item in findings if item not in notes]
            verdict=f'发现 {len(issues)} 项不符合标准' if issues else '审核通过'
            self.out.delete('1.0','end')
            self.out.insert('end', ('导出文件复核结果：' if output else '') + verdict)
            for index,item in enumerate(issues,1):
                self.out.insert('end',f'\n\n{index}. {item}')
            if not issues:
                self.out.insert('end','\n\n当前自动审核项目均符合要求。')
            for note in notes:
                self.out.insert('end','\n\n'+note)
            if output:
                self.out.insert('end','\n\n已保存：'+str(output))
            self.status.config(text=verdict)
        except Exception as e:
            self.status.config(text='处理失败')
            messagebox.showerror('处理失败',str(e))

    def export(self):
        if not self.path:
            messagebox.showinfo('提示','请先选择文档')
            return
        source=Path(self.path)
        target=filedialog.asksaveasfilename(title='导出正确格式',initialdir=str(source.parent),
            initialfile=source.stem+'_格式校正版.docx',defaultextension='.docx',
            filetypes=[('Word 文档','*.docx')])
        if target:
            self.run(True,Path(target))
    def ai_review(self):
        if not self.path:
            messagebox.showinfo('提示','请先选择文档'); return
        path=self.path
        self.status.config(text='本地模型审核中，请稍候…')
        def worker():
            try:
                result=qwen_local.review(path)
                self.root.after(0, lambda: self.show_ai(result))
            except qwen_local.DocumentError as exc:
                self.root.after(0, lambda msg=str(exc): self.document_error(msg))
            except Exception as exc:
                msg=str(exc)
                self.root.after(0, lambda: self.ai_error(msg))
        threading.Thread(target=worker,daemon=True).start()
    def show_ai(self,result):
        self.out.delete('1.0','end')
        self.out.insert('end','本地模型辅助审核（仅供人工参考，不会自动修改文件）\n\n'+result)
        self.status.config(text='模型审核完成')
    def document_error(self,msg):
        self.status.config(text='文档无法审核')
        messagebox.showerror('文档无法审核',msg)
    def ai_error(self,msg):
        self.status.config(text='模型审核失败')
        messagebox.showerror('本地模型不可用','请确认本机 Ollama 正在运行且已安装 qwen2.5:1.5b。\n\n'+msg)
    def audit(self): self.run(False)
    def fix(self): self.run(True)
if __name__=='__main__':
    import sys
    if sys.platform == 'win32':
        import ctypes
        ctypes.windll.user32.SetProcessDPIAware()
    root=tk.Tk(); App(root); root.mainloop()

