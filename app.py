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
        self.root = root
        self.path = None
        root.title('公文校验系统')
        scale = root.winfo_fpixels('1i') / 96
        width = min(round(1160 * scale), root.winfo_screenwidth() - 20)
        height = min(round(800 * scale), root.winfo_screenheight() - 85)
        root.geometry(f'{width}x{height}')
        root.minsize(min(width, round(820 * scale)), min(height, round(620 * scale)))

        font = 'PingFang SC' if __import__('sys').platform == 'darwin' else 'Microsoft YaHei UI'
        bg, ink, muted = '#f1f3f6', '#17283c', '#7e8b9a'
        navy, blue, line = '#142b43', '#2c5ed6', '#e5eaf0'
        root.configure(bg=bg)
        style = ttk.Style()
        style.theme_use('clam')
        style.configure('Primary.TButton', font=(font, 11, 'bold'), padding=(18, 8),
                        background=blue, foreground='white', borderwidth=0, focuscolor=blue)
        style.map('Primary.TButton', background=[('active', '#214dbb'), ('pressed', '#1c429e')])
        style.configure('Secondary.TButton', font=(font, 10), padding=(14, 7),
                        background='white', foreground='#34465a', bordercolor='#dce3eb',
                        borderwidth=1, relief='solid', focuscolor='white')
        style.map('Secondary.TButton', background=[('active', '#f4f7fb'), ('pressed', '#e9eff8')])

        # A restrained masthead keeps the document workspace visually separate
        # from the operating system window chrome.
        header = tk.Frame(root, bg=navy, padx=32, pady=17)
        header.pack(fill='x')
        mark = tk.Frame(header, bg='#dbe7ff', width=38, height=38)
        mark.pack(side='left', padx=(0, 12))
        mark.pack_propagate(False)
        tk.Label(mark, text='文', font=(font, 16, 'bold'), fg=navy, bg='#dbe7ff').pack(expand=True)
        brand = tk.Frame(header, bg=navy)
        brand.pack(side='left')
        tk.Label(brand, text='公文校验', font=(font, 14, 'bold'), fg='white', bg=navy).pack(anchor='w')
        tk.Label(brand, text='DOCUMENT WORKSPACE', font=(font, 8), fg='#8fa5ba', bg=navy).pack(anchor='w')
        tk.Label(header, text='●   本地离线运行', font=(font, 10), fg='#b8d4ca', bg='#203c52', padx=13, pady=7).pack(side='right')

        footer = tk.Frame(root, bg=bg, padx=32, pady=11)
        footer.pack(side='bottom', fill='x')
        tk.Label(footer, text='DOCUMENT REVIEW   /   公文格式工作台', font=(font, 9), fg='#98a4b1', bg=bg).pack(side='left')
        tk.Label(footer, text='请人工复核字体、附件及分页', font=(font, 9), fg='#98a4b1', bg=bg).pack(side='right')

        body = tk.Frame(root, bg=bg, padx=32, pady=22)
        body.pack(fill='both', expand=True)
        heading = tk.Frame(body, bg=bg)
        heading.pack(fill='x', pady=(0, 18))
        tk.Label(heading, text='WORKSPACE  /  文档审核', font=(font, 9, 'bold'), fg='#8b9aad', bg=bg).pack(anchor='w')
        tk.Label(heading, text='让每一份公文，更加规范。', font=(font, 22, 'bold'), fg=ink, bg=bg).pack(anchor='w', pady=(5, 2))
        tk.Label(heading, text='选择文档后，即可进行格式审核与调整。', font=(font, 10), fg=muted, bg=bg).pack(anchor='w')

        workspace = tk.Frame(body, bg=bg)
        workspace.pack(fill='both', expand=True)
        left = tk.Frame(workspace, bg='white', width=330, highlightbackground=line, highlightthickness=1)
        left.pack(side='left', fill='y', padx=(0, 16))
        left.pack_propagate(False)
        left_inner = tk.Frame(left, bg='white', padx=21, pady=14)
        left_inner.pack(fill='both', expand=True)
        tk.Label(left_inner, text='01  /  DOCUMENT', font=(font, 9, 'bold'), fg=blue, bg='white').pack(anchor='w')
        tk.Label(left_inner, text='选择文档', font=(font, 16, 'bold'), fg=ink, bg='white').pack(anchor='w', pady=(5, 4))
        tk.Label(left_inner, text='支持 Word、WPS 和文本文件', font=(font, 10), fg=muted, bg='white').pack(anchor='w')

        file_box = tk.Frame(left_inner, bg='#f5f7fa', highlightbackground='#e8edf3', highlightthickness=1, padx=14, pady=10)
        file_box.pack(fill='x', pady=(10, 8))
        tk.Label(file_box, text='当前文档', font=(font, 9), fg='#98a5b4', bg='#f5f7fa').pack(anchor='w', pady=(0, 3))
        self.label = tk.Label(file_box, text='尚未选择文件', font=(font, 10, 'bold'), fg='#53667b',
                              bg='#f5f7fa', anchor='w', wraplength=230, justify='left')
        self.label.pack(fill='x')
        ttk.Button(left_inner, text='选择文档', style='Secondary.TButton', command=self.select).pack(fill='x')
        tk.Frame(left_inner, bg=line, height=1).pack(fill='x', pady=10)
        tk.Label(left_inner, text='02  /  ACTIONS', font=(font, 9, 'bold'), fg=blue, bg='white').pack(anchor='w')
        tk.Label(left_inner, text='开始处理', font=(font, 14, 'bold'), fg=ink, bg='white').pack(anchor='w', pady=(3, 7))
        ttk.Button(left_inner, text='开始审核', style='Primary.TButton', command=self.audit).pack(fill='x')
        ttk.Button(left_inner, text='生成调整后的副本', style='Secondary.TButton', command=self.fix).pack(fill='x', pady=(5, 0))
        ttk.Button(left_inner, text='本地模型辅助审核', style='Secondary.TButton', command=self.ai_review).pack(fill='x', pady=(5, 0))
        tk.Label(left_inner, text='原文件不会被覆盖', font=(font, 9), fg='#9aa7b5', bg='white').pack(anchor='w', pady=(6, 0))

        results = tk.Frame(workspace, bg='white', highlightbackground=line, highlightthickness=1)
        results.pack(side='left', fill='both', expand=True)
        results_head = tk.Frame(results, bg='white', padx=24, pady=20)
        results_head.pack(fill='x')
        title_block = tk.Frame(results_head, bg='white')
        title_block.pack(side='left')
        tk.Label(title_block, text='03  /  REVIEW', font=(font, 9, 'bold'), fg=blue, bg='white').pack(anchor='w')
        tk.Label(title_block, text='审核结果', font=(font, 16, 'bold'), fg=ink, bg='white').pack(anchor='w', pady=(5, 0))
        ttk.Button(results_head, text='导出正确格式', style='Secondary.TButton', command=self.export).pack(side='right')
        bar = tk.Frame(results, bg='#f6f8fb', padx=14, pady=9)
        bar.pack(fill='x', padx=24, pady=(0, 5))
        tk.Label(bar, text='●', font=(font, 9), fg='#61a494', bg='#f6f8fb').pack(side='left', padx=(0, 7))
        self.status = tk.Label(bar, text='等待选择文件', font=(font, 10), fg='#5e7083', bg='#f6f8fb', anchor='w')
        self.status.pack(side='left', fill='x', expand=True)
        self.out = scrolledtext.ScrolledText(results, wrap='word', font=(font, 11), fg='#415469',
                                            bg='white', relief='flat', borderwidth=0, highlightthickness=0,
                                            padx=24, pady=18, spacing3=7, insertbackground=ink)
        self.out.pack(fill='both', expand=True)
        self.out.insert('end', '准备开始审核\n\n选择一份需要处理的文档，点击「开始审核」，结果将在这里呈现。\n\n你也可以生成调整后的副本，或将规范格式导出到指定位置。\n\n文件仅在本机处理，请结合原文复核自动识别结果。')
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

