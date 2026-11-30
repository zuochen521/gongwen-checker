import hashlib
import hmac
import json
import os
from pathlib import Path
import queue
import re
import secrets
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from datetime import datetime

from document_input import FILE_TYPES
from format_audit import process
import qwen_local

BASE = Path(__file__).resolve().parent
DATA = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "GongwenAudit"
BG, LIGHT, WHITE = "#edf5fd", "#dcecfb", "#ffffff"
NAVY, BLUE, MUTED, BORDER = "#103861", "#156dc2", "#526b82", "#cadcec"
FONT = "Microsoft YaHei UI"
TYPES = "、".join(pattern[1:] for pattern in FILE_TYPES[0][1].split())


def write_json(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_name(path.name + "." + secrets.token_hex(6) + ".tmp")
    try:
        temp.write_text(json.dumps(value, ensure_ascii=False), encoding="utf-8")
        temp.replace(path)
    finally:
        temp.unlink(missing_ok=True)


def pin_hash(pin, salt):
    return hashlib.pbkdf2_hmac("sha256", pin.encode(), bytes.fromhex(salt), 300_000).hex()


class App:
    def __init__(self, root):
        self.root = root
        root.title("公文审核系统")
        w, h = root.winfo_screenwidth(), root.winfo_screenheight()
        root.geometry(f"{min(1220, w-36)}x{min(740, h-80)}")
        root.minsize(min(870, w-36), min(565, h-80))
        root.configure(bg=BG)
        self.seals = {size: tk.PhotoImage(file=BASE / f"seal{size}.png") for size in (20, 54, 132)}
        root.iconphoto(True, self.seals[20])
        style = ttk.Style(root)
        style.theme_use("clam")
        for name, background, foreground in (("Primary", BLUE, WHITE), ("Secondary", "#e8f2fc", NAVY)):
            style.configure(name+".TButton", background=background, foreground=foreground,
                            bordercolor=BORDER, padding=(13, 8), font=(FONT, 11))
            style.map(name+".TButton", background=[("disabled", "#d6e3ef"), ("active", "#217fce" if name=="Primary" else "#d4e6fa")],
                      foreground=[("disabled", MUTED)])
        style.configure("Treeview", font=(FONT, 10), rowheight=30)
        style.configure("Treeview.Heading", font=(FONT, 10, "bold"), background=LIGHT, foreground=NAVY)
        self.screen = None
        self.path = None
        self.audited = False
        self.busy = False
        self.record_view = False
        self.jobs = queue.Queue()
        self.pin_file = DATA / "login.json"
        self.history_file = DATA / "history.json"
        self.failed_attempts = 0
        self.retry_at = 0
        self.login()

    def label(self, parent, text, size=11, bg=BG, fg=NAVY, bold=False, **kwargs):
        return tk.Label(parent, text=text, bg=bg, fg=fg, font=(FONT, size, "bold" if bold else "normal"), **kwargs)

    def button(self, parent, text, command, primary=False):
        return ttk.Button(parent, text=text, command=command,
                          style="Primary.TButton" if primary else "Secondary.TButton")

    def clear_screen(self):
        if self.screen is not None:
            self.screen.destroy()
        self.screen = tk.Frame(self.root, bg=BG)
        self.screen.pack(fill="both", expand=True)

    def login(self):
        self.clear_screen()
        self.path = None
        self.audited = False
        setup = not self.pin_file.exists()
        self.label(self.screen, "大庆油田档案馆", 10, fg=MUTED).pack(side="bottom", pady=15)
        block = tk.Frame(self.screen, bg=BG)
        block.place(relx=.5, rely=.46, anchor="center")
        self.label(block, "公文审核系统", 30, bold=True).pack()
        self.label(block, "规范行文 · 精准审核", 12, fg=MUTED).pack(pady=(5, 22))
        panel = tk.Frame(block, bg=WHITE, highlightbackground=BORDER, highlightthickness=1)
        panel.pack()
        form = tk.Frame(panel, bg=WHITE, padx=35, pady=27)
        form.pack(side="left", fill="both")
        brand = tk.Frame(panel, bg=LIGHT, padx=26, pady=29)
        brand.pack(side="right", fill="both", expand=True)
        tk.Label(brand, image=self.seals[132], bg=LIGHT).pack()
        self.label(brand, "大庆油田档案馆", 16, bg=LIGHT, bold=True).pack(pady=(10, 0))
        self.label(form, "设置登录密码" if setup else "密码登录", 19, bg=WHITE, bold=True).pack(anchor="w")
        self.label(form, "首次使用，请设置并确认四位数字密码" if setup else "请输入四位数字密码", bg=WHITE, fg=MUTED).pack(anchor="w", pady=(5, 12))
        validate = (form.register(lambda value: re.fullmatch(r"[0-9]{0,4}", value) is not None), "%P")
        pin = tk.StringVar()
        confirm = tk.StringVar()
        def field(variable, title):
            self.label(form, title, 10, bg=WHITE).pack(anchor="w")
            row = tk.Frame(form, bg=WHITE)
            row.pack(anchor="w", pady=(3, 6))
            boxes = []
            for _ in range(4):
                box = self.label(row, "", 15, bg=BG, width=3, height=1,
                                 highlightbackground=BORDER, highlightthickness=1)
                box.pack(side="left", padx=(0, 5), ipady=4)
                boxes.append(box)
            entry = ttk.Entry(row, textvariable=variable, show="●", width=17, justify="center",
                              font=(FONT, 17), validate="key", validatecommand=validate)
            entry.place(x=0, y=0, width=1, height=1)
            def redraw(*args):
                length = len(variable.get())
                for index, box in enumerate(boxes):
                    active = entry.focus_get() == entry and index == min(length, 3)
                    box.configure(text="●" if index < length else "│" if active else "",
                                  highlightbackground=BLUE if active else BORDER)
            for box in boxes:
                box.bind("<Button-1>", lambda event: entry.focus_set())
            variable.trace_add("write", redraw)
            entry.bind("<FocusIn>", redraw)
            entry.bind("<FocusOut>", redraw)
            entry.bind("<Return>", lambda event: submit())
            return entry
        entry = field(pin, "登录密码")
        if setup:
            field(confirm, "确认密码")
        error = self.label(form, "", 10, bg=WHITE, fg="#9b3b17", wraplength=278, justify="left")
        error.pack(anchor="w")
        def submit():
            value = pin.get()
            if len(value) != 4:
                error.config(text="请输入四位数字。")
                return
            if not setup and time.monotonic() < self.retry_at:
                error.config(text="尝试次数过多，请稍后再试。")
                return
            try:
                if setup:
                    if value != confirm.get():
                        error.config(text="两次输入的密码不一致。")
                        return
                    salt = secrets.token_hex(16)
                    write_json(self.pin_file, {"salt": salt, "hash": pin_hash(value, salt)})
                else:
                    saved = json.loads(self.pin_file.read_text(encoding="utf-8"))
                    if not hmac.compare_digest(pin_hash(value, saved["salt"]), saved["hash"]):
                        self.failed_attempts += 1
                        if self.failed_attempts >= 5:
                            self.retry_at = time.monotonic() + 30
                            self.failed_attempts = 0
                            error.config(text="连续五次输错，请等待 30 秒。")
                        else:
                            error.config(text="密码错误，请重新输入。")
                        pin.set("")
                        entry.focus_set()
                        return
            except (OSError, ValueError, KeyError) as exc:
                messagebox.showerror("登录失败", str(exc), parent=self.root)
                return
            self.failed_attempts = 0
            self.workbench()
        self.button(form, "设置并进入" if setup else "验证并进入 →", submit, True).pack(fill="x", pady=(5, 0))
        entry.focus_set()

    def card(self, parent, title):
        panel = tk.Frame(parent, bg=WHITE, highlightbackground=BORDER, highlightthickness=1)
        self.label(panel, title, 14, bg=LIGHT, bold=True, anchor="w", padx=16, pady=10).pack(fill="x")
        return panel

    def workbench(self):
        self.clear_screen()
        self.record_view = False
        header = tk.Frame(self.screen, bg=LIGHT, padx=18, pady=10)
        header.pack(fill="x")
        tk.Label(header, image=self.seals[54], bg=LIGHT).pack(side="left")
        self.label(header, "公文审核系统", 22, bg=LIGHT, bold=True).pack(side="left", padx=15)
        self.logout = self.button(header, "退出登录", self.login)
        self.logout.pack(side="right")
        footer = tk.Frame(self.screen, bg=LIGHT, padx=15, pady=6)
        footer.pack(side="bottom", fill="x")
        self.status = self.label(footer, "就绪", 10, bg=LIGHT, fg=MUTED)
        self.status.pack(side="left")
        self.label(footer, "大庆油田档案馆", 10, bg=LIGHT).pack(side="right")
        self.nav = tk.Frame(self.screen, bg=LIGHT, padx=9, pady=14)
        self.nav.pack(side="left", fill="y")
        self.review_nav = self.button(self.nav, "公文审核", lambda: self.show_page(False), True)
        self.review_nav.pack(fill="x")
        self.history_nav = self.button(self.nav, "审核记录", lambda: self.show_page(True))
        self.history_nav.pack(fill="x", pady=8)
        main = tk.Frame(self.screen, bg=BG, padx=15, pady=12)
        main.pack(fill="both", expand=True)
        self.main = main
        self.review_page = tk.Frame(main, bg=BG)
        self.history_page = tk.Frame(main, bg=BG)
        self.label(self.review_page, "公文审核", 22, bold=True).pack(anchor="w")
        self.label(self.review_page, "导入公文，检查格式与文字规范", fg=MUTED).pack(anchor="w", pady=(2, 11))
        columns = tk.Frame(self.review_page, bg=BG)
        columns.pack(fill="both", expand=True)
        columns.grid_columnconfigure(0, weight=4, uniform="panel")
        columns.grid_columnconfigure(1, weight=5, uniform="panel")
        columns.grid_rowconfigure(0, weight=1)
        pending = self.card(columns, "待审公文")
        pending.grid(row=0, column=0, sticky="nsew", padx=(0, 7))
        result = self.card(columns, "审核结果")
        result.grid(row=0, column=1, sticky="nsew", padx=(7, 0))
        commands = tk.Frame(pending, bg=WHITE)
        commands.pack(side="bottom", fill="x", padx=15, pady=12)
        self.start = self.button(commands, "开始审核", lambda: self.run("audit"), True)
        self.start.pack(fill="x")
        self.ai = self.button(commands, "本地模型辅助审核", lambda: self.run("ai"))
        self.ai.pack(fill="x", pady=(7, 0))
        drop = tk.Frame(pending, bg=BG, highlightbackground="#a2c9ee", highlightthickness=1)
        drop.pack(fill="both", expand=True, padx=15, pady=(15, 0))
        body = tk.Frame(drop, bg=BG)
        body.place(relx=.5, rely=.5, relwidth=.93, anchor="center")
        self.label(body, "▤", 29, fg=BLUE).pack()
        self.filename = self.label(body, "请选择待审公文", 13, bold=True, wraplength=260)
        self.filename.pack(pady=(0, 9))
        self.select_button = self.button(body, "选择文件", self.select)
        self.select_button.pack()
        self.label(body, "支持格式\n" + TYPES, 10, fg=MUTED, wraplength=265).pack(pady=(8, 0))
        self.export_button = self.button(result, "导出正确格式", self.export, True)
        self.export_button.pack(side="bottom", fill="x", padx=15, pady=12)
        self.result_title = self.label(result, "", 16, bg=WHITE, bold=True)
        self.result_title.pack(pady=(12, 4))
        output = tk.Frame(result, bg=WHITE)
        output.pack(fill="both", expand=True, padx=13)
        self.detail = tk.Text(output, wrap="word", font=(FONT, 11), bg=WHITE, fg=NAVY,
                              relief="flat", padx=6, pady=4, spacing3=5, height=4)
        scroll = ttk.Scrollbar(output, command=self.detail.yview)
        self.detail.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.detail.pack(side="left", fill="both", expand=True)
        self.show_result("暂无审核结果", "完成审核后，将在这里显示审核结论和问题明细。", MUTED)
        self.label(self.history_page, "审核记录", 22, bold=True).pack(anchor="w", pady=(0, 12))
        self.history_list = ttk.Treeview(self.history_page, columns=("time", "file", "result"), show="headings", selectmode="browse")
        for key, name, width in (("time", "审核时间", 145), ("file", "文档名称", 215), ("result", "审核结论", 170)):
            self.history_list.heading(key, text=name)
            self.history_list.column(key, width=width, minwidth=100)
        self.history_list.pack(fill="both", expand=True)
        self.show_page(False)
        self.refresh_buttons()

    def show_page(self, history):
        self.record_view = history
        self.review_page.pack_forget()
        self.history_page.pack_forget()
        self.review_nav.configure(style="Secondary.TButton" if history else "Primary.TButton")
        self.history_nav.configure(style="Primary.TButton" if history else "Secondary.TButton")
        if history:
            self.history_list.delete(*self.history_list.get_children())
            try:
                for row in reversed(self.read_history()):
                    self.history_list.insert("", "end", values=row)
            except (OSError, ValueError) as exc:
                messagebox.showerror("无法读取审核记录", str(exc), parent=self.root)
        (self.history_page if history else self.review_page).pack(fill="both", expand=True)

    def read_history(self):
        if self.history_file.exists():
            return json.loads(self.history_file.read_text(encoding="utf-8"))
        return []

    def show_result(self, title, detail, color):
        self.result_title.config(text=title, fg=color)
        self.detail.config(state="normal")
        self.detail.delete("1.0", "end")
        self.detail.insert("1.0", detail)
        self.detail.config(state="disabled")

    def refresh_buttons(self):
        for widget, allowed in ((self.select_button, True), (self.start, self.path is not None),
                                (self.ai, self.path is not None), (self.export_button, self.audited),
                                (self.logout, True), (self.history_nav, True), (self.review_nav, True)):
            widget.state(["!disabled"] if allowed and not self.busy else ["disabled"])

    def select(self):
        path = filedialog.askopenfilename(parent=self.root, filetypes=FILE_TYPES)
        if path:
            self.path = Path(path)
            self.audited = False
            self.filename.config(text=self.path.name)
            self.status.config(text="文件已选择")
            self.show_result("等待审核", "点击「开始审核」检查当前文档。", MUTED)
            self.refresh_buttons()

    def export(self):
        target = filedialog.asksaveasfilename(parent=self.root, title="导出正确格式",
                   initialdir=self.path.parent, initialfile=self.path.stem+"_格式校正版.docx",
                   defaultextension=".docx", filetypes=[("Word 文档", "*.docx")])
        if target:
            self.run("export", Path(target))

    def run(self, action, target=None):
        if not self.path or self.busy:
            return
        path = self.path
        self.busy = True
        self.refresh_buttons()
        self.status.config(text={"audit":"正在审核…", "export":"正在导出…", "ai":"本地模型审核中…"}[action])
        def worker():
            output = None
            try:
                if action == "ai":
                    findings = qwen_local.review(path)
                else:
                    findings, output = process(path, action == "export", target)
                    if output:
                        findings, _ = process(output)
                self.jobs.put((findings, output, None))
            except Exception as exc:
                self.jobs.put((None, output, str(exc)))
        threading.Thread(target=worker, daemon=True).start()
        self.root.after(60, lambda: self.finish(action, path))

    def finish(self, action, path):
        try:
            findings, output, error = self.jobs.get_nowait()
        except queue.Empty:
            self.root.after(60, lambda: self.finish(action, path))
            return
        self.busy = False
        if error is not None:
            self.status.config(text="处理失败")
            if output:
                self.show_result("已导出，复核失败", f"保存位置：{output}\n\n{error}", "#9b3b17")
            else:
                messagebox.showerror("处理失败", error, parent=self.root)
        elif action == "ai":
            self.show_result("本地模型辅助审核", findings, NAVY)
            self.status.config(text="模型审核完成")
        else:
            notes = [item for item in findings if item.startswith("人工复核")]
            issues = [item for item in findings if not item.startswith("人工复核")]
            self.audited = True
            verdict = f"发现 {len(issues)} 项问题" if issues else "审核通过"
            lines = [f"{i}. {item}" for i, item in enumerate(issues, 1)] or ["已检查项目未发现问题。"]
            lines.extend(notes)
            if output:
                lines.insert(0, f"导出文件复核\n保存位置：{output}")
            self.show_result(verdict, "\n\n".join(lines), "#a44413" if issues else "#16713c")
            self.status.config(text="已导出并复核" if output else verdict)
            if action == "audit":
                try:
                    rows = self.read_history()
                    rows.append([datetime.now().strftime("%Y-%m-%d %H:%M"), path.name, verdict])
                    write_json(self.history_file, rows[-200:])
                except (OSError, ValueError) as exc:
                    self.status.config(text=f"审核已完成，记录未保存：{exc}")
        self.refresh_buttons()


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()
