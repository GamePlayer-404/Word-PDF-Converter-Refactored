# -*- coding: utf-8 -*-
"""
文件转换工具 - PDF/Word互转（图形界面版）
- 支持添加文件/文件夹、拖拽导入、逐文件状态显示、转换进度
- 转换结果统一保存到程序所在目录（脚本或 exe 所在目录）
- 临时文件统一放在 cache 子目录，不写入系统临时目录（C盘）
- 可用 PyInstaller 打包成免安装 exe（见 打包发布.bat）
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import sys
import threading

# 项目根目录：转换结果保存在这里
# 打包成 exe 后 __file__ 指向解包临时目录，须改用 exe 所在目录
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
# 缓存目录：所有临时文件写在这里
CACHE_DIR = os.path.join(BASE_DIR, "cache")
OUTPUT_DIR = BASE_DIR

# 依赖缺失提示的统一前缀（批量任务据此判断是否中止）
DEPS_MISSING_PREFIX = "缺少依赖库"


def setup_cache():
    """创建缓存目录，并把 TEMP/TMP 环境变量指向它，
    这样 pdf2docx / docx2pdf 等库产生的临时文件都会落在 cache 里。"""
    global CACHE_DIR
    try:
        os.makedirs(CACHE_DIR, exist_ok=True)
    except OSError:
        # 目录不可写（如从只读位置运行）时退回系统默认临时目录，保证程序能用
        import tempfile
        CACHE_DIR = tempfile.gettempdir()
        return
    for var in ("TMP", "TEMP", "TMPDIR"):
        os.environ[var] = CACHE_DIR
    # 清理上次运行可能残留的临时文件；被占用的文件跳过不删
    for name in os.listdir(CACHE_DIR):
        path = os.path.join(CACHE_DIR, name)
        try:
            if os.path.isfile(path):
                os.remove(path)
        except OSError:
            pass


def unique_path(directory, filename):
    """同名文件已存在时自动追加 (1)、(2)……避免覆盖已有文件。"""
    base, ext = os.path.splitext(filename)
    path = os.path.join(directory, filename)
    i = 1
    while os.path.exists(path):
        path = os.path.join(directory, f"{base}({i}){ext}")
        i += 1
    return path


def remove_if_exists(path):
    """删除转换失败时可能留下的残留输出文件。"""
    try:
        if os.path.exists(path):
            os.remove(path)
    except OSError:
        pass


def shorten(text, limit=40):
    """取首行并截断，用于列表里的失败原因显示。"""
    text = text.splitlines()[0]
    return text if len(text) <= limit else text[:limit - 1] + "…"


class FileConverterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("文件转换工具 - PDF ⇄ Word")
        self.root.geometry("760x560")
        self.root.minsize(640, 480)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

        # 界面配色
        self.bg = "#F4F6FA"          # 背景
        self.primary = "#3B5BDB"     # 主色
        self.primary_dark = "#2F49B0"
        self.border = "#DAE0EC"

        self.busy = False
        self.mode_var = tk.StringVar(value="pdf2word")  # pdf2word / word2pdf
        self.files = []  # 每项: {"path": 路径, "status": 状态文本, "tag": 状态颜色标签}

        self._setup_style()
        self._build_ui()
        self._enable_dnd_if_available()

        self.status_var.set(
            "就绪 — 添加文件，或直接把文件拖进窗口" if self.dnd_ok
            else "就绪 — 请添加要转换的文件")

    # ---------------- 样式 ----------------
    def _setup_style(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TRadiobutton", background=self.bg,
                        font=("微软雅黑", 10), focuscolor=self.bg)
        style.map("TRadiobutton", background=[("active", self.bg)])
        style.configure("Treeview", background="white", fieldbackground="white",
                        rowheight=30, font=("微软雅黑", 10), borderwidth=0, relief="flat")
        style.configure("Treeview.Heading", font=("微软雅黑", 9, "bold"),
                        background="#EEF1F8", foreground="#4A5468", relief="flat")
        style.map("Treeview.Heading", background=[("active", "#E4E9F5")])
        style.map("Treeview", background=[("selected", "#DCE4FF")],
                  foreground=[("selected", "#20293C")])
        style.configure("Horizontal.TProgressbar", troughcolor="#E6EAF4",
                        background=self.primary, thickness=8, borderwidth=0)

    # ---------------- 界面 ----------------
    def _button(self, parent, text, command, kind="ghost"):
        """统一样式的按钮（不负责布局，由调用方 pack）"""
        if kind == "primary":
            bg, fg, abg, afg = self.primary, "white", self.primary_dark, "white"
            dbg, dfg = "#9FB0E8", "#EDF0FA"   # 禁用态：变浅，明确不可点击
        else:
            bg, fg, abg, afg = "#E9EDF7", "#2F3B52", "#DDE3F2", "#2F3B52"
            dbg, dfg = "#EDF0F7", "#9AA3B8"
        btn = tk.Button(parent, text=text, command=command, bg=bg, fg=fg,
                        activebackground=abg, activeforeground=afg,
                        disabledforeground=dfg,
                        relief=tk.FLAT, bd=0, padx=14, pady=7,
                        font=("微软雅黑", 10), cursor="hand2")
        btn.normal_bg = bg
        btn.disabled_bg = dbg
        return btn

    def _build_ui(self):
        self.root.configure(bg=self.bg)

        # ---- 顶部标题栏 ----
        header = tk.Frame(self.root, bg=self.primary)
        header.pack(fill=tk.X)
        title_box = tk.Frame(header, bg=self.primary)
        title_box.pack(padx=24, pady=(16, 14), anchor="w")
        tk.Label(title_box, text="文件转换工具", bg=self.primary, fg="white",
                 font=("微软雅黑", 17, "bold")).pack(anchor="w")
        tk.Label(title_box, text=f"PDF ⇄ Word 互转 ｜ 结果保存到：{OUTPUT_DIR} ｜ 临时文件：cache",
                 bg=self.primary, fg="#D8E0FF", font=("微软雅黑", 9)).pack(anchor="w")

        # ---- 底部操作栏（先 pack 到底部）----
        bottom = tk.Frame(self.root, bg="white",
                          highlightbackground=self.border, highlightthickness=1)
        bottom.pack(fill=tk.X, side=tk.BOTTOM)
        inner = tk.Frame(bottom, bg="white")
        inner.pack(fill=tk.X, padx=20, pady=14)

        self.progress = ttk.Progressbar(inner, mode="determinate", maximum=1)
        self.progress.pack(fill=tk.X)

        row2 = tk.Frame(inner, bg="white")
        row2.pack(fill=tk.X, pady=(10, 0))
        self.start_btn = self._button(row2, "▶ 开始转换", self.start_convert, kind="primary")
        self.start_btn.pack(side=tk.RIGHT)
        self.open_btn = self._button(row2, "打开输出文件夹", self.open_output)
        self.open_btn.pack(side=tk.RIGHT, padx=(0, 8))
        self.status_var = tk.StringVar()
        tk.Label(row2, textvariable=self.status_var, bg="white", fg="#5A6472",
                 font=("微软雅黑", 9), anchor="w").pack(side=tk.LEFT, fill=tk.X, expand=True)

        # ---- 主体区域 ----
        body = tk.Frame(self.root, bg=self.bg)
        body.pack(fill=tk.BOTH, expand=True, padx=24, pady=(16, 20))

        # 转换方向
        mode_frame = tk.Frame(body, bg=self.bg)
        mode_frame.pack(fill=tk.X)
        tk.Label(mode_frame, text="转换方向：", bg=self.bg, fg="#2B2F3A",
                 font=("微软雅黑", 10)).pack(side=tk.LEFT)
        ttk.Radiobutton(mode_frame, text="PDF → Word", value="pdf2word",
                        variable=self.mode_var,
                        command=self._on_mode_change).pack(side=tk.LEFT, padx=(8, 18))
        ttk.Radiobutton(mode_frame, text="Word → PDF", value="word2pdf",
                        variable=self.mode_var,
                        command=self._on_mode_change).pack(side=tk.LEFT)
        self.mode_widgets = mode_frame.winfo_children()[1:]

        # 文件列表
        list_frame = tk.Frame(body, bg="white",
                              highlightbackground=self.border, highlightthickness=1)
        list_frame.pack(fill=tk.BOTH, expand=True, pady=(12, 0))

        scroll = ttk.Scrollbar(list_frame, orient=tk.VERTICAL)
        self.tree = ttk.Treeview(list_frame, columns=("file", "status"),
                                 show="headings", yscrollcommand=scroll.set,
                                 selectmode="extended")
        self.tree.heading("file", text="文件")
        self.tree.heading("status", text="状态")
        self.tree.column("file", anchor="w", minwidth=200, stretch=True)
        self.tree.column("status", anchor="center", width=230, minwidth=140, stretch=False)
        scroll.config(command=self.tree.yview)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(1, 0), pady=1)
        scroll.pack(side=tk.RIGHT, fill=tk.Y, padx=(0, 1), pady=1)
        self.tree.bind("<Delete>", lambda e: self.remove_selected())

        # 状态颜色
        self.tree.tag_configure("wait", foreground="#6B7280")
        self.tree.tag_configure("run", foreground=self.primary)
        self.tree.tag_configure("done", foreground="#1E8E4E")
        self.tree.tag_configure("fail", foreground="#C0392B")
        self.tree.tag_configure("skip", foreground="#8A8F9C")

        # 空列表提示（覆盖在列表上方）
        self.empty_label = tk.Label(
            list_frame, bg="white", fg="#9AA3B8", font=("微软雅黑", 11),
            text="尚未添加文件\n\n点击下方“添加文件 / 添加文件夹”，或直接将文件拖入窗口")
        self.empty_label.place(relx=0.5, rely=0.5, anchor="center")

        # 列表操作按钮
        btns = tk.Frame(body, bg=self.bg)
        btns.pack(fill=tk.X, pady=12)
        self.add_btn = self._button(btns, "＋ 添加文件", self.add_files)
        self.add_btn.pack(side=tk.LEFT)
        self.folder_btn = self._button(btns, "＋ 添加文件夹", self.add_folder)
        self.folder_btn.pack(side=tk.LEFT, padx=(8, 0))
        self.remove_btn = self._button(btns, "－ 移除所选", self.remove_selected)
        self.remove_btn.pack(side=tk.LEFT, padx=(8, 0))
        self.clear_btn = self._button(btns, "清空列表", self.clear_list)
        self.clear_btn.pack(side=tk.LEFT, padx=(8, 0))

        self.action_buttons = [self.start_btn, self.add_btn, self.folder_btn,
                               self.remove_btn, self.clear_btn]

    # ---------------- 拖拽支持（需 tkinterdnd2，未安装则自动忽略）----------------
    def _enable_dnd_if_available(self):
        self.dnd_ok = False
        if not hasattr(self.root, "dnd_bind"):
            return
        try:
            from tkinterdnd2 import DND_FILES
            self.root.drop_target_register(DND_FILES)
            self.root.dnd_bind("<<Drop>>", self._on_drop)
            self.dnd_ok = True
        except Exception:
            pass

    def _on_drop(self, event):
        if self.busy:
            return
        try:
            raw = self.root.tk.splitlist(event.data)
        except Exception:
            raw = (event.data,)
        exts = self._valid_exts()
        paths = []
        for p in raw:
            if os.path.isdir(p):
                for f in sorted(os.listdir(p)):
                    if f.lower().endswith(exts):
                        paths.append(os.path.join(p, f))
            elif p.lower().endswith(exts):
                paths.append(p)
        if paths:
            self._add_paths(paths)
        else:
            self.status_var.set("拖入的文件与当前转换方向不匹配")

    # ---------------- 文件列表管理 ----------------
    def _valid_exts(self):
        if self.mode_var.get() == "pdf2word":
            return (".pdf",)
        return (".docx", ".doc")

    def add_files(self):
        if self.busy:
            return
        exts = self._valid_exts()
        if exts[0] == ".pdf":
            types = [("PDF文件", "*.pdf")]
        else:
            types = [("Word文件", "*.docx *.doc")]
        paths = filedialog.askopenfilenames(title="选择文件", filetypes=types)
        self._add_paths(paths)

    def add_folder(self):
        if self.busy:
            return
        folder = filedialog.askdirectory(title="选择文件夹（将添加其中所有匹配的文件）")
        if not folder:
            return
        exts = self._valid_exts()
        names = sorted(f for f in os.listdir(folder) if f.lower().endswith(exts))
        self._add_paths([os.path.join(folder, n) for n in names])

    def _add_paths(self, paths):
        existing = {item["path"].lower() for item in self.files}
        added = 0
        for p in paths:
            if p and p.lower() not in existing:
                self.files.append({"path": p, "status": "等待中", "tag": "wait"})
                existing.add(p.lower())
                added += 1
        self.refresh_list()
        if added:
            self.status_var.set(f"已添加 {added} 个文件")
        elif paths:
            messagebox.showinfo("提示", "所选文件已在列表中（或与转换方向不匹配）")

    def remove_selected(self):
        if self.busy:
            return
        selected = {self.tree.index(iid) for iid in self.tree.selection()}
        for idx in sorted(selected, reverse=True):
            del self.files[idx]
        self.refresh_list()

    def clear_list(self):
        if self.busy or not self.files:
            return
        if messagebox.askyesno("确认", "清空文件列表？"):
            self.files = []
            self.refresh_list()
            self.status_var.set("就绪")

    def _on_mode_change(self):
        # 切换方向后，之前因方向不符被跳过的文件恢复待命
        for item in self.files:
            if item["status"].startswith("跳过"):
                item["status"] = "等待中"
                item["tag"] = "wait"
        self.refresh_list()

    def refresh_list(self):
        self.tree.delete(*self.tree.get_children())
        for item in self.files:
            self.tree.insert("", tk.END,
                             values=(os.path.basename(item["path"]), item["status"]),
                             tags=(item["tag"],))
        if self.files:
            self.empty_label.place_forget()
        else:
            self.empty_label.place(relx=0.5, rely=0.5, anchor="center")
        self._update_start_label()

    def _set_item_status(self, index, text, tag):
        self.files[index]["status"] = text
        self.files[index]["tag"] = tag
        children = self.tree.get_children()
        if index < len(children):
            iid = children[index]
            self.tree.set(iid, "status", text)
            self.tree.item(iid, tags=(tag,))
        self._update_start_label()

    def _update_start_label(self):
        pending = sum(1 for it in self.files if not it["status"].startswith("✓"))
        self.start_btn.config(text="▶ 开始转换" if pending == 0 else f"▶ 开始转换（{pending}）")

    def _set_action_state(self, enabled):
        state = tk.NORMAL if enabled else tk.DISABLED
        for btn in self.action_buttons:
            btn.config(state=state,
                       bg=btn.normal_bg if enabled else btn.disabled_bg)
        for widget in self.mode_widgets:
            widget.config(state=state)

    # ---------------- 转换 ----------------
    def start_convert(self):
        if self.busy:
            return
        if not self.files:
            messagebox.showinfo("提示", "请先添加要转换的文件")
            return

        mode = self.mode_var.get()
        if mode == "pdf2word":
            func, ext = self._do_pdf_to_word, ".docx"
        else:
            func, ext = self._do_word_to_pdf, ".pdf"
        valid_exts = self._valid_exts()

        # 依赖先统一检查一次，避免每个文件都报一遍
        ok, msg = self._check_deps(mode)
        if not ok:
            messagebox.showerror("错误", msg)
            return

        targets = []
        for i, item in enumerate(self.files):
            if not item["path"].lower().endswith(valid_exts):
                if not item["status"].startswith("跳过"):
                    self._set_item_status(i, "跳过（方向不符）", "skip")
            elif not item["status"].startswith("✓"):
                targets.append(i)  # 等待中或失败的都（重新）转换，已完成的不重复

        if not targets:
            messagebox.showinfo("提示", "没有需要转换的文件")
            return

        self.busy = True
        self._set_action_state(False)
        self.progress.config(maximum=len(targets), value=0)
        self.status_var.set(f"正在转换 0/{len(targets)}")

        thread = threading.Thread(target=self._worker,
                                  args=(func, ext, targets), daemon=True)
        thread.start()

    def _check_deps(self, mode):
        try:
            if mode == "pdf2word":
                import pdf2docx  # noqa: F401
            else:
                import docx2pdf  # noqa: F401
            return True, ""
        except ImportError:
            name = "pdf2docx" if mode == "pdf2word" else "docx2pdf"
            return False, f"{DEPS_MISSING_PREFIX} {name}，请先运行 install_deps.bat 安装"

    def _worker(self, func, ext, targets):
        done = 0
        failed = []  # [(文件名, 失败原因)]
        total = len(targets)
        for n, idx in enumerate(targets, start=1):
            name = os.path.basename(self.files[idx]["path"])
            self.root.after(0, lambda i=idx: self._set_item_status(i, "转换中…", "run"))
            self.root.after(0, lambda c=n, t=total, nm=name:
                            self.status_var.set(f"正在转换 {c}/{t}：{nm}"))

            input_path = self.files[idx]["path"]
            output_path = unique_path(
                OUTPUT_DIR,
                os.path.splitext(os.path.basename(input_path))[0] + ext)

            ok, msg = func(input_path, output_path)
            if ok:
                done += 1
                self.root.after(0, lambda i=idx, o=output_path: self._set_item_status(
                    i, f"✓ 已生成 {os.path.basename(o)}", "done"))
            else:
                failed.append((name, msg))
                self.root.after(0, lambda i=idx, s=shorten(msg): self._set_item_status(
                    i, f"✗ {s}", "fail"))
            self.root.after(0, lambda v=n: self.progress.config(value=v))

        self.root.after(0, lambda: self._all_done(done, failed, total))

    def _all_done(self, done, failed, total):
        self.busy = False
        self._set_action_state(True)
        self._update_start_label()

        if not failed:
            self.status_var.set(f"全部完成：{done} 个文件")
            messagebox.showinfo("完成", f"转换完成！成功 {done} 个\n保存位置：{OUTPUT_DIR}")
            return

        lines = "\n".join(f"• {name}：{msg}" for name, msg in failed)
        if done == 0:
            self.status_var.set("转换失败")
            messagebox.showerror("错误", f"全部转换失败！\n\n{lines}")
        else:
            self.status_var.set(f"完成：成功 {done}，失败 {len(failed)}")
            messagebox.showinfo(
                "部分完成",
                f"成功 {done} 个，失败 {len(failed)} 个\n保存位置：{OUTPUT_DIR}\n\n"
                f"失败文件：\n{lines}")

    def _do_pdf_to_word(self, input_path, output_path):
        """执行PDF转Word"""
        try:
            from pdf2docx import Converter
        except ImportError:
            return False, f"{DEPS_MISSING_PREFIX} pdf2docx，请先运行 install_deps.bat 安装"

        cv = None
        try:
            cv = Converter(input_path)
            cv.convert(output_path)
            return True, "转换完成！"
        except Exception as e:
            remove_if_exists(output_path)
            return False, f"转换失败：{e}"
        finally:
            if cv is not None:
                try:
                    cv.close()
                except Exception:
                    pass

    def _do_word_to_pdf(self, input_path, output_path):
        """执行Word转PDF"""
        try:
            from docx2pdf import convert
        except ImportError:
            return False, f"{DEPS_MISSING_PREFIX} docx2pdf，请先运行 install_deps.bat 安装"

        try:
            convert(input_path, output_path)
            return True, "转换完成！"
        except Exception as e:
            # 未安装 Word 时 docx2pdf 会抛出 com_error，给出明确提示
            if type(e).__name__ == "com_error":
                return False, "转换失败：未检测到 Microsoft Word。\nWord→PDF 功能需要本机安装 Office（Word）。"
            remove_if_exists(output_path)
            return False, f"转换失败：{e}"

    # ---------------- 其他 ----------------
    def open_output(self):
        os.startfile(OUTPUT_DIR)

    def _on_close(self):
        if self.busy:
            if not messagebox.askyesno("确认退出", "正在转换中，退出将中断任务。\n确定退出吗？"):
                return
        self.root.destroy()


def main():
    setup_cache()
    # 若安装了 tkinterdnd2 则启用拖拽（root 换成支持拖放的 Tk）
    try:
        from tkinterdnd2 import TkinterDnD
        root = TkinterDnD.Tk()
    except Exception:
        root = tk.Tk()
    app = FileConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
