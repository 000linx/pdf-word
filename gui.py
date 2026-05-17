import os
import sys
import threading
import math
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path

from converter import BatchConverter, ConversionError


try:
    _DPI_SCALE = tk.Tk()
    _DPI_SCALE.withdraw()
    _BASE_DPI = 96.0
    _DPI = _DPI_SCALE.winfo_fpixels('1i')
    _DPI_SCALE.destroy()
    _DPISCALE = _DPI / _BASE_DPI
except Exception:
    _DPISCALE = 1.0


class PDFWordConverterApp:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("PDF  Word  格式转换工具 v2.0")
        self.root.geometry("920x720")
        self.root.minsize(720, 560)

        self._dp = _DPISCALE

        self._setup_icon()
        self._apply_theme()

        self.batch_converter: BatchConverter = None
        self.conversion_thread = None
        self.file_list: list = []
        self.output_dir = tk.StringVar(value=os.path.join(os.path.expanduser("~"), "Documents"))
        self.conversion_type = tk.StringVar(value="pdf2word")

        self._animations = {}
        self._pulse_phase = 0.0

        self._build_ui()
        self._center_window()

        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.bind("<Control-v>", lambda e: self._paste_files())

    def _setup_icon(self):
        try:
            if getattr(sys, 'frozen', False):
                base = sys._MEIPASS
            else:
                base = os.path.dirname(__file__)
            ico = os.path.join(base, "icon.ico")
            if os.path.exists(ico):
                self.root.iconbitmap(ico)
        except Exception:
            pass

    def _apply_theme(self):
        style = ttk.Style()
        available = style.theme_names()
        preferred = [
            "vista", "winnative", "clam", "alt", "default"
        ]
        for t in preferred:
            if t in available:
                style.theme_use(t)
                break

        self.colors = {
            "bg0":         "#f8fafc",
            "bg1":         "#ffffff",
            "bg2":         "#f1f5f9",
            "surface":     "#ffffff",
            "brand":       "#6366f1",
            "brand_hover": "#4f46e5",
            "brand_soft":  "#eef2ff",
            "brand_border":"#c7d2fe",
            "success":     "#10b981",
            "success_hover":"#059669",
            "danger":      "#ef4444",
            "danger_hover":"#dc2626",
            "warning":     "#f59e0b",
            "text0":       "#0f172a",
            "text1":       "#334155",
            "text2":       "#64748b",
            "text3":       "#94a3b8",
            "border":      "#e2e8f0",
            "border_focus":"#6366f1",
            "log_bg":      "#0f172a",
            "log_text":    "#e2e8f0",
            "log_accent":  "#6366f1",
            "overlay":     "#0f172a",
            "white":       "#ffffff",
        }

        C = self.colors
        self.root.configure(bg=C["bg0"])

        style.configure("Card.TFrame",
                        background=C["surface"])
        style.configure("Dark.TFrame",
                        background=C["log_bg"])

        style.configure("Header.TLabel",
                        background=C["brand"],
                        foreground=C["white"],
                        font=("Microsoft YaHei UI", int(18 * self._dp), "bold"))
        style.configure("SubHeader.TLabel",
                        background=C["surface"],
                        foreground=C["text0"],
                        font=("Microsoft YaHei UI", int(10 * self._dp)))
        style.configure("Primary.TButton",
                        font=("Microsoft YaHei UI", int(10 * self._dp), "bold"),
                        padding=(20, 8))
        style.configure("Secondary.TButton",
                        font=("Microsoft YaHei UI", int(9 * self._dp)),
                        padding=(12, 6))

    def _center_window(self):
        self.root.update_idletasks()
        w = self.root.winfo_width()
        h = self.root.winfo_height()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        x = (sw - w) // 2
        y = (sh - h) // 2
        self.root.geometry(f"+{x}+{y}")

    def _dp_scaled(self, *values):
        return tuple(v * self._dp for v in values)

    def _build_ui(self):
        C = self.colors
        dp = self._dp

        self.root.configure(bg=C["bg0"])

        self._build_header()

        main = tk.Frame(
            self.root, bg=C["bg0"],
            highlightthickness=0
        )
        main.pack(fill=tk.BOTH, expand=True, padx=int(20 * dp), pady=(int(16 * dp), int(8 * dp)))
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(0, weight=1)

        card_outer = tk.Frame(
            main, bg=C["border"],
            highlightthickness=0
        )
        card_outer.pack(fill=tk.BOTH, expand=True)

        card_inner = tk.Frame(
            card_outer, bg=C["surface"],
            highlightthickness=0
        )
        card_inner.pack(fill=tk.BOTH, expand=True, padx=1, pady=1)

        mode_row = tk.Frame(card_inner, bg=C["surface"])
        mode_row.pack(fill=tk.X, padx=int(24 * dp), pady=(int(20 * dp), int(12 * dp)))

        tk.Label(
            mode_row, text="转换模式",
            font=("Microsoft YaHei UI", int(11 * dp), "bold"),
            bg=C["surface"], fg=C["text0"]
        ).pack(side=tk.LEFT, padx=(0, int(16 * dp)))

        for text, value in [("PDF  Word", "pdf2word"), ("Word  PDF", "word2pdf")]:
            container = tk.Frame(mode_row, bg=C["surface"])
            container.pack(side=tk.LEFT, padx=(0, int(12 * dp)))
            rb = tk.Radiobutton(
                container, text=text, variable=self.conversion_type, value=value,
                font=("Microsoft YaHei UI", int(10 * dp)),
                bg=C["surface"], fg=C["text1"],
                activebackground=C["surface"],
                activeforeground=C["brand"],
                selectcolor=C["surface"],
                cursor="hand2",
                indicatoron=False,
                padx=int(16 * dp), pady=int(8 * dp),
                relief="flat", bd=0,
            )
            rb.pack(side=tk.LEFT)

            self._bind_radio_hover(rb, container, C)
            self._bind_radio_select(rb, C)

            if value == "pdf2word":
                rb.select()

        sep1 = tk.Canvas(
            card_inner, bg=C["border"], height=1,
            highlightthickness=0
        )
        sep1.pack(fill=tk.X, padx=int(24 * dp))

        list_section = tk.Frame(card_inner, bg=C["surface"])
        list_section.pack(fill=tk.BOTH, expand=True, padx=int(24 * dp), pady=int(12 * dp))

        list_toolbar = tk.Frame(list_section, bg=C["surface"])
        list_toolbar.pack(fill=tk.X, pady=(0, int(8 * dp)))

        tk.Label(
            list_toolbar, text="文件列表",
            font=("Microsoft YaHei UI", int(11 * dp), "bold"),
            bg=C["surface"], fg=C["text0"]
        ).pack(side=tk.LEFT)

        self.file_count_label = tk.Label(
            list_toolbar, text="0 个文件",
            font=("Microsoft YaHei UI", int(9 * dp)),
            bg=C["surface"], fg=C["text2"]
        )
        self.file_count_label.pack(side=tk.LEFT, padx=(int(8 * dp), 0))

        btn_grp = tk.Frame(list_toolbar, bg=C["surface"])
        btn_grp.pack(side=tk.RIGHT)

        self._make_chip_btn(
            btn_grp, "  + 添加文件", C["brand"], C["brand_hover"],
            self._add_files
        ).pack(side=tk.LEFT, padx=(0, int(6 * dp)))

        self._make_chip_btn(
            btn_grp, "  × 清空", C["text3"], C["danger"],
            self._clear_files
        ).pack(side=tk.LEFT)

        list_body = tk.Frame(
            list_section, bg=C["border"],
            highlightthickness=0
        )
        list_body.pack(fill=tk.BOTH, expand=True)

        self.file_listbox = tk.Listbox(
            list_body,
            bg=C["white"],
            fg=C["text0"],
            font=("Consolas", int(9 * dp)),
            selectbackground=C["brand_soft"],
            selectforeground=C["text0"],
            activestyle="none",
            relief="flat",
            highlightthickness=0,
            bd=0,
            exportselection=False,
        )
        self.file_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.file_listbox.bind("<Delete>", lambda e: self._remove_selected())
        self.file_listbox.bind("<Button-3>", self._on_listbox_right_click)

        list_sb = tk.Scrollbar(list_body, orient=tk.VERTICAL, width=int(10 * dp))
        list_sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.file_listbox.config(yscrollcommand=list_sb.set)
        list_sb.config(command=self.file_listbox.yview)

        hint_label = tk.Label(
            list_section,
            text="Tip: 点击「添加文件」或按 Ctrl+V 粘贴路径 (支持 .pdf / .docx / .doc)",
            font=("Microsoft YaHei UI", int(8 * dp)),
            bg=C["surface"], fg=C["text3"],
            anchor=tk.W
        )
        hint_label.pack(anchor=tk.W, pady=(int(6 * dp), 0))

        sep2 = tk.Canvas(
            card_inner, bg=C["border"], height=1,
            highlightthickness=0
        )
        sep2.pack(fill=tk.X, padx=int(24 * dp))

        out_section = tk.Frame(card_inner, bg=C["surface"])
        out_section.pack(fill=tk.X, padx=int(24 * dp), pady=int(14 * dp))

        tk.Label(
            out_section, text="输出目录",
            font=("Microsoft YaHei UI", int(11 * dp), "bold"),
            bg=C["surface"], fg=C["text0"]
        ).pack(side=tk.LEFT, padx=(0, int(10 * dp)))

        out_entry_frame = tk.Frame(
            out_section, bg=C["border"],
            highlightthickness=0
        )
        out_entry_frame.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, int(8 * dp)))

        output_entry = tk.Entry(
            out_entry_frame, textvariable=self.output_dir,
            font=("Consolas", int(9 * dp)), relief="flat", bd=0,
            bg=C["white"], fg=C["text0"],
            insertbackground=C["brand"],
            insertwidth=2,
        )
        output_entry.pack(fill=tk.X, expand=True, padx=1, pady=1)
        output_entry.bind("<FocusIn>",
                          lambda e: out_entry_frame.configure(bg=C["border_focus"]))
        output_entry.bind("<FocusOut>",
                          lambda e: out_entry_frame.configure(bg=C["border"]))

        self._make_chip_btn(
            out_section, "浏览...", C["brand"], C["brand_hover"],
            self._browse_output_dir
        ).pack(side=tk.LEFT)

        self._build_bottom_panel()

    def _build_bottom_panel(self):
        C = self.colors
        dp = self._dp

        bottom = tk.Frame(self.root, bg=C["bg0"])
        bottom.pack(fill=tk.BOTH, expand=True, padx=int(20 * dp), pady=(0, int(12 * dp)))

        progress_card = tk.Frame(
            bottom, bg=C["surface"],
            highlightthickness=0
        )
        progress_card.pack(fill=tk.X, pady=(0, int(8 * dp)))

        progress_card_inner = tk.Frame(
            progress_card, bg=C["border"],
            highlightthickness=0
        )
        progress_card_inner.pack(fill=tk.X, padx=0, pady=0)

        progress_inner = tk.Frame(
            progress_card_inner, bg=C["surface"],
            highlightthickness=0
        )
        progress_inner.pack(fill=tk.X, padx=1, pady=1)

        progress_top = tk.Frame(progress_inner, bg=C["surface"])
        progress_top.pack(fill=tk.X, padx=int(18 * dp), pady=(int(14 * dp), int(8 * dp)))

        self.progress_label = tk.Label(
            progress_top,
            text="  就绪 — 添加文件后开始转换",
            font=("Microsoft YaHei UI", int(10 * dp)),
            bg=C["surface"], fg=C["text2"],
            anchor=tk.W
        )
        self.progress_label.pack(fill=tk.X)

        bar_frame = tk.Frame(progress_inner, bg=C["surface"])
        bar_frame.pack(fill=tk.X, padx=int(18 * dp), pady=(0, int(8 * dp)))

        self._progress_canvas = tk.Canvas(
            bar_frame,
            bg=C["bg2"], height=int(8 * dp),
            highlightthickness=0
        )
        self._progress_canvas.pack(fill=tk.X)
        self._progress_rect = None
        self._progress_val = 0
        self._draw_progress(0)

        btn_row = tk.Frame(progress_inner, bg=C["surface"])
        btn_row.pack(fill=tk.X, padx=int(18 * dp), pady=(int(4 * dp), int(14 * dp)))

        self.convert_btn = tk.Button(
            btn_row,
            text="  开始转换",
            font=("Microsoft YaHei UI", int(11 * dp), "bold"),
            bg=C["brand"], fg=C["white"],
            relief="flat", cursor="hand2", bd=0,
            padx=int(24 * dp), pady=int(10 * dp),
            activebackground=C["brand_hover"],
            activeforeground=C["white"],
            command=self._start_conversion,
        )
        self.convert_btn.pack(side=tk.LEFT)
        self._bind_hover(self.convert_btn, C["brand"], C["brand_hover"])
        self._btn_original_color = C["brand"]
        self._btn_original_text = "  开始转换"

        self.cancel_btn = tk.Button(
            btn_row,
            text="  取消任务",
            font=("Microsoft YaHei UI", int(10 * dp), "bold"),
            bg=C["bg2"], fg=C["text2"],
            relief="flat", cursor="hand2", bd=0,
            padx=int(20 * dp), pady=int(10 * dp),
            state=tk.DISABLED,
            activebackground=C["danger"],
            activeforeground=C["white"],
            command=self._cancel_conversion,
        )
        self.cancel_btn.pack(side=tk.LEFT, padx=(int(10 * dp), 0))
        self._bind_hover(self.cancel_btn, C["bg2"], C["danger"],
                         normal_fg=C["text2"], hover_fg=C["white"])

        log_card = tk.Frame(
            bottom, bg=C["log_bg"],
            highlightthickness=0
        )
        log_card.pack(fill=tk.BOTH, expand=True)

        log_header = tk.Frame(log_card, bg=C["log_bg"])
        log_header.pack(fill=tk.X, padx=int(14 * dp), pady=(int(8 * dp), int(4 * dp)))

        tk.Label(
            log_header, text="▸ 转换日志",
            font=("Consolas", int(10 * dp), "bold"),
            bg=C["log_bg"], fg=C["log_accent"]
        ).pack(side=tk.LEFT)

        clear_lbl = tk.Label(
            log_header, text="clear",
            font=("Consolas", int(8 * dp)),
            bg=C["log_bg"], fg=C["text3"],
            cursor="hand2"
        )
        clear_lbl.pack(side=tk.RIGHT)
        clear_lbl.bind("<Button-1>", lambda e: self._clear_log())
        self._bind_hover(clear_lbl, C["log_bg"], C["log_bg"],
                        normal_fg=C["text3"], hover_fg=C["danger"])

        log_body = tk.Frame(log_card, bg=C["log_bg"])
        log_body.pack(fill=tk.BOTH, expand=True, padx=int(10 * dp), pady=(0, int(10 * dp)))

        self.log_text = tk.Text(
            log_body,
            bg=C["log_bg"],
            fg=C["log_text"],
            font=("Consolas", int(9 * dp)),
            wrap=tk.WORD,
            relief="flat",
            highlightthickness=0,
            state=tk.DISABLED,
            height=6,
            insertbackground=C["log_accent"],
            padx=int(6 * dp), pady=int(4 * dp),
        )
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        log_sb = tk.Scrollbar(log_body, orient=tk.VERTICAL, width=int(10 * dp))
        log_sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_text.config(yscrollcommand=log_sb.set)
        log_sb.config(command=self.log_text.yview)

    def _build_header(self):
        C = self.colors
        dp = self._dp

        header = tk.Frame(self.root, bg=C["brand"], height=int(72 * dp))
        header.pack(fill=tk.X)
        header.pack_propagate(False)

        inner = tk.Frame(header, bg=C["brand"])
        inner.pack(expand=True)

        tk.Label(
            inner,
            text="PDF ",
            font=("Microsoft YaHei UI", int(18 * dp), "bold"),
            fg=C["white"], bg=C["brand"]
        ).pack(side=tk.LEFT)

        icon_frame = tk.Frame(inner, bg=C["white"], width=int(28 * dp), height=int(28 * dp))
        icon_frame.pack_propagate(False)
        icon_frame.pack(side=tk.LEFT, padx=int(4 * dp))
        tk.Label(
            icon_frame,
            text="⟷",
            font=("Microsoft YaHei UI", int(14 * dp), "bold"),
            fg=C["brand"], bg=C["white"]
        ).pack(expand=True)

        tk.Label(
            inner,
            text=" Word",
            font=("Microsoft YaHei UI", int(18 * dp), "bold"),
            fg=C["white"], bg=C["brand"]
        ).pack(side=tk.LEFT)

        tk.Label(
            inner,
            text="  智能格式转换工具",
            font=("Microsoft YaHei UI", int(10 * dp)),
            fg="#c7d2fe", bg=C["brand"]
        ).pack(side=tk.LEFT, pady=(int(10 * dp), 0))

    def _make_chip_btn(self, parent, text, bg_color, hover_color, command):
        C = self.colors
        dp = self._dp

        outer = tk.Frame(
            parent, bg=bg_color,
            highlightthickness=0
        )

        inner = tk.Frame(outer, bg=bg_color)
        inner.pack(padx=1, pady=1)

        btn = tk.Button(
            inner, text=text,
            font=("Microsoft YaHei UI", int(9 * dp)),
            bg=bg_color, fg=C["white"],
            relief="flat", cursor="hand2", bd=0,
            padx=int(12 * dp), pady=int(5 * dp),
            activebackground=hover_color,
            activeforeground=C["white"],
            command=command,
        )
        btn.pack()

        self._bind_hover(btn, bg_color, hover_color)
        self._bind_hover_outer(outer, bg_color, hover_color)

        return outer

    def _bind_hover(self, widget, normal_bg, hover_bg,
                    normal_fg=None, hover_fg=None):
        C = self.colors
        orig_bg = normal_bg
        orig_fg = normal_fg or C["white"]

        def on_enter(e):
            widget.configure(bg=hover_bg)
            if hover_fg:
                widget.configure(fg=hover_fg)

        def on_leave(e):
            if widget.cget("state") != "disabled":
                widget.configure(bg=orig_bg)
                widget.configure(fg=orig_fg)

        widget.bind("<Enter>", on_enter, add="+")
        widget.bind("<Leave>", on_leave, add="+")

    def _bind_hover_outer(self, outer, normal_bg, hover_bg):
        def on_enter(e):
            outer.configure(bg=hover_bg)

        def on_leave(e):
            outer.configure(bg=normal_bg)

        outer.bind("<Enter>", on_enter, add="+")
        outer.bind("<Leave>", on_leave, add="+")

    def _bind_radio_hover(self, rb, container, C):
        normal_bg = C["bg2"]

        def on_enter(e):
            if self.conversion_type.get() != rb.cget("value"):
                rb.configure(bg=normal_bg)

        def on_leave(e):
            if self.conversion_type.get() != rb.cget("value"):
                rb.configure(bg=C["surface"])

        rb.bind("<Enter>", on_enter, add="+")
        rb.bind("<Leave>", on_leave, add="+")

    def _bind_radio_select(self, rb, C):
        def on_select():
            for child in rb.master.winfo_children():
                if isinstance(child, tk.Radiobutton):
                    if self.conversion_type.get() == child.cget("value"):
                        child.configure(bg=C["brand_soft"], fg=C["brand"])
                    else:
                        child.configure(bg=C["surface"], fg=C["text1"])
            rb.master.configure(bg=C["surface"])

        self.conversion_type.trace_add("write", lambda *a: on_select())

    def _draw_progress(self, percent):
        C = self.colors
        dp = self._dp
        canvas = self._progress_canvas
        canvas.delete("progress")
        w = canvas.winfo_width()
        if w < 10:
            w = 600

        h = int(8 * dp)

        canvas.create_rectangle(
            0, 0, w, h,
            fill=C["bg2"], outline="", tags="track"
        )

        fill_w = max(0, w * percent / 100.0)
        if fill_w > 0:
            canvas.create_rectangle(
                0, 0, fill_w, h,
                fill=C["brand"], outline="", tags="progress"
            )

        self._progress_val = percent

    def _animate_progress(self, target):
        current = self._progress_val
        if abs(current - target) < 0.5:
            self._draw_progress(target)
            return

        next_val = current + (target - current) * 0.3
        self._draw_progress(next_val)
        self.root.after(16, lambda: self._animate_progress(target))

    def _update_progress_smooth(self, percent):
        self._animate_progress(percent)

    def _listbox_single_click(self, event):
        pass

    def _on_listbox_right_click(self, event):
        try:
            idx = self.file_listbox.nearest(event.y)
            if 0 <= idx < len(self.file_list):
                self.file_listbox.selection_clear(0, tk.END)
                self.file_listbox.selection_set(idx)
                menu = tk.Menu(self.root, tearoff=0,
                              bg=self.colors["surface"],
                              fg=self.colors["text0"],
                              activebackground=self.colors["brand_soft"],
                              activeforeground=self.colors["text0"],
                              font=("Microsoft YaHei UI", int(9 * self._dp)))
                menu.add_command(label="  移除选中文件    Del",
                                command=self._remove_selected)
                menu.add_command(label="  清空全部文件",
                                command=self._clear_files)
                menu.post(event.x_root, event.y_root)
        except Exception:
            pass

    def _add_files(self):
        if self.conversion_type.get() == "pdf2word":
            filetypes = [("PDF 文件", "*.pdf"), ("所有文件", "*.*")]
        else:
            filetypes = [("Word 文件", "*.docx;*.doc"), ("所有文件", "*.*")]

        files = filedialog.askopenfilenames(
            title="选择要转换的文件",
            filetypes=filetypes,
        )

        if files:
            added = 0
            for f in files:
                if f not in self.file_list:
                    self.file_list.append(f)
                    icon = "  " if f.lower().endswith(".pdf") else "  "
                    self.file_listbox.insert(
                        tk.END,
                        f"{icon}{os.path.basename(f)}\n     {f}"
                    )
                    added += 1
            self._update_file_count()
            self._log(f"  已添加 {added} 个文件")

    def _paste_files(self):
        try:
            clip = self.root.clipboard_get()
            paths = []
            for line in clip.strip().splitlines():
                line = line.strip().strip('"')
                if os.path.isfile(line):
                    paths.append(line)
            if paths:
                added = 0
                for f in paths:
                    if f not in self.file_list:
                        self.file_list.append(f)
                        icon = "  " if f.lower().endswith(".pdf") else "  "
                        self.file_listbox.insert(
                            tk.END,
                            f"{icon}{os.path.basename(f)}\n     {f}"
                        )
                        added += 1
                self._update_file_count()
                self._log(f"  已粘贴添加 {added} 个文件")
        except Exception:
            self._log("  ⚠ 无法从剪贴板读取文件路径")

    def _remove_selected(self):
        selected = self.file_listbox.curselection()
        if not selected:
            return
        for idx in reversed(selected):
            del self.file_list[idx]
            self.file_listbox.delete(idx)
        self._update_file_count()

    def _clear_files(self):
        self.file_list.clear()
        self.file_listbox.delete(0, tk.END)
        self._update_file_count()
        self._log("  已清空文件列表")

    def _update_file_count(self):
        count = len(self.file_list)
        self.file_count_label.config(
            text=f"  ·  {count} 个文件"
            if count > 0 else "0 个文件"
        )

    def _browse_output_dir(self):
        directory = filedialog.askdirectory(
            title="选择输出目录",
            initialdir=self.output_dir.get(),
        )
        if directory:
            self.output_dir.set(directory)
            self._log(f"  输出目录: {directory}")

    def _start_conversion(self):
        if not self.file_list:
            messagebox.showwarning("提示", "请先添加要转换的文件。")
            return

        output_dir = self.output_dir.get()
        if not os.path.exists(output_dir):
            try:
                os.makedirs(output_dir, exist_ok=True)
            except Exception as e:
                messagebox.showerror("错误", f"无法创建输出目录:\n{e}")
                return
        if not os.access(output_dir, os.W_OK):
            messagebox.showerror(
                "错误",
                f"输出目录不可写:\n{output_dir}\n请选择一个有写入权限的目录。"
            )
            return

        self._set_ui_state(converting=True)
        self._draw_progress(0)
        self._clear_log()

        conv_type = self.conversion_type.get()
        type_name = "PDF  Word" if conv_type == "pdf2word" else "Word  PDF"
        self._log(f"▸ 开始批量转换 ({type_name})，共 {len(self.file_list)} 个文件")
        self._log(f"  输出目录: {output_dir}")
        self._log("─" * 50)

        self.batch_converter = BatchConverter(progress_callback=self._on_progress)

        self.conversion_thread = threading.Thread(
            target=self._run_conversion,
            args=(self.file_list.copy(), output_dir, conv_type),
            daemon=True,
        )
        self.conversion_thread.start()

        self._poll_thread()

    def _run_conversion(self, file_list, output_dir, conv_type):
        try:
            successes, failures = self.batch_converter.convert_batch(
                file_list, output_dir, conv_type
            )
            self.root.after(
                0, lambda: self._on_conversion_done(successes, failures)
            )
        except Exception as e:
            self.root.after(0, lambda: self._on_conversion_error(str(e)))

    def _on_progress(self, percent, message):
        self.root.after(0, lambda: self._update_progress_ui(percent, message))

    def _update_progress_ui(self, percent, message):
        self._update_progress_smooth(percent)
        self.progress_label.config(text=f"  {message}")

        short_msg = message[:60] + ("..." if len(message) > 60 else "")
        self._log(f"  [{int(percent):3d}%] {short_msg}")

    def _poll_thread(self):
        if self.conversion_thread and self.conversion_thread.is_alive():
            self.root.after(100, self._poll_thread)

    def _on_conversion_done(self, successes, failures):
        self._set_ui_state(converting=False)
        self.conversion_thread = None

        self._log("─" * 50)
        self._log(f"✓ 转换完成:  成功 {len(successes)}  ·  失败 {len(failures)}")

        if failures:
            for filepath, error in failures[:5]:
                self._log(f"  ✗ {os.path.basename(filepath)}: {error[:100]}")

        if self.batch_converter:
            metrics = self.batch_converter.get_metrics()
            if metrics and "details" in metrics:
                self._log("─" * 50)
                self._log("  资源统计:")
                for d in metrics["details"]:
                    self._log(
                        f"    {d.get('file', '?')}: "
                        f"耗时 {d.get('duration_sec', 0):.1f}s  "
                        f"内存峰值 {d.get('peak_memory_mb', 0):.0f}MB  "
                        f"CPU {d.get('avg_cpu_percent', 0):.1f}%"
                    )
                self._log(
                    f"  汇总: {metrics.get('total_conversions', 0)}个任务  "
                    f"平均耗时 {metrics.get('avg_duration_sec', 0):.1f}s  "
                    f"最大内存 {metrics.get('max_peak_memory_mb', 0):.0f}MB"
                )

            stats = self.batch_converter.get_stats()
            cache_stats = stats.get("disk_io", {}).get("cache", {}) if stats else {}
            if cache_stats.get("cache_entries", 0) > 0:
                self._log(
                    f"  缓存: {cache_stats.get('hit_count', 0)}次命中  "
                    f"命中率 {cache_stats.get('hit_rate', 'N/A')}"
                )

            self.batch_converter.cleanup()
            self.batch_converter = None

        conv_type = self.conversion_type.get()
        type_name = "PDF  Word" if conv_type == "pdf2word" else "Word  PDF"

        result_msg = (
            f"{type_name} 转换完成\n\n"
            f"成功 {len(successes)} 个\n"
            f"失败 {len(failures)} 个"
        )
        if failures:
            result_msg += (
                f"\n\n首个失败:\n"
                f"{os.path.basename(failures[0][0])}: {failures[0][1][:200]}"
            )

        if failures and not successes:
            messagebox.showerror("转换失败", result_msg)
        else:
            messagebox.showinfo("转换完成", result_msg)

    def _on_conversion_error(self, error_msg):
        self._set_ui_state(converting=False)
        self.conversion_thread = None
        self._log(f"✗ 转换出错: {error_msg}")
        messagebox.showerror("转换错误", f"转换过程发生错误:\n{error_msg}")

    def _cancel_conversion(self):
        if self.batch_converter:
            self.batch_converter.cancel()
            self._log("  ⏹ 正在取消转换...")
            self.cancel_btn.config(state=tk.DISABLED)

    def _set_ui_state(self, converting):
        C = self.colors

        if converting:
            self.convert_btn.config(
                state=tk.DISABLED, bg=C["text3"], text="  ⏳ 转换中..."
            )
            self._btn_original_color = C["brand"]
            self.cancel_btn.config(
                state=tk.NORMAL, bg=C["danger"], fg=C["white"]
            )
            self._bind_hover(self.cancel_btn, C["danger"], C["danger_hover"])
            self.progress_label.config(text="  准备中...")
            self._draw_progress(0)
        else:
            self.convert_btn.config(
                state=tk.NORMAL, bg=C["brand"], text="  开始转换"
            )
            self._bind_hover(self.convert_btn, C["brand"], C["brand_hover"])
            self.cancel_btn.config(
                state=tk.DISABLED, bg=C["bg2"], fg=C["text2"]
            )
            self._bind_hover(self.cancel_btn, C["bg2"], C["danger"],
                            normal_fg=C["text2"], hover_fg=C["white"])
            if self._progress_val >= 99:
                self.progress_label.config(text="  ✓ 转换完成")
            else:
                self.progress_label.config(
                    text="  就绪 — 添加文件后开始转换"
                )
            self._draw_progress(100 if self._progress_val >= 99 else 0)

    def _log(self, message):
        self.log_text.config(state=tk.NORMAL)
        timestamp = ""
        self.log_text.insert(tk.END, f"{timestamp}{message}\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)

    def _clear_log(self):
        self.log_text.config(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        self.log_text.config(state=tk.DISABLED)

    def _on_close(self):
        if self.conversion_thread and self.conversion_thread.is_alive():
            if messagebox.askyesno(
                "确认", "转换正在进行中，确定要退出吗？"
            ):
                if self.batch_converter:
                    self.batch_converter.cancel()
                self.root.destroy()
        else:
            self.root.destroy()

    def run(self):
        self.root.mainloop()
