import os
import sys
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path

from converter import BatchConverter, ConversionError


class PDFWordConverterApp:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("PDF ⇄ Word 格式转换工具 v1.0")
        self.root.geometry("820x640")
        self.root.minsize(680, 520)

        self._setup_icon()
        self._apply_theme()

        self.batch_converter: BatchConverter = None
        self.conversion_thread = None
        self.file_list: list = []
        self.output_dir = tk.StringVar(value=os.path.join(os.path.expanduser("~"), "Documents"))
        self.conversion_type = tk.StringVar(value="pdf2word")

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
        preferred = ["vista", "winnative", "clam", "alt", "default"]
        for t in preferred:
            if t in available:
                style.theme_use(t)
                break

        self.colors = {
            "bg": "#f0f2f5",
            "card": "#ffffff",
            "primary": "#2563eb",
            "primary_hover": "#1d4ed8",
            "success": "#16a34a",
            "danger": "#dc2626",
            "text": "#1e293b",
            "text_secondary": "#64748b",
            "border": "#e2e8f0",
            "log_bg": "#1e293b",
            "log_text": "#e2e8f0",
        }

        self.root.configure(bg=self.colors["bg"])

        style.configure("Card.TFrame", background=self.colors["card"], relief="flat")
        style.configure("Header.TLabel",
                        background=self.colors["primary"],
                        foreground="white",
                        font=("Microsoft YaHei UI", 18, "bold"))
        style.configure("SubHeader.TLabel",
                        background=self.colors["card"],
                        foreground=self.colors["text"],
                        font=("Microsoft YaHei UI", 10))
        style.configure("Primary.TButton",
                        font=("Microsoft YaHei UI", 10, "bold"),
                        padding=(20, 8))
        style.configure("Secondary.TButton",
                        font=("Microsoft YaHei UI", 9),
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

    def _build_ui(self):
        self._build_header()
        self._build_main_content()
        self._build_bottom_panel()

    def _build_header(self):
        header = tk.Frame(self.root, bg=self.colors["primary"], height=70)
        header.pack(fill=tk.X)
        header.pack_propagate(False)

        inner = tk.Frame(header, bg=self.colors["primary"])
        inner.pack(expand=True)

        tk.Label(
            inner, text="PDF ⇄ Word",
            font=("Microsoft YaHei UI", 20, "bold"),
            fg="white", bg=self.colors["primary"]
        ).pack(side=tk.LEFT, padx=(0, 10))

        tk.Label(
            inner, text="双向格式转换工具",
            font=("Microsoft YaHei UI", 11),
            fg="#bfdbfe", bg=self.colors["primary"]
        ).pack(side=tk.LEFT, pady=(6, 0))

    def _build_main_content(self):
        main = ttk.Frame(self.root, style="Card.TFrame")
        main.pack(fill=tk.BOTH, expand=True, padx=16, pady=(16, 8))

        top_row = tk.Frame(main, bg=self.colors["card"])
        top_row.pack(fill=tk.X, padx=16, pady=(16, 8))

        tk.Label(
            top_row, text="转换模式:",
            font=("Microsoft YaHei UI", 10, "bold"),
            bg=self.colors["card"], fg=self.colors["text"]
        ).pack(side=tk.LEFT, padx=(0, 12))

        self._create_radio_btn(top_row, "PDF → Word (.docx)", "pdf2word").pack(side=tk.LEFT, padx=(0, 20))
        self._create_radio_btn(top_row, "Word → PDF", "word2pdf").pack(side=tk.LEFT)

        tk.Frame(main, bg=self.colors["border"], height=1).pack(fill=tk.X, padx=16)

        list_frame = tk.Frame(main, bg=self.colors["card"])
        list_frame.pack(fill=tk.BOTH, expand=True, padx=16, pady=8)

        list_header = tk.Frame(list_frame, bg=self.colors["card"])
        list_header.pack(fill=tk.X, pady=(0, 6))

        tk.Label(
            list_header, text="文件列表",
            font=("Microsoft YaHei UI", 10, "bold"),
            bg=self.colors["card"], fg=self.colors["text"]
        ).pack(side=tk.LEFT)

        self.file_count_label = tk.Label(
            list_header, text="(0 个文件)",
            font=("Microsoft YaHei UI", 9),
            bg=self.colors["card"], fg=self.colors["text_secondary"]
        )
        self.file_count_label.pack(side=tk.LEFT, padx=(6, 0))

        btn_frame = tk.Frame(list_header, bg=self.colors["card"])
        btn_frame.pack(side=tk.RIGHT)

        add_btn = tk.Button(
            btn_frame, text="＋ 添加文件", bg=self.colors["primary"], fg="white",
            font=("Microsoft YaHei UI", 9), relief="flat", cursor="hand2",
            padx=14, pady=4, activebackground=self.colors["primary_hover"],
            activeforeground="white", command=self._add_files
        )
        add_btn.pack(side=tk.LEFT, padx=(0, 6))

        clear_btn = tk.Button(
            btn_frame, text="✕ 清空列表", bg=self.colors["danger"], fg="white",
            font=("Microsoft YaHei UI", 9), relief="flat", cursor="hand2",
            padx=14, pady=4, activebackground="#b91c1c",
            activeforeground="white", command=self._clear_files
        )
        clear_btn.pack(side=tk.LEFT)

        list_container = tk.Frame(list_frame, bg=self.colors["border"])
        list_container.pack(fill=tk.BOTH, expand=True)

        self.file_listbox = tk.Listbox(
            list_container,
            bg="white",
            fg=self.colors["text"],
            font=("Consolas", 9),
            selectbackground=self.colors["primary"],
            selectforeground="white",
            activestyle="none",
            relief="flat",
            highlightthickness=0,
            bd=1,
        )
        self.file_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        list_scrollbar = tk.Scrollbar(list_container, orient=tk.VERTICAL)
        list_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.file_listbox.config(yscrollcommand=list_scrollbar.set)
        list_scrollbar.config(command=self.file_listbox.yview)

        self.file_listbox.bind("<Delete>", lambda e: self._remove_selected())

        drop_hint = tk.Label(
            list_frame,
            text="提示：点击「添加文件」选择文件，或按 Ctrl+V 从剪贴板粘贴文件路径（支持 .pdf / .docx / .doc）",
            font=("Microsoft YaHei UI", 8),
            bg=self.colors["card"], fg=self.colors["text_secondary"]
        )
        drop_hint.pack(anchor=tk.W, pady=(4, 0))

        output_frame = tk.Frame(main, bg=self.colors["card"])
        output_frame.pack(fill=tk.X, padx=16, pady=(4, 12))

        tk.Label(
            output_frame, text="输出目录:",
            font=("Microsoft YaHei UI", 10, "bold"),
            bg=self.colors["card"], fg=self.colors["text"]
        ).pack(side=tk.LEFT, padx=(0, 8))

        output_entry = tk.Entry(
            output_frame, textvariable=self.output_dir,
            font=("Consolas", 9), relief="solid", bd=1,
            bg="white", fg=self.colors["text"]
        )
        output_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))

        browse_btn = tk.Button(
            output_frame, text="浏览...", bg=self.colors["primary"], fg="white",
            font=("Microsoft YaHei UI", 9), relief="flat", cursor="hand2",
            padx=14, pady=3, activebackground=self.colors["primary_hover"],
            activeforeground="white", command=self._browse_output_dir
        )
        browse_btn.pack(side=tk.LEFT)

    def _build_bottom_panel(self):
        bottom = tk.Frame(self.root, bg=self.colors["bg"])
        bottom.pack(fill=tk.X, padx=16, pady=(0, 8))

        progress_frame = tk.Frame(bottom, bg=self.colors["card"], highlightbackground=self.colors["border"], highlightthickness=1)
        progress_frame.pack(fill=tk.X, pady=(0, 8))

        progress_inner = tk.Frame(progress_frame, bg=self.colors["card"])
        progress_inner.pack(fill=tk.X, padx=14, pady=(10, 6))

        self.progress_label = tk.Label(
            progress_inner, text="就绪 - 请添加文件并开始转换",
            font=("Microsoft YaHei UI", 9),
            bg=self.colors["card"], fg=self.colors["text_secondary"],
            anchor=tk.W
        )
        self.progress_label.pack(fill=tk.X)

        self.progress_bar = ttk.Progressbar(
            progress_inner, mode="determinate", length=400
        )
        self.progress_bar.pack(fill=tk.X, pady=(6, 0))

        btn_row = tk.Frame(progress_frame, bg=self.colors["card"])
        btn_row.pack(fill=tk.X, padx=14, pady=(4, 10))

        self.convert_btn = tk.Button(
            btn_row, text="▶ 开始转换", bg=self.colors["success"], fg="white",
            font=("Microsoft YaHei UI", 11, "bold"), relief="flat", cursor="hand2",
            padx=28, pady=8, activebackground="#15803d",
            activeforeground="white", command=self._start_conversion
        )
        self.convert_btn.pack(side=tk.LEFT)

        self.cancel_btn = tk.Button(
            btn_row, text="■ 取消", bg="#9ca3af", fg="white",
            font=("Microsoft YaHei UI", 10, "bold"), relief="flat", cursor="hand2",
            padx=20, pady=8, state=tk.DISABLED,
            activebackground="#6b7280", activeforeground="white",
            command=self._cancel_conversion
        )
        self.cancel_btn.pack(side=tk.LEFT, padx=(8, 0))

        log_frame = tk.Frame(bottom, bg=self.colors["log_bg"], highlightbackground=self.colors["border"], highlightthickness=1)
        log_frame.pack(fill=tk.BOTH, expand=True)

        log_header = tk.Frame(log_frame, bg=self.colors["log_bg"])
        log_header.pack(fill=tk.X, padx=10, pady=(6, 2))

        tk.Label(
            log_header, text="转换日志",
            font=("Microsoft YaHei UI", 9, "bold"),
            bg=self.colors["log_bg"], fg="#94a3b8"
        ).pack(side=tk.LEFT)

        clear_log_btn = tk.Label(
            log_header, text="清空",
            font=("Microsoft YaHei UI", 8),
            bg=self.colors["log_bg"], fg="#64748b",
            cursor="hand2"
        )
        clear_log_btn.pack(side=tk.RIGHT)
        clear_log_btn.bind("<Button-1>", lambda e: self._clear_log())

        log_text_frame = tk.Frame(log_frame, bg=self.colors["log_bg"])
        log_text_frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 8))

        self.log_text = tk.Text(
            log_text_frame,
            bg=self.colors["log_bg"],
            fg=self.colors["log_text"],
            font=("Consolas", 8),
            wrap=tk.WORD,
            relief="flat",
            highlightthickness=0,
            state=tk.DISABLED,
            height=6,
        )
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        log_scrollbar = tk.Scrollbar(log_text_frame, orient=tk.VERTICAL)
        log_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_text.config(yscrollcommand=log_scrollbar.set)
        log_scrollbar.config(command=self.log_text.yview)

    def _create_radio_btn(self, parent, text, value):
        f = tk.Frame(parent, bg=self.colors["card"])
        rb = tk.Radiobutton(
            f, text=text, variable=self.conversion_type, value=value,
            font=("Microsoft YaHei UI", 10),
            bg=self.colors["card"], fg=self.colors["text"],
            activebackground=self.colors["card"],
            activeforeground=self.colors["primary"],
            selectcolor=self.colors["card"],
            cursor="hand2"
        )
        rb.pack(side=tk.LEFT)
        return f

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
                    self.file_listbox.insert(tk.END, f"  {os.path.basename(f)}  —  {f}")
                    added += 1
            self._update_file_count()
            self._log(f"已添加 {added} 个文件")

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
                        self.file_listbox.insert(tk.END, f"  {os.path.basename(f)}  —  {f}")
                        added += 1
                self._update_file_count()
                self._log(f"已粘贴添加 {added} 个文件")
        except Exception:
            self._log("无法从剪贴板读取文件路径")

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
        self._log("已清空文件列表")

    def _update_file_count(self):
        count = len(self.file_list)
        self.file_count_label.config(text=f"({count} 个文件)")

    def _browse_output_dir(self):
        directory = filedialog.askdirectory(
            title="选择输出目录",
            initialdir=self.output_dir.get(),
        )
        if directory:
            self.output_dir.set(directory)
            self._log(f"输出目录: {directory}")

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
            messagebox.showerror("错误", f"输出目录不可写:\n{output_dir}\n请选择一个有写入权限的目录。")
            return

        self._set_ui_state(converting=True)
        self.progress_bar["value"] = 0
        self._clear_log()

        conv_type = self.conversion_type.get()
        type_name = "PDF → Word" if conv_type == "pdf2word" else "Word → PDF"
        self._log(f"开始批量转换 ({type_name})，共 {len(self.file_list)} 个文件")
        self._log(f"输出目录: {output_dir}")
        self._log("-" * 60)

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
            self.root.after(0, lambda: self._on_conversion_done(successes, failures))
        except Exception as e:
            self.root.after(0, lambda: self._on_conversion_error(str(e)))

    def _on_progress(self, percent, message):
        self.root.after(0, lambda: self._update_progress(percent, message))

    def _update_progress(self, percent, message):
        self.progress_bar["value"] = percent
        self.progress_label.config(text=message)
        self._log(f"  [{percent:3d}%] {message}")

    def _poll_thread(self):
        if self.conversion_thread and self.conversion_thread.is_alive():
            self.root.after(100, self._poll_thread)

    def _on_conversion_done(self, successes, failures):
        self._set_ui_state(converting=False)
        self.conversion_thread = None

        self._log("-" * 60)
        self._log(f"✓ 转换完成: 成功 {len(successes)} 个, 失败 {len(failures)} 个")

        if failures:
            self._log("失败详情:")
            for filepath, error in failures:
                self._log(f"  ✗ {os.path.basename(filepath)}: {error[:120]}")

        if self.batch_converter:
            metrics = self.batch_converter.get_metrics()
            if metrics and "details" in metrics:
                self._log("-" * 60)
                self._log("资源使用统计:")
                for d in metrics["details"]:
                    self._log(
                        f"  {d.get('file', '?')}: "
                        f"耗时{d.get('duration_sec', 0):.1f}s, "
                        f"峰值内存{d.get('peak_memory_mb', 0):.0f}MB, "
                        f"平均CPU{d.get('avg_cpu_percent', 0):.1f}%"
                    )
                self._log(
                    f"  汇总: 总任务{metrics.get('total_conversions', 0)}, "
                    f"平均耗时{metrics.get('avg_duration_sec', 0):.1f}s, "
                    f"最大内存{metrics.get('max_peak_memory_mb', 0):.0f}MB"
                )

            stats = self.batch_converter.get_stats()
            if stats and stats.get("disk_io", {}).get("cache", {}).get("cache_entries", 0) > 0:
                cache_stats = stats["disk_io"]["cache"]
                self._log(f"  缓存: {cache_stats.get('hit_count', 0)}次命中 / "
                          f"命中率{cache_stats.get('hit_rate', 'N/A')}")

            if self.batch_converter:
                self.batch_converter.cleanup()

        conv_type = self.conversion_type.get()
        type_name = "PDF → Word" if conv_type == "pdf2word" else "Word → PDF"

        result_msg = f"{type_name} 转换完成\n\n成功: {len(successes)} 个\n失败: {len(failures)} 个"
        if failures:
            result_msg += f"\n\n首个失败:\n{os.path.basename(failures[0][0])}: {failures[0][1][:200]}"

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
            self._log("正在取消转换...")
            self.cancel_btn.config(state=tk.DISABLED)

    def _set_ui_state(self, converting):
        if converting:
            self.convert_btn.config(state=tk.DISABLED, bg="#9ca3af", text="⏳ 转换中...")
            self.cancel_btn.config(state=tk.NORMAL, bg=self.colors["danger"])
            self.progress_label.config(text="准备中...")
        else:
            self.convert_btn.config(state=tk.NORMAL, bg=self.colors["success"], text="▶ 开始转换")
            self.cancel_btn.config(state=tk.DISABLED, bg="#9ca3af")
            if self.progress_bar["value"] >= 100:
                self.progress_label.config(text="转换完成")
            else:
                self.progress_label.config(text="就绪 - 请添加文件并开始转换")

    def _log(self, message):
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)

    def _clear_log(self):
        self.log_text.config(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        self.log_text.config(state=tk.DISABLED)

    def _on_close(self):
        if self.conversion_thread and self.conversion_thread.is_alive():
            if messagebox.askyesno("确认", "转换正在进行中，确定要退出吗？"):
                if self.batch_converter:
                    self.batch_converter.cancel()
                self.root.destroy()
        else:
            self.root.destroy()

    def run(self):
        self.root.mainloop()
