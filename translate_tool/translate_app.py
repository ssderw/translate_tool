import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import os
import threading
import time

from docx_translator import translate_docx
from xlsx_translator import translate_xlsx


class TranslateApp:
    def __init__(self, root):
        self.root = root
        self.root.title("文档翻译工具 - DeepSeek Translate")
        self.root.geometry("620x460")
        self.root.resizable(True, True)
        self.root.configure(bg="#f0f0f0")

        self.file_path = None
        self.direction = tk.StringVar(value="zh2en")
        self.start_time = None
        self.timer_running = False

        self._build_ui()

    def _build_ui(self):
        # Title
        title = tk.Label(
            self.root,
            text="文档原地翻译工具",
            font=("Microsoft YaHei", 16, "bold"),
            bg="#f0f0f0",
            fg="#333333",
        )
        title.pack(pady=(20, 5))

        subtitle = tk.Label(
            self.root,
            text="支持 Word (.docx) 和 Excel (.xlsx) 文档 | 翻译后保持原格式不变",
            font=("Microsoft YaHei", 9),
            bg="#f0f0f0",
            fg="#666666",
        )
        subtitle.pack(pady=(0, 20))

        # File selection frame
        file_frame = tk.LabelFrame(
            self.root, text="选择文件", font=("Microsoft YaHei", 10),
            bg="#f0f0f0", fg="#333333", padx=15, pady=15
        )
        file_frame.pack(fill="x", padx=30, pady=(0, 15))

        self.file_label = tk.Label(
            file_frame,
            text="未选择文件",
            font=("Microsoft YaHei", 10),
            bg="#ffffff",
            fg="#999999",
            anchor="w",
            relief="sunken",
            padx=10,
            pady=5,
        )
        self.file_label.pack(side="left", fill="x", expand=True, padx=(0, 10))

        browse_btn = tk.Button(
            file_frame, text="浏览...",
            font=("Microsoft YaHei", 10),
            command=self._browse_file,
            bg="#4a90d9", fg="white",
            activebackground="#357abd",
            padx=15, pady=3,
            cursor="hand2",
        )
        browse_btn.pack(side="right")

        # Direction selection frame
        dir_frame = tk.LabelFrame(
            self.root, text="翻译方向", font=("Microsoft YaHei", 10),
            bg="#f0f0f0", fg="#333333", padx=15, pady=15
        )
        dir_frame.pack(fill="x", padx=30, pady=(0, 15))

        rb1 = tk.Radiobutton(
            dir_frame, text="中文 → 英文 (Chinese → English)",
            variable=self.direction, value="zh2en",
            font=("Microsoft YaHei", 10),
            bg="#f0f0f0", activebackground="#f0f0f0",
            cursor="hand2",
        )
        rb1.pack(side="left", padx=(0, 30))

        rb2 = tk.Radiobutton(
            dir_frame, text="英文 → 中文 (English → Chinese)",
            variable=self.direction, value="en2zh",
            font=("Microsoft YaHei", 10),
            bg="#f0f0f0", activebackground="#f0f0f0",
            cursor="hand2",
        )
        rb2.pack(side="left")

        # Translate button
        self.translate_btn = tk.Button(
            self.root, text="开始翻译",
            font=("Microsoft YaHei", 12, "bold"),
            command=self._start_translation,
            bg="#27ae60", fg="white",
            activebackground="#219a52",
            padx=30, pady=8,
            cursor="hand2",
        )
        self.translate_btn.pack(pady=(5, 15))

        # Progress frame
        progress_frame = tk.LabelFrame(
            self.root, text="进度", font=("Microsoft YaHei", 10),
            bg="#f0f0f0", fg="#333333", padx=15, pady=10
        )
        progress_frame.pack(fill="x", padx=30, pady=(0, 10))

        # Progress bar + percentage on same row
        bar_frame = tk.Frame(progress_frame, bg="#f0f0f0")
        bar_frame.pack(fill="x", pady=(0, 5))

        self.progress_bar = ttk.Progressbar(
            bar_frame, mode="determinate", length=380
        )
        self.progress_bar.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self.percent_label = tk.Label(
            bar_frame, text="0%",
            font=("Microsoft YaHei", 10, "bold"),
            bg="#f0f0f0", fg="#4a90d9",
            width=5, anchor="e",
        )
        self.percent_label.pack(side="right")

        # Status and time on same row
        info_frame = tk.Frame(progress_frame, bg="#f0f0f0")
        info_frame.pack(fill="x")

        self.status_label = tk.Label(
            info_frame, text="就绪",
            font=("Microsoft YaHei", 9),
            bg="#f0f0f0", fg="#666666",
            anchor="w",
        )
        self.status_label.pack(side="left", fill="x", expand=True)

        self.time_label = tk.Label(
            info_frame, text="",
            font=("Microsoft YaHei", 9),
            bg="#f0f0f0", fg="#999999",
            anchor="e",
        )
        self.time_label.pack(side="right")

        # Output info
        self.output_label = tk.Label(
            self.root, text="",
            font=("Microsoft YaHei", 9),
            bg="#f0f0f0", fg="#27ae60",
            cursor="hand2",
        )
        self.output_label.pack(pady=(0, 10))

    def _browse_file(self):
        filetypes = [
            ("支持的文档", "*.docx *.xlsx"),
            ("Word 文档", "*.docx"),
            ("Excel 文档", "*.xlsx"),
            ("所有文件", "*.*"),
        ]
        path = filedialog.askopenfilename(
            title="选择要翻译的文档",
            filetypes=filetypes,
        )
        if path:
            self.file_path = path
            self.file_label.config(text=f"  {os.path.basename(path)}", fg="#333333")
            self.output_label.config(text="")
        else:
            self.file_path = None
            self.file_label.config(text="未选择文件", fg="#999999")

    def _start_translation(self):
        if not self.file_path:
            messagebox.showwarning("提示", "请先选择要翻译的文件。")
            return

        if not os.path.exists(self.file_path):
            messagebox.showerror("错误", "文件不存在，请重新选择。")
            return

        ext = os.path.splitext(self.file_path)[1].lower()
        if ext not in (".docx", ".xlsx"):
            messagebox.showerror("错误", f"不支持的文件格式: {ext}\n请选择 .docx 或 .xlsx 文件。")
            return

        self.translate_btn.config(state="disabled", text="翻译中...")
        self.progress_bar["value"] = 0
        self.percent_label.config(text="0%")
        self.status_label.config(text="准备中...")
        self.time_label.config(text="已用时: 0分0秒")
        self.output_label.config(text="")

        # Start timer
        self.start_time = time.time()
        self.timer_running = True
        self._update_timer()

        # Run translation in background thread
        thread = threading.Thread(target=self._run_translation, daemon=True)
        thread.start()

    def _update_timer(self):
        if not self.timer_running:
            return
        elapsed = int(time.time() - self.start_time)
        mins = elapsed // 60
        secs = elapsed % 60
        self.time_label.config(text=f"已用时: {mins}分{secs}秒")
        self.root.after(1000, self._update_timer)

    def _run_translation(self):
        direction = self.direction.get()
        ext = os.path.splitext(self.file_path)[1].lower()

        try:
            if ext == ".docx":
                output_path = translate_docx(
                    self.file_path, direction,
                    progress_callback=self._on_progress
                )
            else:
                output_path = translate_xlsx(
                    self.file_path, direction,
                    progress_callback=self._on_progress
                )

            self.root.after(0, self._on_complete, output_path, None)
        except Exception as e:
            self.root.after(0, self._on_complete, None, str(e))

    def _on_progress(self, stage, current, total):
        stage_labels = {
            "collecting": "正在读取文档...",
            "translating": "正在翻译...",
            "verifying": "正在检查翻译质量...",
            "applying": "正在写入翻译结果...",
            "fixing_spacing": "正在修复单词间距...",
            "done": "翻译完成！",
        }
        label = stage_labels.get(stage, f"{stage}...")

        pct = int(current / total * 100) if total > 0 else 0

        def update():
            self.status_label.config(text=label)
            if total > 0:
                self.progress_bar["maximum"] = total
                self.progress_bar["value"] = current
                self.percent_label.config(text=f"{pct}%")
            elif stage == "done":
                self.progress_bar["value"] = self.progress_bar["maximum"]
                self.percent_label.config(text="100%")

        self.root.after(0, update)

    def _on_complete(self, output_path, error):
        self.timer_running = False
        self.translate_btn.config(state="normal", text="开始翻译")

        if error:
            messagebox.showerror("翻译失败", f"翻译过程中出现错误：\n\n{error}")
            self.status_label.config(text="翻译失败")
            self.time_label.config(text="")
            return

        elapsed = int(time.time() - self.start_time)
        mins = elapsed // 60
        secs = elapsed % 60
        self.status_label.config(text="翻译完成！")
        self.time_label.config(text=f"总耗时: {mins}分{secs}秒")

        dir_name = os.path.dirname(output_path)
        fname = os.path.basename(output_path)

        self.output_label.config(
            text=f"已保存：{fname}    点击打开所在文件夹",
            fg="#27ae60",
        )
        self.output_label.bind("<Button-1>", lambda e: os.startfile(dir_name))

        messagebox.showinfo(
            "翻译完成",
            f"文档翻译完成！\n\n总耗时: {mins}分{secs}秒\n\n保存位置：\n{output_path}"
        )


if __name__ == "__main__":
    root = tk.Tk()
    app = TranslateApp(root)
    root.mainloop()
