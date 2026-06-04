"""
VATLens - PDF增值税申报表信息提取工具
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import os
import subprocess
import sys
from datetime import date, timedelta

from extractor import process_multiple_pdfs
from excel_writer import save_to_excel


# ============================================================
# 颜色主题
# ============================================================
PRIMARY = '#4472C4'        # 主色 - 蓝
PRIMARY_DARK = '#2F5496'   # 深蓝
PRIMARY_LIGHT = '#8DB4E2'  # 浅蓝
ACCENT = '#ED7D31'         # 强调色 - 橙
BG_DARK = '#1E2A3A'        # 顶栏背景
BG_MAIN = '#F5F7FA'        # 主背景
BG_WHITE = '#FFFFFF'       # 卡片白
BG_INPUT = '#EEF1F6'       # 输入框背景
TEXT_WHITE = '#FFFFFF'
TEXT_DARK = '#2D3748'
TEXT_MUTED = '#718096'
BORDER = '#D2D6DC'
SUCCESS = '#38A169'
FONT_FAMILY = '微软雅黑'
FONT_MONO = 'Consolas'

# ============================================================
# 使用期限
# ============================================================
EXPIRY_DATE = date(2027, 5, 31)


def _check_expiry():
    """检查使用期限，返回 (可否使用, 提示消息)"""
    today = date.today()
    if today > EXPIRY_DATE:
        return False, "该工具已过期，无法使用"
    elif today >= EXPIRY_DATE - timedelta(days=7):
        days_left = (EXPIRY_DATE - today).days
        return True, f"该工具使用期限即将结束（剩余 {days_left} 天，截止 {EXPIRY_DATE.strftime('%Y-%m-%d')}）"
    return True, ""


class PDFTaxExtractorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("VATLens - PDF增值税申报表信息提取工具")
        self.root.geometry("820x680")
        self.root.minsize(720, 580)
        self.root.resizable(True, True)
        self.root.configure(bg=BG_MAIN)

        self.pdf_files = []
        self.is_processing = False

        # 检查使用期限
        can_use, msg = _check_expiry()
        if not can_use:
            self._show_expired(msg)
            return

        # 配置ttk样式
        self._setup_styles()
        self._create_widgets()

        # 即将过期提示
        if msg:
            self.root.after(500, lambda: messagebox.showwarning("使用期限提醒", msg))

    def _show_expired(self, msg):
        """显示过期对话框并退出"""
        self.root.withdraw()
        messagebox.showerror("工具已过期", msg)
        self.root.destroy()

    def _setup_styles(self):
        """配置ttk主题样式"""
        style = ttk.Style()
        style.theme_use('clam')

        # 全局默认
        style.configure('.', font=(FONT_FAMILY, 10), background=BG_MAIN,
                         foreground=TEXT_DARK, borderwidth=0)
        style.map('.', background=[('active', BG_MAIN)])

        # 主按钮
        style.configure('Primary.TButton', font=(FONT_FAMILY, 10, 'bold'),
                         background=PRIMARY, foreground=TEXT_WHITE,
                         padding=(20, 8), borderwidth=0, focuscolor='none')
        style.map('Primary.TButton',
                   background=[('active', PRIMARY_DARK), ('disabled', '#A0AEC0')],
                   foreground=[('disabled', TEXT_WHITE)])

        # 次要按钮
        style.configure('Secondary.TButton', font=(FONT_FAMILY, 9),
                         background=BG_WHITE, foreground=TEXT_DARK,
                         padding=(12, 6), borderwidth=1, focuscolor='none',
                         relief='flat')
        style.map('Secondary.TButton',
                   background=[('active', BG_INPUT), ('disabled', BG_INPUT)],
                   foreground=[('disabled', TEXT_MUTED)])

        # 强调按钮（橙色）
        style.configure('Accent.TButton', font=(FONT_FAMILY, 11, 'bold'),
                         background=ACCENT, foreground=TEXT_WHITE,
                         padding=(28, 10), borderwidth=0, focuscolor='none')
        style.map('Accent.TButton',
                   background=[('active', '#D4691A'), ('disabled', '#A0AEC0')],
                   foreground=[('disabled', TEXT_WHITE)])

        # 标签框
        style.configure('Card.TLabelframe', font=(FONT_FAMILY, 10, 'bold'),
                         background=BG_WHITE, foreground=PRIMARY_DARK,
                         borderwidth=1, relief='solid',
                         bordercolor=BORDER)
        style.configure('Card.TLabelframe.Label', font=(FONT_FAMILY, 10, 'bold'),
                         background=BG_WHITE, foreground=PRIMARY_DARK,
                         padding=(8, 2))

        # 进度条
        style.configure('Custom.Horizontal.TProgressbar',
                         troughcolor=BG_INPUT, background=PRIMARY,
                         borderwidth=0, thickness=8)

        # Entry
        style.configure('Custom.TEntry', fieldbackground=BG_INPUT,
                         foreground=TEXT_DARK, padding=(6, 4))

        # 标签
        style.configure('Muted.TLabel', font=(FONT_FAMILY, 9),
                         foreground=TEXT_MUTED, background=BG_WHITE)

    def _create_widgets(self):
        # === 顶栏 ===
        header = tk.Frame(self.root, bg=BG_DARK, height=64)
        header.pack(fill=tk.X)
        header.pack_propagate(False)

        tk.Label(header, text="VATLens", font=(FONT_FAMILY, 20, 'bold'),
                 fg=TEXT_WHITE, bg=BG_DARK).pack(side=tk.LEFT, padx=(24, 0), pady=10)
        tk.Label(header, text="PDF增值税申报表信息提取工具",
                 font=(FONT_FAMILY, 11), fg=PRIMARY_LIGHT, bg=BG_DARK
                 ).pack(side=tk.LEFT, padx=(12, 0), pady=10)
        tk.Label(header, text="v1.0", font=(FONT_FAMILY, 9),
                 fg='#5A7A9A', bg=BG_DARK).pack(side=tk.RIGHT, padx=24, pady=10)

        # === 内容区域 ===
        content = tk.Frame(self.root, bg=BG_MAIN)
        content.pack(fill=tk.BOTH, expand=True, padx=20, pady=(12, 16))

        # --- PDF文件选择卡片 ---
        file_card = ttk.LabelFrame(content, text="  PDF文件选择  ", style='Card.TLabelframe',
                                    padding=12)
        file_card.pack(fill=tk.X, pady=(0, 10))

        # 文件列表
        list_frame = tk.Frame(file_card, bg=BG_WHITE)
        list_frame.pack(fill=tk.X)

        self.file_listbox = tk.Listbox(
            list_frame, height=5, selectmode=tk.EXTENDED,
            font=(FONT_FAMILY, 9), bg=BG_INPUT, fg=TEXT_DARK,
            selectbackground=PRIMARY_LIGHT, selectforeground=TEXT_WHITE,
            borderwidth=1, relief='solid', highlightthickness=0,
            activestyle='none'
        )
        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.file_listbox.yview)
        self.file_listbox.configure(yscrollcommand=scrollbar.set)
        self.file_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 按钮行
        btn_frame = tk.Frame(file_card, bg=BG_WHITE)
        btn_frame.pack(fill=tk.X, pady=(10, 0))

        ttk.Button(btn_frame, text="＋ 添加文件", style='Secondary.TButton',
                   command=self._add_files).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btn_frame, text="＋ 添加文件夹", style='Secondary.TButton',
                   command=self._add_folder).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btn_frame, text="✕ 移除选中", style='Secondary.TButton',
                   command=self._remove_selected).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btn_frame, text="✕ 清空列表", style='Secondary.TButton',
                   command=self._clear_list).pack(side=tk.LEFT)

        # --- 中间区域：页码范围 + 输出文件 并排 ---
        mid_frame = tk.Frame(content, bg=BG_MAIN)
        mid_frame.pack(fill=tk.X, pady=(0, 10))

        # 页码范围
        page_card = ttk.LabelFrame(mid_frame, text="  页码范围（可选）  ",
                                    style='Card.TLabelframe', padding=10)
        page_card.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))

        self.page_entry = ttk.Entry(page_card, width=18, style='Custom.TEntry')
        self.page_entry.pack(side=tk.LEFT, padx=(0, 8))
        ttk.Label(page_card, text="留空识别全部页，如 1-3 或 1,3,5",
                  style='Muted.TLabel').pack(side=tk.LEFT)

        # 输出文件
        output_card = ttk.LabelFrame(mid_frame, text="  输出Excel文件  ",
                                      style='Card.TLabelframe', padding=10)
        output_card.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(5, 0))

        self.output_var = tk.StringVar()
        ttk.Entry(output_card, textvariable=self.output_var, width=30,
                  style='Custom.TEntry').pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))
        ttk.Button(output_card, text="浏览…", style='Secondary.TButton',
                   command=self._browse_output).pack(side=tk.LEFT)

        # --- 操作按钮 ---
        action_frame = tk.Frame(content, bg=BG_MAIN)
        action_frame.pack(fill=tk.X, pady=(0, 10))

        self.extract_btn = ttk.Button(action_frame, text="▶  开始提取",
                                       style='Accent.TButton',
                                       command=self._start_extraction)
        self.extract_btn.pack(side=tk.LEFT, padx=(0, 12))

        self.open_btn = ttk.Button(action_frame, text="打开Excel",
                                    style='Primary.TButton',
                                    command=self._open_excel, state=tk.DISABLED)
        self.open_btn.pack(side=tk.LEFT)

        # --- 处理状态卡片 ---
        status_card = ttk.LabelFrame(content, text="  处理状态  ",
                                      style='Card.TLabelframe', padding=10)
        status_card.pack(fill=tk.BOTH, expand=True)

        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(
            status_card, variable=self.progress_var, maximum=100,
            style='Custom.Horizontal.TProgressbar'
        )
        self.progress_bar.pack(fill=tk.X, pady=(0, 8))

        self.status_text = scrolledtext.ScrolledText(
            status_card, height=8,
            font=(FONT_MONO, 9), bg='#1A202C', fg='#A0E7AF',
            insertbackground='#A0E7AF', selectbackground=PRIMARY,
            borderwidth=1, relief='solid', highlightthickness=0,
            padx=8, pady=6
        )
        self.status_text.pack(fill=tk.BOTH, expand=True)

    def _add_files(self):
        files = filedialog.askopenfilenames(
            title="选择PDF文件",
            filetypes=[("PDF文件", "*.pdf"), ("所有文件", "*.*")]
        )
        for f in files:
            if f not in self.pdf_files:
                self.pdf_files.append(f)
                self.file_listbox.insert(tk.END, os.path.basename(f))

    def _add_folder(self):
        folder = filedialog.askdirectory(title="选择包含PDF的文件夹")
        if folder:
            for fname in os.listdir(folder):
                if fname.lower().endswith('.pdf'):
                    full_path = os.path.join(folder, fname)
                    if full_path not in self.pdf_files:
                        self.pdf_files.append(full_path)
                        self.file_listbox.insert(tk.END, fname)

    def _remove_selected(self):
        selection = self.file_listbox.curselection()
        for idx in reversed(selection):
            self.file_listbox.delete(idx)
            self.pdf_files.pop(idx)

    def _clear_list(self):
        self.file_listbox.delete(0, tk.END)
        self.pdf_files.clear()

    def _browse_output(self):
        filepath = filedialog.asksaveasfilename(
            title="选择输出Excel文件",
            defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx")]
        )
        if filepath:
            self.output_var.set(filepath)

    def _log(self, message: str):
        """在状态区域添加日志消息"""
        self.status_text.insert(tk.END, message + "\n")
        self.status_text.see(tk.END)
        self.root.update_idletasks()

    def _progress_callback(self, current, total, message):
        """进度回调"""
        if total > 0:
            self.progress_var.set((current / total) * 100)
        self._log(message)

    def _get_unique_output_path(self, output_path: str) -> str:
        """如果文件已存在，自动加数字后缀避免覆盖"""
        if not os.path.exists(output_path):
            return output_path

        base, ext = os.path.splitext(output_path)
        counter = 1
        while True:
            new_path = f"{base}{counter}{ext}"
            if not os.path.exists(new_path):
                return new_path
            counter += 1

    def _start_extraction(self):
        if self.is_processing:
            return

        # 再次检查使用期限
        can_use, msg = _check_expiry()
        if not can_use:
            messagebox.showerror("工具已过期", msg)
            self.root.destroy()
            return

        if not self.pdf_files:
            messagebox.showwarning("提示", "请先添加PDF文件")
            return

        output_path = self.output_var.get().strip()
        if not output_path:
            # 默认输出到第一个PDF同目录
            default_dir = os.path.dirname(self.pdf_files[0])
            output_path = os.path.join(default_dir, "增值税申报表提取结果.xlsx")
            self.output_var.set(output_path)

        output_path = self._get_unique_output_path(output_path)
        self.output_var.set(output_path)

        self.is_processing = True
        self.extract_btn.config(state=tk.DISABLED)
        self.open_btn.config(state=tk.DISABLED)
        self.progress_var.set(0)
        self.status_text.delete(1.0, tk.END)

        # 在后台线程执行提取
        thread = threading.Thread(
            target=self._do_extraction,
            args=(list(self.pdf_files), self.page_entry.get().strip(), output_path),
            daemon=True
        )
        thread.start()

    def _do_extraction(self, pdf_files, page_str, output_path):
        """在后台线程中执行提取"""
        try:
            self._log(f"开始处理 {len(pdf_files)} 个PDF文件...")

            result = process_multiple_pdfs(
                pdf_files,
                page_str,
                progress_callback=self._progress_callback
            )

            # 显示错误信息
            if result['errors']:
                self._log("\n--- 警告/错误 ---")
                for err in result['errors']:
                    self._log(f"  ⚠ {err}")

            # 保存Excel
            self._log(f"\n正在生成Excel文件...")
            save_to_excel(result, output_path)

            # 统计
            main_count = len(result['main_table'])
            schedule1_count = len(result['schedule1'])
            self._log(f"\n提取完成！")
            self._log(f"  主表数据: {main_count} 条")
            self._log(f"  附列资料（一）数据: {schedule1_count} 条")
            self._log(f"  输出文件: {output_path}")

            self.progress_var.set(100)

            # 在主线程中更新UI
            self.root.after(0, lambda: self._on_extraction_complete(output_path, True))

        except Exception as e:
            self._log(f"\n处理出错: {str(e)}")
            self.root.after(0, lambda: self._on_extraction_complete(output_path, False, str(e)))

    def _on_extraction_complete(self, output_path, success, error_msg=None):
        """提取完成后更新UI"""
        self.is_processing = False
        self.extract_btn.config(state=tk.NORMAL)

        if success:
            self.open_btn.config(state=tk.NORMAL)
            # 提示是否打开文件
            if messagebox.askyesno("完成", f"提取完成！\n输出文件：{output_path}\n\n是否打开文件？"):
                os.startfile(output_path)
        else:
            messagebox.showerror("错误", f"处理出错：{error_msg}")

    def _open_excel(self):
        """打开输出的Excel文件"""
        output_path = self.output_var.get().strip()
        if output_path and os.path.exists(output_path):
            os.startfile(output_path)
        else:
            messagebox.showwarning("提示", "输出文件不存在")


def main():
    root = tk.Tk()
    app = PDFTaxExtractorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
