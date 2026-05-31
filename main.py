"""
VATLens - PDF增值税申报表信息提取工具
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import os
import subprocess
import sys

from extractor import process_multiple_pdfs
from excel_writer import save_to_excel


class PDFTaxExtractorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("VATLens - PDF增值税申报表信息提取工具")
        self.root.geometry("750x620")
        self.root.resizable(True, True)

        self.pdf_files = []
        self.is_processing = False

        self._create_widgets()

    def _create_widgets(self):
        # 主框架
        main_frame = ttk.Frame(self.root, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # === PDF文件选择区域 ===
        file_frame = ttk.LabelFrame(main_frame, text="PDF文件选择", padding=8)
        file_frame.pack(fill=tk.X, pady=(0, 8))

        # 文件列表
        list_frame = ttk.Frame(file_frame)
        list_frame.pack(fill=tk.X)

        self.file_listbox = tk.Listbox(list_frame, height=5, selectmode=tk.EXTENDED)
        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.file_listbox.yview)
        self.file_listbox.configure(yscrollcommand=scrollbar.set)
        self.file_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 按钮行
        btn_frame = ttk.Frame(file_frame)
        btn_frame.pack(fill=tk.X, pady=(5, 0))

        ttk.Button(btn_frame, text="添加文件", command=self._add_files).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn_frame, text="添加文件夹", command=self._add_folder).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn_frame, text="移除选中", command=self._remove_selected).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn_frame, text="清空列表", command=self._clear_list).pack(side=tk.LEFT)

        # === 页码范围 ===
        page_frame = ttk.LabelFrame(main_frame, text="页码范围（可选）", padding=8)
        page_frame.pack(fill=tk.X, pady=(0, 8))

        ttk.Label(page_frame, text="页码范围：").pack(side=tk.LEFT)
        self.page_entry = ttk.Entry(page_frame, width=20)
        self.page_entry.pack(side=tk.LEFT, padx=(5, 10))
        ttk.Label(page_frame, text="留空识别全部页，格式如：1-3 或 1,3,5").pack(side=tk.LEFT)

        # === 输出文件 ===
        output_frame = ttk.LabelFrame(main_frame, text="输出Excel文件", padding=8)
        output_frame.pack(fill=tk.X, pady=(0, 8))

        out_inner = ttk.Frame(output_frame)
        out_inner.pack(fill=tk.X)

        self.output_var = tk.StringVar()
        ttk.Entry(out_inner, textvariable=self.output_var, width=55).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(out_inner, text="浏览", command=self._browse_output).pack(side=tk.LEFT, padx=(5, 0))

        # === 操作按钮 ===
        action_frame = ttk.Frame(main_frame)
        action_frame.pack(fill=tk.X, pady=(0, 8))

        self.extract_btn = ttk.Button(action_frame, text="开始提取", command=self._start_extraction)
        self.extract_btn.pack(side=tk.LEFT, padx=(0, 10))

        self.open_btn = ttk.Button(action_frame, text="打开Excel", command=self._open_excel, state=tk.DISABLED)
        self.open_btn.pack(side=tk.LEFT)

        # === 进度和状态 ===
        progress_frame = ttk.LabelFrame(main_frame, text="处理状态", padding=8)
        progress_frame.pack(fill=tk.BOTH, expand=True)

        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(progress_frame, variable=self.progress_var, maximum=100)
        self.progress_bar.pack(fill=tk.X, pady=(0, 5))

        self.status_text = scrolledtext.ScrolledText(progress_frame, height=10, font=('Consolas', 9))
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
