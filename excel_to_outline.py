#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel/CSV → Word 大纲转换工具

读取 Excel (.xlsx) 或 CSV 文件，按指定列范围提取数据，
支持向下填充空单元格、按层级合并单元格行构建树形结构，
最终导出为带有层次缩进和彩色标注的 Word (.docx) 大纲文档。
"""

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import os
import sys
import threading
import csv

from docx import Document
from docx.shared import Pt, RGBColor
from openpyxl import load_workbook


class ExcelToOutlineApp:
    """Excel/CSV 转 Word 大纲的桌面应用。"""

    COLORS = [
        RGBColor(41, 128, 185),
        RGBColor(39, 174, 96),
        RGBColor(243, 156, 18),
        RGBColor(127, 140, 141),
        RGBColor(142, 68, 173),
        RGBColor(211, 84, 0),
    ]

    def __init__(self):
        self.window = tk.Tk()
        self.window.title("Excel/CSV 转 Word 大纲工具")
        self.window.geometry("580x460")
        self.window.configure(bg="#f0f2f5")
        self.window.resizable(False, False)

        self._setup_style()
        self._build_ui()

    def _setup_style(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TFrame", background="#f0f2f5")
        style.configure("TLabel", background="#f0f2f5", font=("微软雅黑", 9))
        style.configure("TButton", font=("微软雅黑", 9))
        style.configure("TCheckbutton", background="#f0f2f5")
        style.configure(
            "TLabelframe", background="#f0f2f5", font=("微软雅黑", 9, "bold")
        )
        style.configure("TLabelframe.Label", background="#f0f2f5")

    def _build_ui(self):
        main = ttk.Frame(self.window, padding=20)
        main.pack(fill="both", expand=True)

        ttk.Label(
            main, text="Excel/CSV 转 Word 大纲",
            font=("微软雅黑", 14, "bold"),
        ).pack(pady=(0, 15))

        file_frame = ttk.LabelFrame(main, text="文件", padding=10)
        file_frame.pack(fill="x", pady=(0, 10))

        ttk.Label(file_frame, text="输入文件").grid(
            row=0, column=0, sticky="w", padx=(0, 5)
        )
        self.input_path = ttk.Entry(file_frame, width=38)
        self.input_path.grid(row=0, column=1, padx=(0, 5), sticky="ew")
        ttk.Button(file_frame, text="浏览", command=self.select_input).grid(
            row=0, column=2
        )

        ttk.Label(file_frame, text="工作表").grid(
            row=1, column=0, sticky="w", padx=(0, 5), pady=(8, 0)
        )
        self.sheet_entry = ttk.Entry(file_frame, width=15)
        self.sheet_entry.grid(row=1, column=1, sticky="w", pady=(8, 0))
        ttk.Label(
            file_frame, text="(xlsx 时指定，空则第一个)",
            foreground="#6c757d",
        ).grid(row=1, column=2, sticky="w", pady=(8, 0))

        ttk.Label(file_frame, text="输出 Word").grid(
            row=2, column=0, sticky="w", padx=(0, 5), pady=(8, 0)
        )
        self.output_path = ttk.Entry(file_frame, width=38)
        self.output_path.grid(row=2, column=1, padx=(0, 5), pady=(8, 0), sticky="ew")
        ttk.Button(file_frame, text="浏览", command=self.select_output).grid(
            row=2, column=2, pady=(8, 0)
        )
        file_frame.columnconfigure(1, weight=1)

        set_frame = ttk.LabelFrame(main, text="设置", padding=10)
        set_frame.pack(fill="x", pady=(0, 10))

        ttk.Label(set_frame, text="列范围").grid(
            row=0, column=0, sticky="w", padx=(0, 5)
        )
        self.col_start = ttk.Entry(set_frame, width=5)
        self.col_start.insert(0, "1")
        self.col_start.grid(row=0, column=1, padx=(0, 2))
        ttk.Label(set_frame, text="—").grid(row=0, column=2, padx=(0, 2))
        self.col_end = ttk.Entry(set_frame, width=5)
        self.col_end.insert(0, "6")
        self.col_end.grid(row=0, column=3, padx=(0, 10))

        ttk.Label(set_frame, text="跳过行").grid(
            row=0, column=4, sticky="w", padx=(0, 5)
        )
        self.skip_var = tk.IntVar(value=0)
        ttk.Spinbox(
            set_frame, from_=0, to=10, textvariable=self.skip_var, width=5
        ).grid(row=0, column=5, padx=(0, 5))

        self.fill_var = tk.IntVar(value=1)
        ttk.Checkbutton(
            set_frame, text="填充空单元格", variable=self.fill_var
        ).grid(row=0, column=6, padx=(10, 0))

        ttk.Label(set_frame, text="合并层级").grid(
            row=1, column=0, sticky="w", padx=(0, 5), pady=(10, 0)
        )
        self.merge_entry = ttk.Entry(set_frame, width=15)
        self.merge_entry.insert(0, "1")
        self.merge_entry.grid(row=1, column=1, columnspan=2, sticky="w", pady=(10, 0))
        ttk.Label(
            set_frame, text="如 1-2，留空全不合并",
            foreground="#6c757d",
        ).grid(row=1, column=3, columnspan=4, sticky="w", pady=(10, 0))

        btn_frame = ttk.Frame(main)
        btn_frame.pack(pady=(10, 10))
        ttk.Button(btn_frame, text="预览", command=self.preview).pack(
            side="left", padx=(0, 10)
        )
        self.btn_export = ttk.Button(
            btn_frame, text="导出 Word 文档", command=self.start_export
        )
        self.btn_export.pack(side="left")

        self.status = ttk.Label(main, text="就绪", foreground="#6c757d")
        self.status.pack()

    def select_input(self):
        path = filedialog.askopenfilename(
            title="选择 Excel 或 CSV 文件",
            filetypes=[
                ("Excel/CSV", "*.xlsx *.csv"),
                ("Excel", "*.xlsx"),
                ("CSV", "*.csv"),
            ],
        )
        if path:
            self.input_path.delete(0, tk.END)
            self.input_path.insert(0, path)

    def select_output(self):
        path = filedialog.asksaveasfilename(
            title="保存 Word 文档",
            defaultextension=".docx",
            filetypes=[("Word 文档", "*.docx")],
        )
        if path:
            self.output_path.delete(0, tk.END)
            self.output_path.insert(0, path)

    @staticmethod
    def fill_down(rows):
        filled = []
        for row in rows:
            new_row = []
            for i, cell in enumerate(row):
                if cell is None or str(cell).strip() == "":
                    new_row.append(
                        filled[-1][i] if filled and i < len(filled[-1]) else cell
                    )
                else:
                    new_row.append(cell)
            filled.append(new_row)
        return filled

    @staticmethod
    def parse_merge_depth(s):
        s = s.strip()
        if not s:
            return 0
        parts = s.split("-")
        if len(parts) == 1:
            return int(parts[0])
        elif len(parts) == 2:
            start, end = int(parts[0]), int(parts[1])
            if start != 1:
                raise ValueError("合并层级必须从第 1 层开始且连续")
            return end
        else:
            raise ValueError("合并层级格式错误，请使用 N 或 1-N 格式")

    @staticmethod
    def build_tree(rows, merge_depth):
        if merge_depth == 0:
            return {
                "items": [
                    [c for c in row if c is not None and str(c).strip()]
                    for row in rows
                    if any(row)
                ]
            }
        tree = {}
        for row in rows:
            clean = [str(c).strip() for c in row if c is not None and str(c).strip()]
            if not clean:
                continue
            if merge_depth >= len(clean):
                path, extra = clean, []
            else:
                path, extra = clean[:merge_depth], clean[merge_depth:]
            node = tree
            for part in path:
                node = node.setdefault(part, {})
            node.setdefault("__items__", []).append(extra)
        return tree

    @staticmethod
    def read_file(filepath, skip, col_start, col_end, sheet_name=None):
        ext = os.path.splitext(filepath)[1].lower()
        if ext == ".xlsx":
            wb = load_workbook(filepath, data_only=True)
            ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active
            rows = [
                list(row)[col_start - 1 : col_end]
                for row in ws.iter_rows(min_row=skip + 1, values_only=True)
            ]
            return rows, "xlsx"
        else:
            encodings = ["utf-8-sig", "utf-8", "gbk", "gb2312", "gb18030", "latin-1"]
            for enc in encodings:
                try:
                    with open(filepath, "r", encoding=enc) as f:
                        reader = csv.reader(f)
                        for _ in range(skip):
                            next(reader)
                        rows = [row[col_start - 1 : col_end] for row in reader]
                    return rows, enc
                except (UnicodeDecodeError, StopIteration):
                    continue
            raise ValueError("无法识别文件编码，请手动转换为 UTF-8 或 GBK")

    def create_word(self, filepath, tree, merge_depth):
        doc = Document()

        def write_node(node, level=0):
            if isinstance(node, dict):
                for key, value in node.items():
                    if key == "__items__":
                        for extra in value:
                            for i, text in enumerate(extra):
                                p = doc.add_paragraph()
                                p.paragraph_format.left_indent = Pt((level + i) * 22)
                                r = p.add_run(text)
                                r.font.size = Pt(max(14 - (level + i), 8))
                                r.font.color.rgb = self.COLORS[
                                    min(level + i, len(self.COLORS) - 1)
                                ]
                    else:
                        p = doc.add_paragraph()
                        p.paragraph_format.left_indent = Pt(level * 22)
                        p.paragraph_format.space_before = Pt(4) if level == 0 else Pt(2)
                        r = p.add_run(key)
                        r.font.size = Pt(14 - level if level < 3 else 8)
                        r.font.bold = level == 0
                        r.font.color.rgb = self.COLORS[min(level, len(self.COLORS) - 1)]
                        write_node(value, level + 1)
            elif isinstance(node, list):
                for item in node:
                    for i, text in enumerate(item):
                        p = doc.add_paragraph()
                        p.paragraph_format.left_indent = Pt((level + i) * 22)
                        r = p.add_run(text)
                        r.font.size = Pt(max(14 - (level + i), 8))
                        r.font.color.rgb = self.COLORS[
                            min(level + i, len(self.COLORS) - 1)
                        ]

        if merge_depth == 0:
            write_node(tree["items"], 0)
        else:
            write_node(tree, 0)
        doc.save(filepath)

    def do_export(self):
        try:
            inp = self.input_path.get().strip()
            out = self.output_path.get().strip()
            skip = self.skip_var.get()
            col_s = int(self.col_start.get().strip())
            col_e = int(self.col_end.get().strip())
            merge_str = self.merge_entry.get().strip()
            sheet = self.sheet_entry.get().strip() or None

            if not inp:
                raise ValueError("请选择输入文件")
            if not out:
                raise ValueError("请选择输出路径")
            if col_s < 1 or col_e < col_s:
                raise ValueError("列范围无效")
            merge_depth = self.parse_merge_depth(merge_str)

            self.status.config(text="读取文件中...")
            rows, src = self.read_file(inp, skip, col_s, col_e, sheet)
            if not rows:
                raise ValueError("文件中无数据")

            if self.fill_var.get():
                rows = self.fill_down(rows)

            tree = self.build_tree(rows, merge_depth)
            self.status.config(text="生成文档中...")
            self.create_word(out, tree, merge_depth)
            self.status.config(text="完成 ✓")
            messagebox.showinfo("成功", f"文档已生成：\n{out}")
        except Exception as e:
            messagebox.showerror("错误", str(e))
        finally:
            self.btn_export.config(state="normal")

    def start_export(self):
        self.btn_export.config(state="disabled")
        threading.Thread(target=self.do_export, daemon=True).start()

    def preview(self):
        try:
            inp = self.input_path.get().strip()
            if not inp:
                messagebox.showwarning("提示", "请选择输入文件")
                return
            col_s = int(self.col_start.get().strip())
            col_e = int(self.col_end.get().strip())
            merge_str = self.merge_entry.get().strip()
            sheet = self.sheet_entry.get().strip() or None
            merge_depth = self.parse_merge_depth(merge_str)

            rows, src = self.read_file(inp, self.skip_var.get(), col_s, col_e, sheet)
            if self.fill_var.get():
                rows = self.fill_down(rows)
            tree = self.build_tree(rows, merge_depth)

            lines = [f"来源: {src}  合并深度: {merge_depth if merge_depth else '无'}"]

            def show(node, level=0):
                prefix = "    " * level
                if isinstance(node, dict):
                    for k, v in node.items():
                        if k == "__items__":
                            for extra in v:
                                lines.append(prefix + " → ".join(extra))
                        else:
                            lines.append(prefix + k)
                            show(v, level + 1)
                elif isinstance(node, list):
                    for item in node:
                        lines.append(prefix + " → ".join(item))

            show(tree)

            top = tk.Toplevel(self.window)
            top.title("预览")
            top.geometry("600x400")
            txt = tk.Text(top, font=("Consolas", 10), padx=15, pady=15, relief="flat")
            txt.pack(fill="both", expand=True)
            txt.insert("1.0", "\n".join(lines))
            txt.config(state="disabled")
        except Exception as e:
            messagebox.showerror("错误", str(e))

    def run(self):
        self.window.mainloop()


def main():
    app = ExcelToOutlineApp()
    app.run()


if __name__ == "__main__":
    main()
