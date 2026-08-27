#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
PDF 按“采购单位”拆分工具 - Windows GUI 版
======================================

功能：
1. 选择一个多页 PDF。
2. 先“扫描预览”，识别每页采购单位。
3. 确认后按采购单位拆分并合并同名页面。
4. 无法识别的页面统一输出到“未识别采购单位.pdf”。
5. 输出 split_summary.csv，记录原页码、采购单位、识别方式。
6. 优先使用“采购单位”附近的版面坐标识别，失败后再做全文正则。
7. GUI 后台线程处理，避免大 PDF 时界面假死。
8. 适合 PyInstaller 打包成 Windows 单文件 EXE。

依赖：
    pip install pymupdf

打包：
    pip install pyinstaller
    pyinstaller --onefile --windowed --name "PDF采购单位拆分工具" pdf_splitter_windows.py
"""

import csv
import os
import re
import threading
import queue
from collections import defaultdict
from pathlib import Path

import fitz  # PyMuPDF

import tkinter as tk
from tkinter import ttk, filedialog, messagebox


# ============================================================
# 文本识别
# ============================================================

STOP_FIELDS = (
    "终端用户",
    "收货地址",
    "电话",
    "收货人",
    "收货时间",
    "发货组织",
    "出库单编号",
    "报备编号",
)

# 常见单位/机构后缀。不是强制条件，只用于候选文本清理。
ORG_SUFFIXES = (
    "有限责任公司",
    "股份有限公司",
    "有限公司",
    "集团有限公司",
    "集团",
    "公司",
    "研究院",
    "研究所",
    "实验室",
    "大学",
    "学院",
    "学校",
    "小学",
    "中学",
    "医院",
    "中心",
    "幼儿园",
    "委员会",
    "事业部",
)


def normalize_text(text: str) -> str:
    if not text:
        return ""
    return (
        text.replace("\r", "\n")
        .replace("：", ":")
        .replace("（", "(")
        .replace("）", ")")
        .replace("\u3000", " ")
    )


def safe_filename(name: str) -> str:
    """生成 Windows 安全文件名。"""
    name = (name or "").strip()
    name = re.sub(r'[\\/:*?"<>|]', "_", name)
    name = re.sub(r"\s+", "", name)
    name = name.strip(". ")

    # Windows 保留名称简单规避
    reserved = {
        "CON", "PRN", "AUX", "NUL",
        *(f"COM{i}" for i in range(1, 10)),
        *(f"LPT{i}" for i in range(1, 10)),
    }
    if name.upper() in reserved:
        name = "_" + name

    return (name or "未识别采购单位")[:120]


def clean_candidate(text: str):
    """清理采购单位候选文本。"""
    if not text:
        return None

    text = normalize_text(text)
    text = text.replace("\n", " ")
    text = re.sub(r"\s+", "", text)

    text = re.sub(r"^采购单位", "", text)
    text = re.sub(r"^\(?盖章\)?", "", text)
    text = re.sub(r"^[：:]+", "", text)

    for field in STOP_FIELDS:
        if field in text:
            text = text.split(field, 1)[0]

    # 去掉常见冒号等残留
    text = text.strip(" :：;；,，。")

    # 一些 PDF 会把后面的“(盖章)”拼进来
    text = re.sub(r"\(?盖章\)?[:：]?$", "", text).strip()

    # 太短通常不是有效单位名
    if len(text) < 3:
        return None

    # 避免误识别纯数字、编号
    if re.fullmatch(r"[\d\W_]+", text):
        return None

    # 避免直接把标签自身当单位
    if text in {"采购单位", "盖章", "采购单位盖章"}:
        return None

    return text


def extract_by_layout(page):
    """
    优先按页面坐标识别。
    适用于“采购单位”标签固定在左侧、单位名称位于右侧的签收单。
    """
    hits = page.search_for("采购单位")
    if not hits:
        return None

    page_w = page.rect.width
    page_h = page.rect.height

    for hit in hits:
        # 从标签右侧开始，截取一块宽区域。
        # y 范围略向上下扩展，兼容“采购单位（盖章）”跨两行。
        x0 = min(max(hit.x1 + 8, 0), page_w)
        y0 = max(hit.y0 - 18, 0)
        x1 = min(page_w * 0.78, page_w)
        y1 = min(hit.y1 + 45, page_h)

        if x1 <= x0 or y1 <= y0:
            continue

        clip = fitz.Rect(x0, y0, x1, y1)
        candidate = page.get_text("text", clip=clip, sort=True)
        candidate = clean_candidate(candidate)

        if candidate:
            return candidate

    return None


def extract_by_regex(text: str):
    """全文文本兜底识别。"""
    text = normalize_text(text)

    patterns = [
        r"采购单位\s*\(?盖章\)?\s*:\s*([^\n]+)",
        r"采购单位\s*:\s*([^\n]+)",
    ]

    for pattern in patterns:
        m = re.search(pattern, text)
        if m:
            candidate = clean_candidate(m.group(1))
            if candidate:
                return candidate

    # PDF 提取后可能拆成多行
    lines = [x.strip() for x in text.splitlines() if x.strip()]

    for i, line in enumerate(lines):
        if "采购单位" not in line:
            continue

        # 当前行冒号后
        norm = normalize_text(line)
        if ":" in norm:
            candidate = clean_candidate(norm.split(":", 1)[1])
            if candidate:
                return candidate

        # 后续最多看 5 行
        for j in range(i + 1, min(i + 6, len(lines))):
            value = lines[j]

            if any(field in value for field in STOP_FIELDS):
                break

            if normalize_text(value) in {"(盖章)", "(盖章):", ":", "盖章"}:
                continue

            candidate = clean_candidate(value)
            if candidate:
                return candidate

    return None


def extract_purchaser(page):
    """
    返回：
        purchaser, method, has_text
    """
    text = page.get_text("text", sort=True)
    has_text = bool(text.strip())

    purchaser = extract_by_layout(page)
    if purchaser:
        return purchaser, "layout", has_text

    purchaser = extract_by_regex(text)
    if purchaser:
        return purchaser, "text", has_text

    return None, "unrecognized", has_text


# ============================================================
# GUI
# ============================================================

class PDFSplitterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("PDF采购单位拆分工具")
        self.root.geometry("980x720")
        self.root.minsize(860, 620)

        self.input_pdf = tk.StringVar()
        self.output_dir = tk.StringVar()
        self.status_var = tk.StringVar(value="请选择 PDF 文件")
        self.progress_var = tk.DoubleVar(value=0)

        self.scan_results = []
        self.current_pdf = None

        # 后台线程不能直接操作 Tk 控件，通过队列回主线程更新。
        self.ui_queue = queue.Queue()

        self.build_ui()
        self.root.after(100, self.process_ui_queue)

    def build_ui(self):
        main = ttk.Frame(self.root, padding=18)
        main.pack(fill="both", expand=True)

        ttk.Label(
            main,
            text="PDF 按采购单位自动拆分工具",
            font=("Microsoft YaHei UI", 18, "bold"),
        ).pack(pady=(0, 18))

        # ---------- 输入 ----------
        row1 = ttk.Frame(main)
        row1.pack(fill="x", pady=4)

        ttk.Label(row1, text="输入 PDF：", width=12).pack(side="left")
        ttk.Entry(row1, textvariable=self.input_pdf).pack(
            side="left", fill="x", expand=True, padx=6
        )
        ttk.Button(row1, text="选择文件", command=self.choose_pdf).pack(side="left")

        # ---------- 输出 ----------
        row2 = ttk.Frame(main)
        row2.pack(fill="x", pady=4)

        ttk.Label(row2, text="输出目录：", width=12).pack(side="left")
        ttk.Entry(row2, textvariable=self.output_dir).pack(
            side="left", fill="x", expand=True, padx=6
        )
        ttk.Button(row2, text="选择目录", command=self.choose_output_dir).pack(side="left")

        # ---------- 按钮 ----------
        btn_frame = ttk.Frame(main)
        btn_frame.pack(fill="x", pady=14)

        self.scan_btn = ttk.Button(
            btn_frame, text="1. 扫描预览", command=self.start_scan
        )
        self.scan_btn.pack(side="left", padx=(0, 8))

        self.split_btn = ttk.Button(
            btn_frame, text="2. 执行拆分", command=self.start_split, state="disabled"
        )
        self.split_btn.pack(side="left", padx=8)

        ttk.Button(
            btn_frame, text="打开输出目录", command=self.open_output_dir
        ).pack(side="left", padx=8)

        # ---------- 进度 ----------
        ttk.Progressbar(
            main, variable=self.progress_var, maximum=100
        ).pack(fill="x", pady=(0, 6))

        ttk.Label(main, textvariable=self.status_var).pack(anchor="w", pady=(0, 10))

        # ---------- 预览表 ----------
        preview = ttk.LabelFrame(main, text="识别预览", padding=6)
        preview.pack(fill="both", expand=True)

        columns = ("page", "purchaser", "method")
        self.tree = ttk.Treeview(
            preview,
            columns=columns,
            show="headings",
            height=16,
        )
        self.tree.heading("page", text="页码")
        self.tree.heading("purchaser", text="采购单位")
        self.tree.heading("method", text="识别方式")

        self.tree.column("page", width=80, anchor="center")
        self.tree.column("purchaser", width=650, anchor="w")
        self.tree.column("method", width=110, anchor="center")

        yscroll = ttk.Scrollbar(preview, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=yscroll.set)

        self.tree.pack(side="left", fill="both", expand=True)
        yscroll.pack(side="right", fill="y")

        # ---------- 底部日志 ----------
        log_box = ttk.LabelFrame(main, text="状态", padding=6)
        log_box.pack(fill="x", pady=(10, 0))

        self.log_text = tk.Text(
            log_box,
            height=6,
            wrap="word",
            font=("Microsoft YaHei UI", 9),
        )
        self.log_text.pack(fill="x", expand=True)

    # ========================================================
    # UI 安全更新
    # ========================================================

    def emit(self, action, *args):
        self.ui_queue.put((action, args))

    def process_ui_queue(self):
        try:
            while True:
                action, args = self.ui_queue.get_nowait()

                if action == "log":
                    self.log_text.insert("end", str(args[0]) + "\n")
                    self.log_text.see("end")

                elif action == "progress":
                    self.progress_var.set(float(args[0]))

                elif action == "status":
                    self.status_var.set(str(args[0]))

                elif action == "row":
                    page_no, purchaser, method = args
                    self.tree.insert("", "end", values=(page_no, purchaser, method))

                elif action == "scan_done":
                    self.scan_btn.config(state="normal")
                    self.split_btn.config(state="normal")
                    self.status_var.set(str(args[0]))

                elif action == "split_done":
                    self.scan_btn.config(state="normal")
                    self.split_btn.config(state="normal")
                    self.status_var.set(str(args[0]))
                    messagebox.showinfo("完成", str(args[0]))

                elif action == "error":
                    self.scan_btn.config(state="normal")
                    if self.scan_results:
                        self.split_btn.config(state="normal")
                    messagebox.showerror("错误", str(args[0]))

        except queue.Empty:
            pass

        self.root.after(100, self.process_ui_queue)

    # ========================================================
    # 文件选择
    # ========================================================

    def choose_pdf(self):
        filename = filedialog.askopenfilename(
            title="选择 PDF",
            filetypes=[("PDF 文件", "*.pdf")],
        )
        if not filename:
            return

        self.input_pdf.set(filename)
        p = Path(filename)
        self.output_dir.set(str(p.parent / f"{p.stem}_拆分结果"))

        # 换文件后必须重新扫描
        self.scan_results = []
        self.split_btn.config(state="disabled")
        self.clear_preview()

    def choose_output_dir(self):
        folder = filedialog.askdirectory(title="选择输出目录")
        if folder:
            self.output_dir.set(folder)

    def open_output_dir(self):
        folder = self.output_dir.get().strip()
        if not folder:
            messagebox.showwarning("提示", "尚未设置输出目录。")
            return

        Path(folder).mkdir(parents=True, exist_ok=True)

        try:
            os.startfile(folder)  # Windows
        except AttributeError:
            messagebox.showinfo("输出目录", folder)

    def clear_preview(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.log_text.delete("1.0", "end")
        self.progress_var.set(0)

    # ========================================================
    # 扫描预览
    # ========================================================

    def start_scan(self):
        pdf_path = self.input_pdf.get().strip()

        if not pdf_path or not Path(pdf_path).is_file():
            messagebox.showwarning("提示", "请选择有效的 PDF 文件。")
            return

        self.clear_preview()
        self.scan_results = []
        self.current_pdf = pdf_path

        self.scan_btn.config(state="disabled")
        self.split_btn.config(state="disabled")

        threading.Thread(target=self.scan_worker, daemon=True).start()

    def scan_worker(self):
        try:
            pdf_path = Path(self.current_pdf)
            doc = fitz.open(pdf_path)
            total = len(doc)

            if total == 0:
                raise RuntimeError("PDF 没有页面。")

            self.emit("log", f"文件：{pdf_path}")
            self.emit("log", f"总页数：{total}")
            self.emit("log", "-" * 60)

            results = []
            no_text_count = 0
            unrecognized_count = 0

            for i in range(total):
                page = doc[i]
                purchaser, method, has_text = extract_purchaser(page)

                if not has_text:
                    no_text_count += 1

                if not purchaser:
                    purchaser = "未识别采购单位"
                    unrecognized_count += 1

                purchaser = safe_filename(purchaser)

                results.append(
                    {
                        "page_index": i,
                        "page_no": i + 1,
                        "purchaser": purchaser,
                        "method": method,
                        "has_text": has_text,
                    }
                )

                method_label = {
                    "layout": "版面",
                    "text": "文本",
                    "unrecognized": "未识别",
                }.get(method, method)

                self.emit("row", i + 1, purchaser, method_label)
                self.emit("progress", (i + 1) / total * 100)
                self.emit("status", f"正在扫描：{i + 1} / {total}")

            doc.close()

            self.scan_results = results

            groups = defaultdict(int)
            for r in results:
                groups[r["purchaser"]] += 1

            self.emit("log", "-" * 60)
            self.emit("log", f"采购单位数量：{len(groups)}")
            for name, count in sorted(groups.items(), key=lambda x: (-x[1], x[0])):
                self.emit("log", f"{name}：{count} 页")

            if no_text_count:
                self.emit(
                    "log",
                    f"提示：有 {no_text_count} 页没有文本层；如果这些页需要识别，建议增加 OCR 模式。"
                )

            if unrecognized_count:
                self.emit("log", f"未识别页面：{unrecognized_count} 页")

            self.emit(
                "scan_done",
                f"扫描完成：{total} 页，识别到 {len(groups)} 个分组"
            )

        except Exception as e:
            self.emit("error", str(e))

    # ========================================================
    # 正式拆分
    # ========================================================

    def start_split(self):
        if not self.scan_results:
            messagebox.showwarning("提示", "请先执行“扫描预览”。")
            return

        pdf_path = self.input_pdf.get().strip()

        # 防止扫描后又手动修改了输入路径
        if pdf_path != self.current_pdf:
            messagebox.showwarning("提示", "输入 PDF 已发生变化，请重新扫描预览。")
            return

        out_dir = self.output_dir.get().strip()
        if not out_dir:
            messagebox.showwarning("提示", "请选择输出目录。")
            return

        if not messagebox.askyesno(
            "确认拆分",
            f"将按照当前识别结果拆分 PDF。\n\n输出目录：\n{out_dir}\n\n是否继续？"
        ):
            return

        self.scan_btn.config(state="disabled")
        self.split_btn.config(state="disabled")
        self.progress_var.set(0)

        threading.Thread(target=self.split_worker, daemon=True).start()

    def split_worker(self):
        try:
            pdf_path = Path(self.current_pdf)
            out_dir = Path(self.output_dir.get().strip())
            out_dir.mkdir(parents=True, exist_ok=True)

            doc = fitz.open(pdf_path)

            groups = defaultdict(list)
            for r in self.scan_results:
                groups[r["purchaser"]].append(r["page_index"])

            group_items = sorted(groups.items(), key=lambda x: x[0])
            total_groups = len(group_items)

            self.emit("log", "-" * 60)
            self.emit("log", "开始生成拆分 PDF...")

            for idx, (purchaser, pages) in enumerate(group_items, start=1):
                out_pdf = out_dir / f"{safe_filename(purchaser)}.pdf"

                new_doc = fitz.open()

                # 连续页段合并插入，较逐页 insert_pdf 更高效
                runs = []
                start = prev = pages[0]

                for p in pages[1:]:
                    if p == prev + 1:
                        prev = p
                    else:
                        runs.append((start, prev))
                        start = prev = p
                runs.append((start, prev))

                for start_page, end_page in runs:
                    new_doc.insert_pdf(
                        doc,
                        from_page=start_page,
                        to_page=end_page,
                    )

                # 避免额外重编码页面内容，保持原页面质量。
                new_doc.save(
                    out_pdf,
                    garbage=3,
                    deflate=True,
                )
                new_doc.close()

                self.emit("log", f"[完成] {purchaser} -> {len(pages)} 页")
                self.emit("progress", idx / total_groups * 90)
                self.emit("status", f"正在生成：{idx} / {total_groups}")

            # CSV 日志；utf-8-sig 便于 Windows Excel 直接打开中文。
            summary_csv = out_dir / "split_summary.csv"
            with open(summary_csv, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f)
                writer.writerow(["Page", "Purchaser", "Method", "HasText"])

                for r in self.scan_results:
                    writer.writerow(
                        [
                            r["page_no"],
                            r["purchaser"],
                            r["method"],
                            "Yes" if r["has_text"] else "No",
                        ]
                    )

            doc.close()

            self.emit("progress", 100)
            self.emit("log", f"拆分记录：{summary_csv}")
            self.emit(
                "split_done",
                f"拆分完成！\n\n共输出 {total_groups} 个 PDF。\n\n输出目录：\n{out_dir}"
            )

        except Exception as e:
            self.emit("error", str(e))


# ============================================================
# main
# ============================================================

if __name__ == "__main__":
    root = tk.Tk()
    app = PDFSplitterApp(root)
    root.mainloop()
