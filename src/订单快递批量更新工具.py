"""
本平台订单快递批量更新工具
功能：读取出库计划单Excel，批量更新本平台订单的快递信息
作者：AI Assistant
日期：2026-06-08
"""

import tkinter as tk
from tkinter import filedialog, ttk, messagebox, scrolledtext
import openpyxl
import requests
import json
import threading
import os
from datetime import datetime

# ========== 配置 ==========
JWT_TOKEN = os.environ.get("JWT_TOKEN", "")  # 从环境变量读取，禁止在源码中硬编码 Token
BASE_URL = "https://api.example.com"
SHOP_ID = 0
EXPRESS_ID = 6          # 中通快递
EXPRESS_NAME = "中通快递"

HEADERS = {
    "accept": "application/json, text/plain, */*",
    "authorization": f"Bearer {JWT_TOKEN}",
    "code": "YOUR_PLATFORM_CODE",
    "content-type": "application/json",
    "referrer": "https://admin.example.com/",
    "user-version": "1.2.9",
}

# ========== GUI ==========
class App:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("本平台订单快递批量更新工具")
        self.root.geometry("780x620")
        self.root.resizable(True, True)

        # 文件选择
        frame_top = ttk.LabelFrame(self.root, text="1. 选择出库计划单 Excel 文件", padding=10)
        frame_top.pack(fill=tk.X, padx=10, pady=5)

        ttk.Label(frame_top, text="文件路径:").pack(side=tk.LEFT)
        self.file_var = tk.StringVar()
        ttk.Entry(frame_top, textvariable=self.file_var, width=70).pack(side=tk.LEFT, padx=5)
        ttk.Button(frame_top, text="浏览...", command=self.browse_file).pack(side=tk.LEFT)

        # 快递配置
        frame_config = ttk.LabelFrame(self.root, text="2. 快递配置", padding=10)
        frame_config.pack(fill=tk.X, padx=10, pady=5)

        ttk.Label(frame_config, text=f"快递公司: {EXPRESS_NAME}  (ID={EXPRESS_ID}) | 店铺ID: {SHOP_ID}").pack(side=tk.LEFT)
        ttk.Label(frame_config, text="（快递单号取自Excel「物流单号」列）").pack(side=tk.LEFT, padx=20)

        # 操作按钮
        frame_btn = ttk.Frame(self.root, padding=5)
        frame_btn.pack(fill=tk.X, padx=10)

        self.btn_load = ttk.Button(frame_btn, text="加载并预览", command=self.load_preview)
        self.btn_load.pack(side=tk.LEFT, padx=5)

        self.btn_run = ttk.Button(frame_btn, text="开始更新", command=self.start_update, state=tk.DISABLED)
        self.btn_run.pack(side=tk.LEFT, padx=5)

        self.progress = ttk.Progressbar(frame_btn, mode="determinate", length=300)
        self.progress.pack(side=tk.LEFT, padx=10)
        self.lbl_progress = ttk.Label(frame_btn, text="")
        self.lbl_progress.pack(side=tk.LEFT)

        # 预览表格
        frame_preview = ttk.LabelFrame(self.root, text="3. 预览数据", padding=5)
        frame_preview.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        columns = ("#", "原始订单号", "物流单号", "店铺", "收件人")
        self.tree = ttk.Treeview(frame_preview, columns=columns, show="headings", height=8)
        self.tree.heading("#", text="#")
        self.tree.column("#", width=30, anchor=tk.CENTER)
        for col in columns[1:]:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=140)

        scrollbar = ttk.Scrollbar(frame_preview, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 日志
        frame_log = ttk.LabelFrame(self.root, text="4. 执行日志", padding=5)
        frame_log.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        self.log = scrolledtext.ScrolledText(frame_log, height=10, font=("Consolas", 9))
        self.log.pack(fill=tk.BOTH, expand=True)

        self.data_rows = []  # [(行号, 订单号, 物流单号, 店铺, 收件人), ...]

    def log_msg(self, msg):
        self.log.insert(tk.END, f"[{datetime.now().strftime('%H:%M:%S')}] {msg}\n")
        self.log.see(tk.END)
        self.root.update_idletasks()

    def browse_file(self):
        path = filedialog.askopenfilename(
            title="选择出库计划单Excel",
            filetypes=[("Excel文件", "*.xlsx *.xls"), ("所有文件", "*.*")]
        )
        if path:
            self.file_var.set(path)

    def load_preview(self):
        filepath = self.file_var.get().strip()
        if not filepath:
            messagebox.showwarning("提示", "请先选择Excel文件")
            return
        if not os.path.exists(filepath):
            messagebox.showerror("错误", "文件不存在")
            return

        self.log_msg(f"正在加载: {filepath}")

        try:
            wb = openpyxl.load_workbook(filepath, data_only=True)
            ws = wb.active

            # 找列名
            header_row = 1
            col_map = {}  # {列名: 列号}
            for col in range(1, ws.max_column + 1):
                val = str(ws.cell(row=header_row, column=col).value or "").strip()
                if val:
                    col_map[val] = col
                    # 模糊匹配
                    if "原始订单号" in val:
                        col_map["原始订单号"] = col
                    if "物流单号" in val:
                        col_map["物流单号"] = col
                    if "店铺" in val and len(val) <= 3:
                        col_map["店铺"] = col
                    if "收件人" in val:
                        col_map["收件人姓名"] = col

            if "原始订单号" not in col_map:
                messagebox.showerror("错误", "未找到「原始订单号」列\n发现的列: " + ", ".join(col_map.keys()))
                return
            if "物流单号" not in col_map:
                messagebox.showerror("错误", "未找到「物流单号」列\n发现的列: " + ", ".join(col_map.keys()))
                return

            on_col = col_map["原始订单号"]
            wl_col = col_map["物流单号"]
            shop_col = col_map.get("店铺", None)
            name_col = col_map.get("收件人姓名", None)

            # 读取数据
            self.data_rows = []
            for row in range(2, ws.max_row + 1):
                on_val = str(ws.cell(row=row, column=on_col).value or "").strip()
                wl_val = str(ws.cell(row=row, column=wl_col).value or "").strip()
                shop = str(ws.cell(row=row, column=shop_col).value or "").strip() if shop_col else ""
                name = str(ws.cell(row=row, column=name_col).value or "").strip() if name_col else ""

                if not on_val:
                    continue

                # 处理逗号分隔的多订单号
                nums = [n.strip() for n in on_val.split(",") if n.strip()]
                for n in nums:
                    self.data_rows.append((row, n, wl_val, shop, name))

            wb.close()

            # 显示预览
            for item in self.tree.get_children():
                self.tree.delete(item)
            for i, (row, onum, wl, shop, name) in enumerate(self.data_rows, 1):
                self.tree.insert("", tk.END, values=(i, onum, wl, shop, name))

            empty_wl = sum(1 for r in self.data_rows if not r[2])
            self.log_msg(f"加载完成: {len(self.data_rows)} 条记录")
            if empty_wl:
                self.log_msg(f"⚠ 其中 {empty_wl} 条物流单号为空，将跳过")

            self.btn_run.config(state=tk.NORMAL)
            self.lbl_progress.config(text=f"共 {len(self.data_rows)} 条")

        except Exception as e:
            self.log_msg(f"加载失败: {e}")
            messagebox.showerror("加载错误", str(e))

    def start_update(self):
        if not self.data_rows:
            messagebox.showwarning("提示", "请先加载数据")
            return

        answer = messagebox.askyesno(
            "确认更新",
            f"即将对 {len(self.data_rows)} 条订单调用本平台接口更新快递信息。\n\n"
            f"快递公司: {EXPRESS_NAME}\n"
            f"快递ID: {EXPRESS_ID}\n"
            f"物流单号为空的条目将自动跳过。\n\n确认执行？"
        )
        if not answer:
            return

        self.btn_load.config(state=tk.DISABLED)
        self.btn_run.config(state=tk.DISABLED)
        self.progress["maximum"] = len(self.data_rows)
        self.progress["value"] = 0

        threading.Thread(target=self._do_update, daemon=True).start()

    def _do_update(self):
        success = 0
        failed = 0
        skipped = 0

        for i, (row, onum, wl, shop, name) in enumerate(self.data_rows):
            if not wl:
                self.log_msg(f"[{i+1}/{len(self.data_rows)}] ⊘ 跳过 {onum} → 物流单号为空")
                skipped += 1
                self.progress["value"] = i + 1
                self.lbl_progress.config(text=f"{i+1}/{len(self.data_rows)}")
                continue

            send_body = {
                "order_num": onum,
                "express_id": EXPRESS_ID,
                "express_name": EXPRESS_NAME,
                "express_number": wl,
            }

            try:
                resp = requests.post(
                    f"{BASE_URL}/shop-admin/order/send",
                    headers=HEADERS,
                    json=send_body,
                    timeout=30
                )
                data = resp.json()
                code = data.get("code", -1)
                msg = data.get("msg", "")

                if code == 0:
                    self.log_msg(f"[{i+1}/{len(self.data_rows)}] ✓ {onum} → {wl} 更新成功")
                    success += 1
                else:
                    self.log_msg(f"[{i+1}/{len(self.data_rows)}] ✗ {onum} → 失败: {msg} ({send_body.get('express_number')})")
                    failed += 1

            except Exception as e:
                self.log_msg(f"[{i+1}/{len(self.data_rows)}] ✗ {onum} → 异常: {e}")
                failed += 1

            self.progress["value"] = i + 1
            self.lbl_progress.config(text=f"{i+1}/{len(self.data_rows)}")

        self.log_msg(f"\n===== 更新完成 =====")
        self.log_msg(f"成功: {success} | 失败: {failed} | 跳过: {skipped} | 总计: {len(self.data_rows)}")

        self.btn_load.config(state=tk.NORMAL)
        self.btn_run.config(state=tk.NORMAL)

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    App().run()
