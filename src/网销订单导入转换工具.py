# -*- coding: utf-8 -*-
"""
网销订单导入转换工具 - 最终版
功能：将来源订单Excel按字段映射关系转换为网销订单导入模板格式
作者：AI Assistant
日期：2026-06-08
"""

import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from datetime import datetime

try:
    import openpyxl
except ImportError:
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl", "-q"])
    import openpyxl

# ============================================================
# 配置区
# ============================================================
TEMPLATE_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "assets", "网销订单导入模板.xlsx")

# 固定值映射：模板列名（去掉*号） → 固定填入的值
FIXED_VALUES = {
    "仓库": "示例仓库",
    "交易类型": "担保交易",
    "物流": "天猫中通",
    "发票类型": "无需发票",
    "客服备注": "平台渠道",
    "是否为赠品": "否",
}

# 字段映射：模板列名（去掉*号） → 来源表列名
FIELD_MAPPING = {
    "店铺": "商铺名称",
    "订单编号": "订单编号",
    "客户网名": "收货人",
    "姓名": "收货人",
    "手机号": "收货人手机号",
    "省市区/县": "省市区",
    "详细地址": "收货地址",
    "支付方式": "支付方式",
    "支付单号": "支付流水号",
    "邮费": "运费",
    "付款时间": "支付时间",
    "货品sku编码": "规格编码",
    "基本单位数量": "购买数量",
    "售价": "实付金额",
}

# 模板表头所在行（1-based，第1行为合并单元格规则说明，第2行为表头）
TEMPLATE_HEADER_ROW = 2
# 数据起始行（1-based）
DATA_START_ROW = 3


# ============================================================
# 核心转换逻辑
# ============================================================
def validate_columns(source_columns, mapping):
    """检查来源表是否包含所有必需的映射列"""
    source_set = set(source_columns)
    required = set(mapping.values())
    missing = required - source_set
    return list(missing)


def convert(source_path, output_path, progress_callback=None):
    """执行转换"""
    import shutil

    # 1. 检查模板文件
    if not os.path.exists(TEMPLATE_PATH):
        raise FileNotFoundError(f"模板文件不存在：{TEMPLATE_PATH}")

    # 2. 读取来源表
    if progress_callback:
        progress_callback("正在读取来源表...")
    wb_source = openpyxl.load_workbook(source_path, data_only=True)
    ws_source = wb_source.active

    # 获取来源表列名（第一行）
    source_headers = []
    for col in range(1, ws_source.max_column + 1):
        val = ws_source.cell(row=1, column=col).value
        source_headers.append(str(val).strip() if val else "")

    # 3. 校验必填映射列
    if progress_callback:
        progress_callback("正在校验字段...")
    missing = validate_columns(source_headers, FIELD_MAPPING)
    if missing:
        raise ValueError(
            f"来源表中缺少以下必需列：\n\n" +
            "\n".join(f"  · {col}" for col in missing) +
            f"\n\n来源表实际列名（共{len(source_headers)}列）：\n" +
            "\n".join(f"  {i+1}. {h}" for i, h in enumerate(source_headers))
        )

    # 构建来源表列名→列索引映射（处理同名列，取第一个匹配）
    header_index = {}
    for idx, h in enumerate(source_headers):
        if h and h not in header_index:
            header_index[h] = idx  # 0-based

    # 4. 复制模板文件到输出路径（保留格式、合并单元格等）
    if progress_callback:
        progress_callback("正在复制模板...")
    shutil.copy2(TEMPLATE_PATH, output_path)

    # 5. 打开输出文件准备写入数据
    if progress_callback:
        progress_callback("正在获取模板表头...")
    wb_out = openpyxl.load_workbook(output_path)
    ws_out = wb_out.active

    # 获取模板列名（第2行），避开合并单元格导致的超大max_column
    # 先扫描表头行找到真实列数（遇到连续空列停止）
    template_headers = []
    max_col = 0
    for col in range(1, ws_out.max_column + 1):
        val = ws_out.cell(row=TEMPLATE_HEADER_ROW, column=col).value
        if val is not None:
            template_headers.append(str(val).strip())
            max_col = col
        elif template_headers:
            # 表头已开始读取，遇到空值继续（可能有空列）
            template_headers.append("")
        else:
            # 表头还没开始就遇到空列，跳过
            continue

    # 截断到实际列数
    real_max_col = max_col
    if real_max_col == 0:
        raise ValueError(f"模板文件表头行（第{TEMPLATE_HEADER_ROW}行）未找到列名，请检查模板文件")

    # 构建模板列名→列索引（去掉表头中的 * 号再匹配）
    template_index = {}
    for idx, h in enumerate(template_headers):
        if h:
            clean_name = h.lstrip("*").strip()
            template_index[clean_name] = idx  # 0-based

    # 6. 逐行转换数据
    total_rows = ws_source.max_row - 1  # 减去表头
    processed = 0

    for src_row in range(2, ws_source.max_row + 1):
        out_row = DATA_START_ROW + (src_row - 2)

        # 读取来源行数据
        row_data = {}
        for col_idx in range(ws_source.max_column):
            val = ws_source.cell(row=src_row, column=col_idx + 1).value
            header = source_headers[col_idx]
            if header:
                row_data[header] = val

        # 填充模板各列
        for template_col, col_idx in template_index.items():
            out_col = col_idx + 1

            if template_col in FIXED_VALUES:
                # 固定值
                ws_out.cell(row=out_row, column=out_col).value = FIXED_VALUES[template_col]
            elif template_col in FIELD_MAPPING:
                # 字段映射
                src_col = FIELD_MAPPING[template_col]
                if src_col in header_index:
                    ws_out.cell(row=out_row, column=out_col).value = row_data.get(src_col, "")
                else:
                    ws_out.cell(row=out_row, column=out_col).value = ""
            # else: 留空（不在映射中的列不填）

        processed += 1
        if progress_callback and processed % 50 == 0:
            progress_callback(f"正在转换... {processed}/{total_rows}")

    # 7. 保存
    if progress_callback:
        progress_callback("正在保存文件...")
    wb_out.save(output_path)
    wb_source.close()
    wb_out.close()

    return processed


# ============================================================
# GUI 界面
# ============================================================
class ConverterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("网销订单导入转换工具")
        self.root.geometry("620x520")
        self.root.resizable(False, False)

        # 样式
        style = ttk.Style()
        style.theme_use("clam")

        # 主框架
        main_frame = ttk.Frame(root, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 标题
        title = ttk.Label(main_frame, text="网销订单导入转换工具", font=("Microsoft YaHei", 14, "bold"))
        title.pack(pady=(0, 20))

        # 说明文字
        desc = ttk.Label(
            main_frame,
            text="将本平台等来源订单Excel自动转换为网销订单导入模板格式",
            font=("Microsoft YaHei", 9),
            foreground="#666",
        )
        desc.pack(pady=(0, 20))

        # 来源文件选择
        src_frame = ttk.LabelFrame(main_frame, text="步骤1：选择来源订单文件", padding=10)
        src_frame.pack(fill=tk.X, pady=(0, 10))

        src_row = ttk.Frame(src_frame)
        src_row.pack(fill=tk.X)
        self.src_path_var = tk.StringVar()
        ttk.Entry(src_row, textvariable=self.src_path_var, font=("Microsoft YaHei", 9)).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8)
        )
        ttk.Button(src_row, text="浏览...", command=self.select_source).pack(side=tk.RIGHT)

        # 输出路径选择
        out_frame = ttk.LabelFrame(main_frame, text="步骤2：选择保存位置", padding=10)
        out_frame.pack(fill=tk.X, pady=(0, 10))

        out_row = ttk.Frame(out_frame)
        out_row.pack(fill=tk.X)
        self.out_path_var = tk.StringVar()
        ttk.Entry(out_row, textvariable=self.out_path_var, font=("Microsoft YaHei", 9)).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8)
        )
        ttk.Button(out_row, text="浏览...", command=self.select_output).pack(side=tk.RIGHT)

        # 执行按钮
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(pady=(0, 15))
        self.run_btn = ttk.Button(btn_frame, text="开始转换", command=self.run_conversion, width=20)
        self.run_btn.pack()

        # 状态日志
        log_frame = ttk.LabelFrame(main_frame, text="运行日志", padding=8)
        log_frame.pack(fill=tk.BOTH, expand=True)

        self.log_text = tk.Text(
            log_frame,
            height=10,
            font=("Consolas", 9),
            wrap=tk.WORD,
            state=tk.DISABLED,
            bg="#1e1e1e",
            fg="#d4d4d4",
            insertbackground="white",
        )
        scrollbar = ttk.Scrollbar(log_frame, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)

        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

    def log(self, msg, tag=None):
        """写入日志"""
        self.log_text.configure(state=tk.NORMAL)
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert(tk.END, f"[{timestamp}] {msg}\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)
        self.root.update()

    def select_source(self):
        path = filedialog.askopenfilename(
            title="选择来源订单文件",
            filetypes=[("Excel文件", "*.xlsx *.xls"), ("所有文件", "*.*")],
        )
        if path:
            self.src_path_var.set(path)
            # 自动生成默认输出路径
            dir_name = os.path.dirname(path)
            base = os.path.splitext(os.path.basename(path))[0]
            default_out = os.path.join(dir_name, f"{base}_导入模板.xlsx")
            if not self.out_path_var.get():
                self.out_path_var.set(default_out)

    def select_output(self):
        path = filedialog.asksaveasfilename(
            title="保存转换结果",
            defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")],
        )
        if path:
            self.out_path_var.set(path)

    def run_conversion(self):
        src = self.src_path_var.get().strip()
        dst = self.out_path_var.get().strip()

        # 校验
        if not src:
            messagebox.showwarning("提示", "请先选择来源订单文件")
            return
        if not dst:
            messagebox.showwarning("提示", "请选择保存位置")
            return
        if not os.path.exists(src):
            messagebox.showerror("错误", f"来源文件不存在：\n{src}")
            return

        # 禁用按钮
        self.run_btn.configure(state=tk.DISABLED, text="转换中...")
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete(1.0, tk.END)
        self.log_text.configure(state=tk.DISABLED)

        try:
            self.log(f"来源文件: {src}")
            self.log(f"输出路径: {dst}")
            self.log(f"模板文件: {TEMPLATE_PATH}")
            self.log("-" * 50)

            count = convert(src, dst, progress_callback=self.log)

            self.log("-" * 50)
            self.log(f"转换完成！共处理 {count} 条订单数据")
            self.log(f"文件已保存至: {dst}")

            messagebox.showinfo(
                "转换成功",
                f"共转换 {count} 条订单数据\n\n文件已保存至：\n{dst}",
            )

        except FileNotFoundError as e:
            self.log(f"[错误] {e}")
            messagebox.showerror("错误", str(e))
        except ValueError as e:
            self.log(f"[错误] {e}")
            messagebox.showerror("字段校验失败", str(e))
        except Exception as e:
            self.log(f"[异常] {type(e).__name__}: {e}")
            messagebox.showerror("转换失败", f"发生错误：\n{str(e)}")
        finally:
            self.run_btn.configure(state=tk.NORMAL, text="开始转换")


# ============================================================
# 入口
# ============================================================
if __name__ == "__main__":
    root = tk.Tk()
    app = ConverterApp(root)
    root.mainloop()
