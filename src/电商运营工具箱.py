# -*- coding: utf-8 -*-
"""
电商运营工具箱
功能：
  标签1 - 订单导入转换：将本平台等来源订单Excel自动转换为网销订单导入模板格式
  标签2 - 快递批量更新：读取出库计划单Excel，批量更新本平台订单的快递信息
  标签3 - Token解析：从浏览器F12抓包内容中解析JWT Token，自动更新配置
作者：AI Assistant
日期：2026-06-09
"""

import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext
import threading
from datetime import datetime
import re
import json
import base64
import hashlib
import time
import uuid

try:
    import openpyxl
    import requests
    import certifi
except ImportError as e:
    print(f"导入模块失败: {e}")
    print("请确保已安装依赖：pip install openpyxl requests")
    input("按任意键退出...")
    sys.exit(1)

# 修复PyInstaller打包后的证书路径问题
import os
import sys
if getattr(sys, 'frozen', False):
    # 打包后的exe，需要设置证书路径
    import certifi
    cert_path = os.path.join(sys._MEIPASS, 'certifi', 'cacert.pem')
    if os.path.exists(cert_path):
        os.environ['REQUESTS_CA_BUNDLE'] = cert_path
        os.environ['SSL_CERT_FILE'] = cert_path
    else:
        # 如果找不到证书文件，使用certifi的默认路径
        os.environ['REQUESTS_CA_BUNDLE'] = certifi.where()
        os.environ['SSL_CERT_FILE'] = certifi.where()


# ============================================================
# 全局配置
# ============================================================

def get_template_path():
    """获取模板文件路径（支持 exe 内嵌和源码运行两种模式）"""
    if getattr(sys, 'frozen', False):
        # 打包后的 exe，模板内嵌在 sys._MEIPASS 中
        return os.path.join(sys._MEIPASS, "网销订单导入模板.xlsx")
    else:
        # 源码运行，模板位于 ../assets 目录
        return os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "assets", "网销订单导入模板.xlsx")

TEMPLATE_PATH = get_template_path()

BASE_URL = "https://api.example.com"
SHOP_ID = 0
EXPRESS_ID = 6
EXPRESS_NAME = "中通快递"
# open-api 开放平台（写 express_name 用）
# Apifox 文档 (your-platform.apifox.cn) 鉴权域
OPENAPI_BASE = "https://openapi.example.com"
# express_id 6 (中通) 对应开放平台字典 code = "ZTO"
EXPRESS_CODE = "ZTO"

# 配置文件路径
CONFIG_FILE = "config.json"

# === 开放平台凭证（安全提示：禁止硬编码；通过环境变量 OPENAPI_APP_KEY / OPENAPI_APP_SECRET 注入）===
DEFAULT_APP_KEY    = os.environ.get("OPENAPI_APP_KEY", "")
DEFAULT_APP_SECRET = os.environ.get("OPENAPI_APP_SECRET", "")

def load_config():
    """加载配置，优先从配置文件读取，没有则创建默认

    特殊处理：app_key / app_secret 是"开发者凭证"（v3.2.1+），
    默认从环境变量 OPENAPI_APP_KEY / OPENAPI_APP_SECRET 读取（禁止硬编码到源码）。
    如果 JSON 里这俩字段为空（老 JSON / 缺失），会用环境变量值补上并回写磁盘。
    """
    import json
    default_config = {
        "jwt_token": "请在此处粘贴新的 JWT Token",
        "code": "YOUR_PLATFORM_CODE",
        "user_version": "1.2.9",
        "username": "YOUR_ACCOUNT",  # 登录账号
        "password": "YOUR_PASSWORD_MD5",  # 登录密码
        "last_refresh": None,  # 上次刷新时间
        "app_key": "",         # 开放平台 AppKey（写 express_name 用）
        "app_secret": "",      # 开放平台 AppSecret
    }

    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
                config = json.load(f)
                # 合并默认值
                for k, v in default_config.items():
                    if k not in config:
                        config[k] = v
        except:
            config = default_config.copy()
    else:
        config = default_config.copy()

    # === 自动补 AppKey / AppSecret（v3.2.1 新增）===
    # 缺失或为空 → 用环境变量中的默认值补上，并把整个 dict 回写磁盘
    if not config.get("app_key") or not config.get("app_secret"):
        config["app_key"] = DEFAULT_APP_KEY
        config["app_secret"] = DEFAULT_APP_SECRET
        try:
            with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
                json.dump(config, f, ensure_ascii=False, indent=2)
        except Exception:
            pass  # 写不进去也无所谓，下次启动还会重试

    return config

def save_config(config):
    """保存配置到文件"""
    import json
    with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
        json.dump(config, f, ensure_ascii=False, indent=2)

def auto_refresh_token():
    """自动刷新Token（模拟登录获取新Token）"""
    import json
    import time
    from datetime import datetime
    
    config = load_config()
    
    # 检查是否需要刷新（每24小时或Token无效时）
    need_refresh = False
    if config.get("last_refresh"):
        last_time = datetime.fromisoformat(config["last_refresh"])
        hours_diff = (datetime.now() - last_time).total_seconds() / 3600
        if hours_diff > 24:
            need_refresh = True
    else:
        need_refresh = True
    
    if not need_refresh:
        return config["jwt_token"]
    
    # 尝试自动登录获取新Token
    try:
        # 本平台登录接口
        login_url = "https://api.example.com/shop-admin/login"
        login_data = {
            "account": config["username"],
            "password": config["password"],
            "code": config.get("code", "YOUR_PLATFORM_CODE")
        }
        
        headers = {
            "content-type": "application/json",
            "user-version": config["user_version"]
        }
        
        import requests
        resp = requests.post(login_url, json=login_data, headers=headers, timeout=30)
        
        # 使用编码兼容解析
        try:
            content = resp.content.decode('utf-8')
        except UnicodeDecodeError:
            try:
                content = resp.content.decode('gbk')
            except UnicodeDecodeError:
                content = resp.content.decode('latin-1')
        data = json.loads(content)

        if resp.status_code == 200 and data.get("code") == 0 and "data" in data and "token" in data["data"]:
            new_token = data["data"]["token"]
            config["jwt_token"] = new_token
            config["last_refresh"] = datetime.now().isoformat()
            save_config(config)
            print(f"自动刷新Token成功: 账号={config['username']}")
            return new_token
        else:
            print(f"自动登录失败: [code={data.get('code')}] {data.get('msg','')}")
    except Exception as e:
        print(f"自动刷新Token异常: {e}")
    
    # 如果自动刷新失败，返回当前Token（可能已过期）
    return config["jwt_token"]

def get_api_headers():
    """动态获取API请求头（自动刷新Token）"""
    token = auto_refresh_token()
    config = load_config()
    headers = {
        "accept": "application/json, text/plain, */*",
        "authorization": f"Bearer {token}",
        "content-type": "application/json",
        "referrer": "https://admin.example.com/",
        "user-version": config["user_version"],
    }
    # code 头从 JWT payload 中自动提取，不同账号可能不同
    code_val = config.get("code", "")
    if code_val:
        headers["code"] = code_val
    return headers


# ============================================================
# 开放平台 (/open-api/*) 鉴权层
# ============================================================
import uuid
import time

def openapi_sign(body_obj, app_key, app_secret, nonce, timestamp):
    """
    按 Apifox 文档 (your-platform.apifox.cn/doc-3557348) 步骤 5-9：
    1. body JSON 去除空白字符 → compact JSON 字符串
    2. 把 app_key、body、nonce、timestamp 四个键值对按字典序排序
    3. 拼接格式：key1value1key2value2...（无 = 无 & 任何分隔符）
    4. app_secret 拼在排序后串的**前后**
    5. MD5
    """
    body_str = json.dumps(body_obj, ensure_ascii=False, separators=(',', ':'))
    pairs = {
        "app_key": app_key,
        "body": body_str,
        "nonce": nonce,
        "timestamp": str(timestamp),
    }
    sorted_concat = "".join(f"{k}{v}" for k, v in sorted(pairs.items()))
    sign_str = app_secret + sorted_concat + app_secret
    return hashlib.md5(sign_str.encode('utf-8')).hexdigest()


def openapi_call(path, body, config=None, method="POST"):
    """
    调用 /open-api/* 接口 (Apifox 文档标准)
    鉴权 4 参 (app_key/nonce/timestamp/sign) 放 query
    body 放请求体，**必须**与 sign 用的 compact JSON 字符串完全一致
    Returns: (success: bool, data: dict_or_None, error_msg: str)
    """
    if config is None:
        config = load_config()

    app_key = config.get("app_key", "")
    app_secret = config.get("app_secret", "")
    if not app_key or not app_secret:
        return False, None, "未配置 app_key / app_secret"

    # nonce 必须恰好 12 字符
    nonce = uuid.uuid4().hex[:12]
    ts = int(time.time())

    # 算 sign (body 必须先序列化为 compact JSON，再用于 sign 和请求体)
    body_compact = json.dumps(body, ensure_ascii=False, separators=(',', ':'))
    sign = openapi_sign(body, app_key, app_secret, nonce, ts)

    # 4 个鉴权参数放 query
    auth_params = {
        "app_key": app_key,
        "nonce": nonce,
        "timestamp": ts,
        "sign": sign,
    }

    url = f"{OPENAPI_BASE}{path}"
    try:
        if method.upper() == "POST":
            resp = requests.post(
                url,
                params=auth_params,
                data=body_compact.encode('utf-8'),
                headers={"Content-Type": "application/json;charset=UTF-8"},
                timeout=20,
            )
        else:
            resp = requests.get(url, params={**auth_params, **body}, timeout=20)
        try:
            text = resp.text
        except Exception:
            text = ""
        try:
            d = resp.json()
        except Exception:
            return False, None, f"HTTP {resp.status_code} 非JSON响应: {text[:200]}"
        if d.get("code") == 10000:
            return True, d.get("data", {}), ""
        # 常见错误码
        code = d.get("code")
        msg = d.get("msg", "未知错误")
        if isinstance(msg, dict):
            # 10010 校验错误：把字段错误拼成可读字符串
            parts = [f"{k}={v}" for k, v in msg.items()]
            msg = "; ".join(parts)
        return False, d, f"[code={code}] {msg}"
    except requests.exceptions.Timeout:
        return False, None, "请求超时"
    except Exception as e:
        return False, None, f"{type(e).__name__}: {e}"


def openapi_update_express(order_num, express_code, express_name, express_number):
    """
    调 /open-api/order/update 写 express_code + express_name
    Returns: (success, data, error_msg)
    """
    body = {
        "list": [{
            "order_num": str(order_num),
            "express_code": express_code,
            "express_name": express_name,
            "express_number": str(express_number),
            "express_update_time": int(time.time()),
        }]
    }
    return openapi_call("/open-api/order/update", body)


def openapi_test_auth():
    """
    调 /open-api/express/list 当探针，验证 app_key+sign 鉴权是否通
    Returns: (success, summary, error_msg)
    """
    config = load_config()
    body = {"page": 1, "page_size": 3}
    ok, data, err = openapi_call("/open-api/express/list", body, config)
    if ok:
        total = data.get("total", "?") if isinstance(data, dict) else "?"
        return True, f"鉴权通过，快递字典 total={total}", ""
    return False, None, err


# ============================================================
# 标签1：订单导入转换
# ============================================================
FIXED_VALUES = {
    "仓库": "示例仓库",
    "交易类型": "担保交易",
    "物流": "天猫中通",
    "发票类型": "无需发票",
    "客服备注": "平台渠道",
    "是否为赠品": "否",
    "店铺": "示例专营店",  # 新增固定店铺
}

FIELD_MAPPING = {
    # "店铺": "商铺名称",  # 已改为固定值，从映射中移除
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

TEMPLATE_HEADER_ROW = 2
DATA_START_ROW = 3


def validate_columns(source_columns, mapping):
    source_set = set(source_columns)
    required = set(mapping.values())
    missing = required - source_set
    return list(missing)


def convert_orders(source_path, output_path, progress_callback=None):
    import shutil

    if not os.path.exists(TEMPLATE_PATH):
        raise FileNotFoundError(f"模板文件不存在：{TEMPLATE_PATH}")

    if progress_callback:
        progress_callback("正在读取来源表...")
    wb_source = openpyxl.load_workbook(source_path, data_only=True)
    ws_source = wb_source.active

    source_headers = []
    for col in range(1, ws_source.max_column + 1):
        val = ws_source.cell(row=1, column=col).value
        source_headers.append(str(val).strip() if val else "")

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

    header_index = {}
    for idx, h in enumerate(source_headers):
        if h and h not in header_index:
            header_index[h] = idx

    if progress_callback:
        progress_callback("正在复制模板...")
    shutil.copy2(TEMPLATE_PATH, output_path)

    if progress_callback:
        progress_callback("正在获取模板表头...")
    wb_out = openpyxl.load_workbook(output_path)
    ws_out = wb_out.active

    template_headers = []
    max_col = 0
    for col in range(1, ws_out.max_column + 1):
        val = ws_out.cell(row=TEMPLATE_HEADER_ROW, column=col).value
        if val is not None:
            template_headers.append(str(val).strip())
            max_col = col
        elif template_headers:
            template_headers.append("")
        else:
            continue

    template_index = {}
    for idx, h in enumerate(template_headers):
        if h:
            clean_name = h.lstrip("*").strip()
            template_index[clean_name] = idx

    total_rows = ws_source.max_row - 1
    processed = 0

    for src_row in range(2, ws_source.max_row + 1):
        out_row = DATA_START_ROW + (src_row - 2)
        row_data = {}
        for col_idx in range(ws_source.max_column):
            val = ws_source.cell(row=src_row, column=col_idx + 1).value
            header = source_headers[col_idx]
            if header:
                row_data[header] = val

        for template_col, col_idx in template_index.items():
            out_col = col_idx + 1
            if template_col in FIXED_VALUES:
                ws_out.cell(row=out_row, column=out_col).value = FIXED_VALUES[template_col]
            elif template_col in FIELD_MAPPING:
                src_col = FIELD_MAPPING[template_col]
                if src_col in header_index:
                    ws_out.cell(row=out_row, column=out_col).value = row_data.get(src_col, "")
                else:
                    ws_out.cell(row=out_row, column=out_col).value = ""

        processed += 1
        if progress_callback and processed % 50 == 0:
            progress_callback(f"正在转换... {processed}/{total_rows}")

    if progress_callback:
        progress_callback("正在保存文件...")
    wb_out.save(output_path)
    wb_source.close()
    wb_out.close()

    return processed


class ConverterTab(ttk.Frame):
    def __init__(self, parent, log_func):
        super().__init__(parent)
        self.log = log_func

        frame = ttk.Frame(self, padding=15)
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frame, text="将本平台等来源订单 Excel 自动转换为网销订单导入模板格式",
                  font=("Microsoft YaHei", 9), foreground="#666").pack(pady=(0, 15))

        # 来源文件
        src_frame = ttk.LabelFrame(frame, text="步骤1：选择来源订单文件", padding=10)
        src_frame.pack(fill=tk.X, pady=(0, 10))
        src_row = ttk.Frame(src_frame)
        src_row.pack(fill=tk.X)
        self.src_var = tk.StringVar()
        ttk.Entry(src_row, textvariable=self.src_var, font=("Microsoft YaHei", 9)).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        ttk.Button(src_row, text="浏览...", command=self.select_source).pack(side=tk.RIGHT)

        # 输出路径
        out_frame = ttk.LabelFrame(frame, text="步骤2：选择保存位置", padding=10)
        out_frame.pack(fill=tk.X, pady=(0, 10))
        out_row = ttk.Frame(out_frame)
        out_row.pack(fill=tk.X)
        self.out_var = tk.StringVar()
        ttk.Entry(out_row, textvariable=self.out_var, font=("Microsoft YaHei", 9)).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        ttk.Button(out_row, text="浏览...", command=self.select_output).pack(side=tk.RIGHT)

        # 模板路径显示
        ttk.Label(frame, text=f"模板文件：{TEMPLATE_PATH}",
                  font=("Microsoft YaHei", 8), foreground="#999").pack(anchor=tk.W, pady=(0, 10))

        self.run_btn = ttk.Button(frame, text="开始转换", command=self.run_conversion, width=20)
        self.run_btn.pack(pady=(0, 10))

    def select_source(self):
        path = filedialog.askopenfilename(
            title="选择来源订单文件",
            filetypes=[("Excel文件", "*.xlsx *.xls"), ("所有文件", "*.*")])
        if path:
            self.src_var.set(path)
            if not self.out_var.get():
                dir_name = os.path.dirname(path)
                base = os.path.splitext(os.path.basename(path))[0]
                self.out_var.set(os.path.join(dir_name, f"{base}_导入模板.xlsx"))

    def select_output(self):
        path = filedialog.asksaveasfilename(
            title="保存转换结果", defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")])
        if path:
            self.out_var.set(path)

    def run_conversion(self):
        src = self.src_var.get().strip()
        dst = self.out_var.get().strip()

        if not src:
            messagebox.showwarning("提示", "请先选择来源订单文件")
            return
        if not dst:
            messagebox.showwarning("提示", "请选择保存位置")
            return
        if not os.path.exists(src):
            messagebox.showerror("错误", f"来源文件不存在：\n{src}")
            return

        self.run_btn.configure(state=tk.DISABLED, text="转换中...")
        try:
            self.log(f"[订单导入转换] 开始处理...")
            self.log(f"  来源: {src}")
            self.log(f"  输出: {dst}")
            count = convert_orders(src, dst, progress_callback=self.log)
            self.log(f"  转换完成！共处理 {count} 条订单数据")
            messagebox.showinfo("转换成功", f"共转换 {count} 条订单数据\n\n文件已保存至：\n{dst}")
        except FileNotFoundError as e:
            self.log(f"  [错误] {e}")
            messagebox.showerror("错误", str(e))
        except ValueError as e:
            self.log(f"  [错误] {e}")
            messagebox.showerror("字段校验失败", str(e))
        except Exception as e:
            self.log(f"  [异常] {type(e).__name__}: {e}")
            messagebox.showerror("转换失败", str(e))
        finally:
            self.run_btn.configure(state=tk.NORMAL, text="开始转换")


# ============================================================
# 标签2：快递批量更新
# ============================================================
class ExpressTab(ttk.Frame):
    def __init__(self, parent, log_func):
        super().__init__(parent)
        self.log = log_func
        self.data_rows = []
        self.config = load_config()

        frame = ttk.Frame(self, padding=15)
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frame, text="读取出库计划单 Excel，批量更新本平台订单的快递信息",
                  font=("Microsoft YaHei", 9), foreground="#666").pack(pady=(0, 15))

        # 文件选择
        file_frame = ttk.LabelFrame(frame, text="1. 选择出库计划单 Excel", padding=10)
        file_frame.pack(fill=tk.X, pady=(0, 8))
        file_row = ttk.Frame(file_frame)
        file_row.pack(fill=tk.X)
        ttk.Label(file_row, text="文件路径:").pack(side=tk.LEFT)
        self.file_var = tk.StringVar()
        ttk.Entry(file_row, textvariable=self.file_var, width=60).pack(side=tk.LEFT, padx=5)
        ttk.Button(file_row, text="浏览...", command=self.browse_file).pack(side=tk.LEFT)

        # 配置信息
        cfg_frame = ttk.LabelFrame(frame, text="2. 快递配置", padding=10)
        cfg_frame.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(cfg_frame, text=f"快递公司: {EXPRESS_NAME} (ID={EXPRESS_ID})  |  店铺ID: {SHOP_ID}").pack(anchor=tk.W)
        ttk.Label(cfg_frame, text="快递单号取自 Excel「物流单号」列 | 配置文件: config.json").pack(anchor=tk.W)

        # 按钮
        btn_frame = ttk.Frame(frame)
        btn_frame.pack(fill=tk.X, pady=(0, 8))
        self.btn_load = ttk.Button(btn_frame, text="加载并预览", command=self.load_preview)
        self.btn_load.pack(side=tk.LEFT, padx=5)
        self.btn_run = ttk.Button(btn_frame, text="开始更新", command=self.start_update, state=tk.DISABLED)
        self.btn_run.pack(side=tk.LEFT, padx=5)
        self.btn_refresh = ttk.Button(btn_frame, text="刷新Token", command=self.manual_refresh_token, width=12)
        self.btn_refresh.pack(side=tk.LEFT, padx=5)
        self.progress = ttk.Progressbar(btn_frame, mode="determinate", length=200)
        self.progress.pack(side=tk.LEFT, padx=10)
        self.lbl_progress = ttk.Label(btn_frame, text="")
        self.lbl_progress.pack(side=tk.LEFT)

        # 预览表格
        prev_frame = ttk.LabelFrame(frame, text="3. 预览数据", padding=5)
        prev_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 8))

        columns = ("#", "原始订单号", "物流单号", "店铺", "收件人")
        self.tree = ttk.Treeview(prev_frame, columns=columns, show="headings", height=6)
        self.tree.heading("#", text="#")
        self.tree.column("#", width=30, anchor=tk.CENTER)
        for col in columns[1:]:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=140)
        vsb = ttk.Scrollbar(prev_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)

    def browse_file(self):
        path = filedialog.askopenfilename(
            title="选择出库计划单Excel",
            filetypes=[("Excel文件", "*.xlsx *.xls"), ("所有文件", "*.*")])
        if path:
            self.file_var.set(path)

    def load_preview(self):
        filepath = self.file_var.get().strip()
        if not filepath or not os.path.exists(filepath):
            messagebox.showwarning("提示", "请选择有效的 Excel 文件")
            return

        self.log("[快递更新] 正在加载...")
        try:
            wb = openpyxl.load_workbook(filepath, data_only=True)
            ws = wb.active

            col_map = {}
            for col in range(1, ws.max_column + 1):
                val = str(ws.cell(row=1, column=col).value or "").strip()
                if not val:
                    continue
                col_map[val] = col
                if "原始订单号" in val:
                    col_map["原始订单号"] = col
                if "物流单号" in val:
                    col_map["物流单号"] = col
                if "店铺" in val and len(val) <= 3:
                    col_map["店铺"] = col
                if "收件人" in val:
                    col_map["收件人姓名"] = col

            for key in ["原始订单号", "物流单号"]:
                if key not in col_map:
                    messagebox.showerror("错误", f"未找到「{key}」列\n\n已发现列: " + ", ".join(col_map.keys()))
                    return

            on_col = col_map["原始订单号"]
            wl_col = col_map["物流单号"]
            shop_col = col_map.get("店铺")
            name_col = col_map.get("收件人姓名")

            self.data_rows = []
            for row in range(2, ws.max_row + 1):
                on_val = str(ws.cell(row=row, column=on_col).value or "").strip()
                wl_val = str(ws.cell(row=row, column=wl_col).value or "").strip()
                shop = str(ws.cell(row=row, column=shop_col).value or "").strip() if shop_col else ""
                name = str(ws.cell(row=row, column=name_col).value or "").strip() if name_col else ""
                if not on_val:
                    continue
                for n in [x.strip() for x in on_val.split(",") if x.strip()]:
                    self.data_rows.append((row, n, wl_val, shop, name))
            wb.close()

            for item in self.tree.get_children():
                self.tree.delete(item)
            for i, (r, onum, wl, shop, name) in enumerate(self.data_rows, 1):
                self.tree.insert("", tk.END, values=(i, onum, wl, shop, name))

            empty_wl = sum(1 for d in self.data_rows if not d[2])
            self.log(f"  加载完成: {len(self.data_rows)} 条" + (f", 其中 {empty_wl} 条物流单号为空" if empty_wl else ""))
            self.btn_run.config(state=tk.NORMAL)
            self.lbl_progress.config(text=f"共 {len(self.data_rows)} 条")

        except Exception as e:
            self.log(f"  [错误] {e}")
            messagebox.showerror("加载错误", str(e))
    
    def manual_refresh_token(self):
        """手动刷新Token按钮"""
        try:
            # 强制刷新
            config = load_config()
            config["last_refresh"] = None  # 强制刷新
            save_config(config)
            
            # 调用自动刷新
            new_token = auto_refresh_token()
            
            if new_token and new_token != "请在此处粘贴新的 JWT Token":
                messagebox.showinfo("成功", "Token已刷新！")
                self.lbl_progress.config(text="Token已刷新")
                self.log("  ✅ Token已自动刷新")
            else:
                messagebox.showwarning("提示", "自动刷新失败，请手动更新配置文件中的Token")
                self.log("  ⚠ 自动刷新失败，请手动更新Token")
        except Exception as e:
            messagebox.showerror("错误", f"刷新Token失败: {str(e)}")
            self.log(f"  ❌ Token刷新失败: {e}")

    def start_update(self):
        if not self.data_rows:
            messagebox.showwarning("提示", "请先加载数据")
            return

        ans = messagebox.askyesno("确认更新",
            f"即将对 {len(self.data_rows)} 条订单调用本平台接口更新快递信息。\n\n"
            f"快递: {EXPRESS_NAME} (ID={EXPRESS_ID})\n物流单号为空将自动跳过。\n\n确认执行？")
        if not ans:
            return

        self.btn_load.config(state=tk.DISABLED)
        self.btn_run.config(state=tk.DISABLED)
        self.progress["maximum"] = len(self.data_rows)
        self.progress["value"] = 0
        threading.Thread(target=self._do_update, daemon=True).start()

    def _do_update(self):
        success = failed = skipped = 0
        
        # 自动刷新Token
        try:
            token = auto_refresh_token()
            headers = get_api_headers()
        except Exception as e:
            self.log(f"  ⚠ Token刷新失败: {e}")
            self.btn_load.config(state=tk.NORMAL)
            self.btn_run.config(state=tk.NORMAL)
            return
        
        # 测试Token有效性（使用无需订单权限的店铺信息接口）
        try:
            test_resp = requests.get(f"{BASE_URL}/shop-admin/shop/info", headers=headers, 
                                    params={"shop_id": SHOP_ID}, timeout=10)
            
            # 使用相同的编码处理逻辑
            try:
                content = test_resp.content.decode('utf-8')
            except UnicodeDecodeError:
                try:
                    content = test_resp.content.decode('gbk')
                except UnicodeDecodeError:
                    content = test_resp.content.decode('latin-1')
            
            if test_resp.status_code == 200:
                test_data = json.loads(content)
                test_code = test_data.get("code")
                test_msg = test_data.get("msg", "")
                if test_code == 401 and ("缺少用户标识" in test_msg or "非法操作" in test_msg):
                    self.log(f"  ⚠ Token校验失败 [code={test_code}] {test_msg}")
                    cfg = load_config()
                    self.log(f"    提示：该账号({cfg.get('username','未知')})可能没有API操作权限，请联系管理员确认")
                    self.btn_load.config(state=tk.NORMAL)
                    self.btn_run.config(state=tk.NORMAL)
                    return
                elif test_code != 0:
                    self.log(f"  ⚠ Token校验告警 [code={test_code}] {test_msg}，将继续尝试更新")
            else:
                self.log(f"  ⚠ Token校验失败 [HTTP={test_resp.status_code}]")
                self.btn_load.config(state=tk.NORMAL)
                self.btn_run.config(state=tk.NORMAL)
                return
        except Exception as e:
            self.log(f"  ⚠ Token校验异常: {e}")
        
        for i, (row, onum, wl, shop, name) in enumerate(self.data_rows):
            if not wl:
                self.log(f"  [{i+1}/{len(self.data_rows)}] ⊘ 跳过 {onum}（物流单号为空）")
                skipped += 1
            else:
                try:
                    resp = requests.post(f"{BASE_URL}/shop-admin/order/send", headers=headers, json={
                        "order_num": onum, "shop_id": SHOP_ID,
                        "express_id": EXPRESS_ID,
                        "express_name": EXPRESS_NAME, "express_number": wl
                    }, timeout=30)
                    
                    # 彻底解决编码问题：使用resp.content获取原始字节，然后尝试多种编码
                    try:
                        # 先尝试UTF-8解码
                        content = resp.content.decode('utf-8')
                    except UnicodeDecodeError:
                        # 如果UTF-8失败，尝试GBK（常见中文编码）
                        try:
                            content = resp.content.decode('gbk')
                        except UnicodeDecodeError:
                            # 如果都失败，使用latin-1（不会失败）
                            content = resp.content.decode('latin-1')
                    
                    d = json.loads(content)
                    if d.get("code") == 0:
                        # shop-admin 成功，再调 /open-api/order/update 补 express_name
                        name_ok, name_err = False, "未配置 app_key"
                        try:
                            cfg = load_config()
                            if cfg.get("app_key") and cfg.get("app_secret"):
                                ok, _, err = openapi_update_express(
                                    onum, EXPRESS_CODE, EXPRESS_NAME, wl)
                                if ok:
                                    name_ok = True
                                    name_err = ""
                                else:
                                    name_err = err
                        except Exception as e:
                            name_err = f"{type(e).__name__}: {e}"

                        if name_ok:
                            self.log(f"  [{i+1}/{len(self.data_rows)}] ✓ {onum} (express_name 已补)")
                        else:
                            self.log(f"  [{i+1}/{len(self.data_rows)}] ✓ {onum} ⚠ name 未补: {name_err}")
                        success += 1
                    else:
                        msg = d.get('msg','')
                        code = d.get('code','?')
                        self.log(f"  [{i+1}/{len(self.data_rows)}] ✗ {onum} → [code={code}] {msg} | 返回体: {json.dumps(d, ensure_ascii=False)}")
                        failed += 1
                except Exception as e:
                    self.log(f"  [{i+1}/{len(self.data_rows)}] ✗ {onum} → {e}")
                    failed += 1

            self.progress["value"] = i + 1
            self.lbl_progress.config(text=f"{i+1}/{len(self.data_rows)}")

        self.log(f"  更新完成: 成功 {success} | 失败 {failed} | 跳过 {skipped} | 总计 {len(self.data_rows)}")
        self.btn_load.config(state=tk.NORMAL)
        self.btn_run.config(state=tk.NORMAL)


# ============================================================
# Token解析标签页（从F12抓包内容中解析JWT Token）
# ============================================================
class TokenParserTab(ttk.Frame):
    def __init__(self, parent, log_callback):
        super().__init__(parent)
        self.log = log_callback

        # 说明文字
        ttk.Label(self, text="将浏览器 F12 → Console 复制的内容粘贴到下方文本框中，点击「解析Token」",
                  font=("Microsoft YaHei", 9)).pack(anchor=tk.W, pady=(10, 5))

        # 文本框滚动区域
        text_frame = ttk.Frame(self)
        text_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        self.text_area = tk.Text(text_frame, font=("Consolas", 9), bg="#1e1e1e", fg="#d4d4d4",
                                  insertbackground="white", wrap=tk.WORD)
        scrollbar = ttk.Scrollbar(text_frame, orient=tk.VERTICAL, command=self.text_area.yview)
        self.text_area.configure(yscrollcommand=scrollbar.set)

        self.text_area.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 按钮行
        btn_frame = ttk.Frame(self)
        btn_frame.pack(fill=tk.X, padx=10, pady=(5, 10))

        self.btn_parse = ttk.Button(btn_frame, text="🔍 解析 Token", command=self._parse_token)
        self.btn_parse.pack(side=tk.LEFT, padx=(0, 10))

        self.btn_clear = ttk.Button(btn_frame, text="清空", command=self._clear_text)
        self.btn_clear.pack(side=tk.LEFT)

        self.btn_paste = ttk.Button(btn_frame, text="从剪贴板粘贴", command=self._paste_from_clipboard)
        self.btn_paste.pack(side=tk.LEFT, padx=10)

        # Token信息显示区
        info_frame = ttk.LabelFrame(self, text="当前Token信息", padding=5)
        info_frame.pack(fill=tk.X, padx=10, pady=(0, 10))

        self.token_info = tk.Text(info_frame, height=6, font=("Consolas", 9),
                                   bg="#2d2d2d", fg="#4ec9b0", state=tk.DISABLED, wrap=tk.WORD)
        self.token_info.pack(fill=tk.BOTH, expand=True)

        # 开放平台 AppKey 信息区
        openapi_frame = ttk.LabelFrame(self, text="开放平台 AppKey（写 express_name 用）", padding=5)
        openapi_frame.pack(fill=tk.X, padx=10, pady=(0, 10))

        self.openapi_info = tk.Text(openapi_frame, height=4, font=("Consolas", 9),
                                     bg="#2d2d2d", fg="#9cdcfe", state=tk.DISABLED, wrap=tk.WORD)
        self.openapi_info.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        openapi_btn_frame = ttk.Frame(openapi_frame)
        openapi_btn_frame.pack(side=tk.RIGHT, padx=(5, 0), anchor=tk.N)
        self.btn_test_openapi = ttk.Button(openapi_btn_frame, text="🔑 测试 open-api 鉴权",
                                            command=self._test_openapi, width=22)
        self.btn_test_openapi.pack(pady=(0, 5))
        self.btn_show_openapi = ttk.Button(openapi_btn_frame, text="显示 AppKey 信息",
                                            command=self._show_openapi_info, width=22)
        self.btn_show_openapi.pack()

        # 初始化显示当前Token信息
        self._show_current_token()
        self._show_openapi_info()

    def _clear_text(self):
        self.text_area.delete(1.0, tk.END)

    def _paste_from_clipboard(self):
        try:
            content = self.master.master.clipboard_get()
            self.text_area.delete(1.0, tk.END)
            self.text_area.insert(1.0, content)
            self.log("已从剪贴板粘贴内容")
        except Exception as e:
            self.log(f"剪贴板读取失败: {e}")

    def _show_current_token(self):
        config = load_config()
        token = config.get("jwt_token", "")

        self.token_info.config(state=tk.NORMAL)
        self.token_info.delete(1.0, tk.END)

        if token and token != "请在此处粘贴新的 JWT Token":
            self._display_token_info(token)
        else:
            self.token_info.insert(tk.END, "暂无有效Token，请在下方粘贴抓包内容并解析。")

        self.token_info.config(state=tk.DISABLED)

    def _display_token_info(self, token):
        """解析并显示Token信息"""
        try:
            parts = token.split('.')
            if len(parts) != 3:
                self.token_info.insert(tk.END, "Token格式无效（非标准JWT格式）\n")
                return

            # 解码payload (URL-safe Base64)
            payload = parts[1]
            decoded = base64.urlsafe_b64decode(payload + '==').decode('utf-8', errors='ignore')
            data = json.loads(decoded)

            self.token_info.insert(tk.END, f"账号: {data.get('account', 'N/A')}\n")
            self.token_info.insert(tk.END, f"姓名: {data.get('realname', 'N/A')}\n")
            self.token_info.insert(tk.END, f"电话: {data.get('phone', 'N/A')}\n")
            self.token_info.insert(tk.END, f"店铺ID: {data.get('shop_id', 'N/A')}\n")
            self.token_info.insert(tk.END, f"平台码: {data.get('code', 'N/A')}\n")
            # 输出JWT全部字段（调试用）
            self.token_info.insert(tk.END, f"--- 完整Payload ---\n")
            for k, v in sorted(data.items()):
                if k not in ('password',):
                    self.token_info.insert(tk.END, f"  {k}: {v}\n")

            exp = data.get('exp', 0)
            if exp:
                from datetime import datetime
                exp_time = datetime.fromtimestamp(exp)
                now = datetime.now()
                remaining = exp_time - now
                exp_str = exp_time.strftime("%Y-%m-%d %H:%M:%S")

                if remaining.total_seconds() > 0:
                    total_h = remaining.total_seconds() / 3600
                    days = int(total_h // 24)
                    hours = int(total_h % 24)
                    mins = int(remaining.total_seconds() % 3600 / 60)
                    self.token_info.insert(tk.END, f"过期时间: {exp_str}\n")
                    if days > 0:
                        self.token_info.insert(tk.END, f"剩余有效: {days}天{hours}小时{mins}分钟 (√ 有效)\n")
                    elif hours > 0:
                        self.token_info.insert(tk.END, f"剩余有效: {hours}小时{mins}分钟 (√ 有效)\n")
                    else:
                        self.token_info.insert(tk.END, f"剩余有效: {mins}分钟 (√ 有效)\n")
                    self.token_info.insert(tk.END, f"Token: {token[:40]}...\n")
                else:
                    self.token_info.insert(tk.END, f"过期时间: {exp_str}\n")
                    self.token_info.insert(tk.END, f"✗ Token已过期\n")
            else:
                self.token_info.insert(tk.END, "过期时间: 未知\n")

        except Exception as e:
            self.token_info.insert(tk.END, f"Token解析异常: {e}\n")

    def _parse_token(self):
        content = self.text_area.get(1.0, tk.END).strip()
        if not content:
            messagebox.showwarning("提示", "请先粘贴F12抓包内容！")
            return

        # 搜索JWT Token（Bearer头格式）
        jwt_pattern = r'eyJ[a-zA-Z0-9_-]+\.[a-zA-Z0-9_-]+\.[a-zA-Z0-9_-]+'
        matches = re.findall(jwt_pattern, content)

        if not matches:
            self.log("未找到有效的JWT Token")
            messagebox.showerror("解析失败", "未在粘贴内容中找到JWT Token！\n\n请确保复制的是浏览器F12→Console标签页中显示的网络请求内容。")
            return

        # 去重
        seen = set()
        unique_tokens = []
        for token in matches:
            if token not in seen:
                seen.add(token)
                unique_tokens.append(token)

        self.log(f"找到 {len(unique_tokens)} 个不同的JWT Token")

        # 筛选有效Token（未过期）
        valid_tokens = []
        now = datetime.now()

        for token in unique_tokens:
            try:
                parts = token.split('.')
                if len(parts) != 3:
                    continue

                payload = parts[1]
                decoded = base64.urlsafe_b64decode(payload + '==').decode('utf-8', errors='ignore')
                data = json.loads(decoded)

                exp = data.get('exp', 0)
                exp_time = datetime.fromtimestamp(exp) if exp else None

                if exp_time and exp_time > now:
                    valid_tokens.append({
                        'token': token,
                        'exp': exp_time,
                        'account': data.get('account', ''),
                        'realname': data.get('realname', ''),
                        'phone': data.get('phone', ''),
                        'shop_id': data.get('shop_id', ''),
                        'password': data.get('password', ''),
                        'code': data.get('code', '')
                    })
            except:
                continue

        if not valid_tokens:
            # 如果都过期了，用最新的那个
            for token in unique_tokens:
                try:
                    parts = token.split('.')
                    if len(parts) != 3:
                        continue
                    payload = parts[1]
                    decoded = base64.urlsafe_b64decode(payload + '==').decode('utf-8', errors='ignore')
                    data = json.loads(decoded)
                    valid_tokens.append({
                        'token': token,
                        'exp': datetime.fromtimestamp(data.get('exp', 0)),
                        'account': data.get('account', ''),
                        'realname': data.get('realname', ''),
                        'phone': data.get('phone', ''),
                        'shop_id': data.get('shop_id', ''),
                        'password': data.get('password', ''),
                        'code': data.get('code', '')
                    })
                    break
                except:
                    continue

        if not valid_tokens:
            self.log("未找到有效的JWT Token")
            messagebox.showerror("解析失败", "找到JWT Token，但无法解析（可能已过期或格式异常）。")
            return

        # 按过期时间排序，选最晚过期的
        valid_tokens.sort(key=lambda x: x['exp'], reverse=True)
        best = valid_tokens[0]

        # 更新配置
        config = load_config()
        config["jwt_token"] = best['token']
        config["last_refresh"] = datetime.now().isoformat()
        if best.get('account'):
            config["username"] = best['account']
        if best.get('password'):
            config["password"] = best['password']
        # 从JWT提取code字段（不同账号可能不同）
        if best.get('code'):
            config["code"] = best['code']
        save_config(config)

        # 显示结果
        self.log(f"✓ Token更新成功！")
        self.log(f"  账号: {best['account']}")
        self.log(f"  姓名: {best['realname']}")
        self.log(f"  过期时间: {best['exp'].strftime('%Y-%m-%d %H:%M:%S')}")

        remaining = best['exp'] - now
        if remaining.total_seconds() > 0:
            total_h = remaining.total_seconds() / 3600
            days = int(total_h // 24)
            hours = int(total_h % 24)
            mins = int(remaining.total_seconds() % 3600 / 60)
            if days > 0:
                self.log(f"  剩余有效: {days}天{hours}小时{mins}分钟")
            elif hours > 0:
                self.log(f"  剩余有效: {hours}小时{mins}分钟")
            else:
                self.log(f"  剩余有效: {mins}分钟")

        # 更新Token信息显示
        self._show_current_token()

        messagebox.showinfo("成功",
            f"Token解析并更新成功！\n\n"
            f"账号：{best['account']}\n"
            f"姓名：{best['realname']}\n"
            f"过期时间：{best['exp'].strftime('%Y-%m-%d %H:%M:%S')}")

    def _show_openapi_info(self):
        """显示开放平台 AppKey 配置信息"""
        config = load_config()
        app_key = config.get("app_key", "")
        app_secret = config.get("app_secret", "")

        self.openapi_info.config(state=tk.NORMAL)
        self.openapi_info.delete(1.0, tk.END)
        if not app_key or not app_secret:
            self.openapi_info.insert(tk.END, "未配置 app_key / app_secret\n")
            self.openapi_info.insert(tk.END, "请编辑 config.json 加上这两个字段\n")
        else:
            self.openapi_info.insert(tk.END, f"AppKey:    {app_key}\n")
            self.openapi_info.insert(tk.END, f"AppSecret: {app_secret[:6]}...{app_secret[-4:]} (已脱敏)\n")
            self.openapi_info.insert(tk.END, f"快递字典:  {EXPRESS_ID} ({EXPRESS_NAME}) → {EXPRESS_CODE}\n")
            self.openapi_info.insert(tk.END, f"开放域名:  {OPENAPI_BASE}\n")
        self.openapi_info.config(state=tk.DISABLED)

    def _test_openapi(self):
        """测试开放平台鉴权（探测 /open-api/express/list）"""
        config = load_config()
        if not config.get("app_key") or not config.get("app_secret"):
            messagebox.showwarning("未配置", "请先在 config.json 配 app_key / app_secret")
            return

        self.btn_test_openapi.config(state=tk.DISABLED, text="测试中...")
        self.log("[open-api] 开始测试鉴权...")
        try:
            ok, summary, err = openapi_test_auth()
            if ok:
                self.log(f"  ✅ {summary}")
                messagebox.showinfo("鉴权通过", f"✅ 开放平台鉴权通过！\n\n{summary}\n\n可正常写 express_name")
            else:
                self.log(f"  ❌ 鉴权失败: {err}")
                # 常见错误给点建议
                hint = ""
                if "10014" in err or "非法IP" in err:
                    hint = "\n\n【可能原因】\n本机出口 IP 未加入 AppKey 白名单。\n请把出口 IP 报给平台实施同学加白。"
                elif "10010" in err:
                    hint = "\n\n【可能原因】\n签名参数错误。检查 app_key / app_secret 是否正确。"
                messagebox.showerror("鉴权失败", f"❌ 开放平台鉴权失败：\n\n{err}{hint}")
        except Exception as e:
            self.log(f"  ❌ 异常: {e}")
            messagebox.showerror("异常", f"测试异常：\n{type(e).__name__}: {e}")
        finally:
            self.btn_test_openapi.config(state=tk.NORMAL, text="🔑 测试 open-api 鉴权")


# ============================================================
# 主窗口
# ============================================================
class MainApp:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("电商运营工具箱")
        self.root.geometry("820x680")
        self.root.resizable(True, True)

        # 标题栏
        header = ttk.Frame(self.root)
        header.pack(fill=tk.X, padx=10, pady=(10, 0))
        ttk.Label(header, text="电商运营工具箱",
                  font=("Microsoft YaHei", 14, "bold")).pack(side=tk.LEFT)
        ttk.Label(header, text="v1.1 | 本平台专用",
                  font=("Microsoft YaHei", 8), foreground="#999").pack(side=tk.LEFT, padx=10)

        # 标签页
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        self.tab_converter = ConverterTab(self.notebook, self._log)
        self.tab_express = ExpressTab(self.notebook, self._log)
        self.tab_token = TokenParserTab(self.notebook, self._log)

        self.notebook.add(self.tab_converter, text="  订单导入转换  ")
        self.notebook.add(self.tab_express, text="  快递批量更新  ")
        self.notebook.add(self.tab_token, text="  Token解析  ")

        # 日志区
        log_frame = ttk.LabelFrame(self.root, text="运行日志", padding=5)
        log_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        self.log_text = scrolledtext.ScrolledText(
            log_frame, height=8, font=("Consolas", 9),
            bg="#1e1e1e", fg="#d4d4d4", insertbackground="white")
        self.log_text.pack(fill=tk.BOTH, expand=True)

    def _log(self, msg):
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert(tk.END, f"[{ts}] {msg}\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    MainApp().run()
