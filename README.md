# 电商运营工具箱（E-commerce Ops Toolkit）

基于 Python + Tkinter 的桌面运营工具集：**订单 Excel 导入转换**、**订单快递信息批量回传**、**JWT Token 解析**。无需安装 Office，单文件绿色运行，适合非技术运营同学使用。

> 所有平台地址、账号、店铺 ID 均已脱敏为示例值，凭证通过配置文件 / 环境变量注入，**源码中不包含任何真实密钥**。

## 功能

| 模块 | 说明 |
|------|------|
| 订单导入转换 | 将平台导出的订单 Excel 按字段映射转换为内部网销系统的导入模板，自动填充固定字段，缺列时给出明确报错 |
| 快递批量更新 | 读取「出库计划单」Excel（需含「原始订单号」「物流单号」列），批量调用平台接口回传快递公司与单号，支持预览、进度条、失败明细、空单号自动跳过 |
| Token 解析 | 从浏览器 F12 → Console 复制的抓包内容中自动提取、去重、校验有效期并解析 JWT，一键更新本地配置 |

## 目录结构

```
.
├── src/
│   ├── 电商运营工具箱.py          # 主程序（三合一 GUI，推荐使用）
│   ├── 订单快递批量更新工具.py      # 快递更新独立版
│   └── 网销订单导入转换工具.py      # 订单转换独立版
├── assets/
│   └── 网销订单导入模板.xlsx       # 转换所用模板（空白模板，无业务数据）
├── examples/
│   ├── sample_出库计划单.xlsx      # 出库计划单示例（虚构数据）
│   └── openapi签名调试脚本.py      # 开放平台 MD5 签名联调脚本
├── docs/
│   ├── 操作手册.md
│   └── Token解析使用指南.md
├── packaging/
│   └── 电商运营工具箱.spec         # PyInstaller 单文件打包配置
├── config.example.json            # 配置文件模板
├── requirements.txt
└── LICENSE                        # MIT
```

## 运行环境

- Windows / macOS / Linux（GUI 依赖系统 Tkinter，Windows 安装 Python 时默认自带）
- Python 3.9+

```bash
pip install -r requirements.txt
python src/电商运营工具箱.py
```

也可以分别运行两个独立版脚本：

```bash
python src/网销订单导入转换工具.py
python src/订单快递批量更新工具.py
```

## 配置

复制 `config.example.json` 为 `config.json`（该文件已被 `.gitignore` 忽略），按实际环境填写：

```json
{
  "jwt_token": "粘贴你的 JWT Token",
  "code": "平台请求头 code",
  "user_version": "1.2.9",
  "username": "登录账号",
  "password": "登录密码的 MD5（用于自动刷新 Token）",
  "app_key": "",
  "app_secret": ""
}
```

**推荐通过环境变量注入敏感凭证**（主程序会优先读取）：

| 环境变量 | 用途 |
|----------|------|
| `OPENAPI_APP_KEY` | 开放平台 AppKey |
| `OPENAPI_APP_SECRET` | 开放平台 AppSecret |
| `JWT_TOKEN` | 快递更新独立版的登录 Token |

接入你自己的平台时，还需要调整 `src/电商运营工具箱.py` 顶部的常量：`BASE_URL`、`OPENAPI_BASE`、`SHOP_ID`、`EXPRESS_ID` / `EXPRESS_NAME` / `EXPRESS_CODE` 以及订单字段映射 `FIELD_MAPPING`、固定值 `FIXED_VALUES`。

## 输入文件要求

- **订单来源表**：首行为表头，至少包含订单编号、收货人、收货人手机号、省市区、收货地址、支付方式、运费、支付时间、规格编码、购买数量、实付金额等列（程序缺列时会列出实际表头方便对照）。
- **出库计划单**：首行为表头，必含「原始订单号」「物流单号」两列；同一单元格内英文逗号分隔的多个订单号会自动拆分。

## 打包为单文件 EXE

```bash
pip install pyinstaller
pyinstaller packaging/电商运营工具箱.spec
```

生成的绿色单文件位于 `dist/电商运营工具箱.exe`，双击即可运行。

## 安全说明

- 本仓库**不含且不应提交**任何真实 Token、密码、AppSecret、客户姓名/电话/地址等数据；`config.json` 已在 `.gitignore` 中。
- 示例 Excel 中的收件人、电话、单号均为虚构数据。
- 本工具通过平台官方 HTTP 接口工作，请确认你的使用方式符合所在平台的服务条款与数据合规要求，合理控制调用频率。

## 免责声明

本项目按“现状”开源（MIT License），作者不对使用本工具造成的任何直接或间接损失负责。接入生产环境前请自行完成测试与评审。

## License

[MIT](LICENSE)
