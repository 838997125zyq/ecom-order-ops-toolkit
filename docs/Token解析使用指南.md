---
AIGC:
    Label: "1"
    ContentProducer: 001138000000008461136T1XGW3
    ProduceID: da4daec3c5c756f065a5a7f059fb7cd3_686ab11863f211f13800000000d9a7a1
    ReservedCode1: 1pxnP90crY46gYqER1/s1ox7Bni1ycyMIAz4YYt41qC6VMTCiu2AuBr2eMJ+TG2WDRJBMcS0wF2UndnZq27VAioiG05F9Ea8rjtIlkmFoLet8zdxb+YptIGhiMVcejNmdcDNODnOk+2aO214ez+Fq2auwDZYEcbUYF38WCVpa3dNIATMCXdAi/EVElI=
    ContentPropagator: 001138000000008461136T1XGW3
    PropagateID: da4daec3c5c756f065a5a7f059fb7cd3_686ab11863f211f13800000000d9a7a1
    ReservedCode2: 1pxnP90crY46gYqER1/s1ox7Bni1ycyMIAz4YYt41qC6VMTCiu2AuBr2eMJ+TG2WDRJBMcS0wF2UndnZq27VAioiG05F9Ea8rjtIlkmFoLet8zdxb+YptIGhiMVcejNmdcDNODnOk+2aO214ez+Fq2auwDZYEcbUYF38WCVpa3dNIATMCXdAi/EVElI=
---

# Token解析功能使用指南

## 功能说明
新增的「Token解析」标签页可以从浏览器F12抓包内容中自动提取JWT Token，无需手动复制粘贴Token到配置文件。

## 使用步骤

### 1. 获取抓包内容
1. 打开本平台：https://admin.example.com/
2. 按 **F12** 打开开发者工具
3. 切换到 **Console**（控制台）标签页
4. 在页面中执行任意操作（如点击订单查询）
5. 在Console中会显示网络请求信息
6. 选中所有内容（Ctrl+A），复制（Ctrl+C）

### 2. 解析Token
1. 打开「电商运营工具箱」
2. 切换到 **Token解析** 标签页
3. 点击「从剪贴板粘贴」按钮
4. 点击「解析Token」按钮
5. 系统会自动：
   - 从抓包内容中提取所有JWT Token
   - 筛选属于当前账号（YOUR_ACCOUNT）的Token
   - 检查Token是否过期
   - 自动更新配置文件

### 3. 验证Token
1. 解析成功后，在「当前Token信息」区域会显示：
   - 账号信息
   - 姓名
   - 电话
   - 店铺ID
   - Token过期时间
   - 剩余有效期

## 技术原理

### Token提取规则
1. 正则匹配：`eyJ[a-zA-Z0-9_-]+\.[a-zA-Z0-9_-]+\.[a-zA-Z0-9_-]+`
2. 去重处理：自动去除重复Token
3. 账号验证：只保留`account=YOUR_ACCOUNT`的Token
4. 有效期检查：自动检查Token是否过期

### Token格式示例
```javascript
fetch("https://api.example.com/shop-admin/order/list", {
  "headers": {
    "accept": "application/json, text/plain, */*",
    "accept-language": "zh-CN,zh;q=0.9",
    "authorization": "Bearer YOUR_JWT_TOKEN",
    "code": "YOUR_PLATFORM_CODE",
    "user-version": "1.2.9"
  },
  "body": null,
  "method": "GET",
  "mode": "cors"
});
```

## 常见问题

### Q1: 为什么找不到Token？
A: 确保：
1. 复制的是Console标签页的内容
2. 页面已登录并执行了API请求
3. 复制的内容包含完整的网络请求信息

### Q2: Token已过期怎么办？
A: 系统会自动选择最新的Token。如果所有Token都过期，需要：
1. 重新登录本平台
2. 重新抓取Console内容
3. 再次解析

### Q3: 解析失败怎么办？
A: 检查：
1. 抓包内容是否包含`authorization: Bearer`头
2. Token格式是否正确（三段式JWT）
3. Token是否属于当前账号

## 优势
1. **免配置**：无需手动编辑配置文件
2. **自动化**：一键解析，自动更新
3. **安全**：Token不过期不更新
4. **可视化**：实时显示Token信息
5. **兼容性**：支持各种浏览器抓包格式

## 版本更新
- v1.1：新增Token解析功能，简化配置流程
- v1.0：基础功能（订单转换、快递更新）
*（内容由AI生成，仅供参考）*
