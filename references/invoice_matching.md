# 发票匹配详细指南

## 1. 匹配流程

### 1.1 准备阶段

1. 确认报销单 Excel 文件路径
2. 确认发票文件夹路径
3. 确认费用截图文件夹路径（如已在工作流程A中识别，复用结果）

### 1.2 提取阶段（缓存优先）

```
发票文件夹
├── PDF 发票 → 运行 extract_invoice_info.py 批量提取 → 写入 _invoice_cache.json
├── 图片发票（JPG/PNG） → Agent 逐张视觉识别 → 手动写入 _invoice_cache.json
├── OFD 发票 → 标记为待处理（如无对应 PDF）
└── 行程单 → 标记为"行程单，不参与匹配"
```

### 1.3 匹配阶段

1. 读取报销单 Excel，列出所有费用项目（序号 + 日期 + 业务事项 + 费用列 + 金额）
2. 读取 `_invoice_cache.json`，获取所有发票信息
3. 以报销单费用项目为主序，逐一匹配对应发票
4. 匹配逻辑：
   - 精确匹配：金额完全一致 + 日期相近 + 分类一致
   - 容差匹配：金额差 ≤ 5 元 + 日期相近 + 分类一致 + 唯一近似
   - 多张合并：多张发票金额合计 = 报销单金额
5. 多余的发票（报销单无对应项目）单独列出

### 1.4 展示阶段

以表格形式展示，列：序号 | 报销单项目 | 金额 | 对应发票 | 发票金额 | 匹配状态 | 备注

## 2. 金额容差匹配详解

### 2.1 容差范围

- **标准容差**：±5 元
- 适用场景：付款记录与发票因税费舍入、优惠券抵扣等原因产生的小额差异

### 2.2 匹配条件（须同时满足）

1. **金额**：|报销单金额 - 发票金额| ≤ 5 元
2. **分类**：费用分类一致（如都是住宿费、都是业务招待费）
3. **日期**：日期相近（同一天或相邻日期）
4. **唯一性**：无其他近似结果（避免一对多歧义）

### 2.3 示例

| 场景 | 报销单金额 | 发票金额 | 差额 | 其他条件 | 结果 |
|------|-----------|---------|------|---------|------|
| 精确 | ¥501.00 | ¥501.00 | ¥0 | 日期一致 | ✅ |
| 容差 | ¥501.00 | ¥500.50 | ¥0.50 | 日期一致，唯一 | ✅（标注差额） |
| 超容差 | ¥501.00 | ¥495.00 | ¥6.00 | — | ⚠️ 需确认 |
| 多张合并 | ¥5,835.90 | ¥1,945.30×3 | ¥0 | 同一收款方 | ✅（3张合计） |
| 歧义 | ¥40.70 | ¥40.00 | ¥0.70 | 有2张近似发票 | ⚠️ 需确认 |

## 3. 缓存机制（节省 token）

### 3.1 为什么需要缓存

- 每次读取图片/PDF 都消耗 token
- 匹配过程中可能需要多次查询同一发票信息
- 缓存到 JSON 后，后续直接读取 JSON，避免重复识别

### 3.2 缓存文件格式

文件名：`_invoice_cache.json`（临时文件，任务完成后可删除）

```json
{
  "invoices": [
    {
      "file": "/absolute/path/to/invoice.pdf",
      "filename": "dzfp_xxxx_开票方名称.pdf",
      "type": "pdf",
      "amount": 501.00,
      "date": "2026-07-14",
      "issuer": "贵阳XX酒店管理有限公司",
      "invoice_no": "244420000000XXXX",
      "category": "住宿费",
      "details": "住宿费"
    }
  ],
  "screenshots": [
    {
      "file": "/absolute/path/to/screenshot.jpg",
      "filename": "微信图片_xxxx.jpg",
      "type": "image",
      "amount": 501.00,
      "date": "7-14",
      "category": "住宿费",
      "details": "微信支付 贵阳XX酒店"
    }
  ],
  "itineraries": [
    {
      "file": "/absolute/path/to/itinerary.pdf",
      "filename": "行程单.pdf",
      "note": "行程单，不参与匹配"
    }
  ]
}
```

### 3.3 缓存操作流程

1. **PDF 发票**：运行 `extract_invoice_info.py` 自动提取并写入缓存
2. **图片发票**：Agent 逐张识别，手动追加到缓存的 `invoices` 数组
3. **费用截图**：Agent 逐张识别，写入 `screenshots` 数组（如工作流程A已识别，复用）
4. **行程单**：标记到 `itineraries` 数组
5. 匹配时从缓存读取，不再重复识别
6. 任务完成后删除 `_invoice_cache.json`

## 4. PDF 发票信息提取方法

### 4.1 文本提取

```python
from pypdf import PdfReader

reader = PdfReader("invoice.pdf")
for page in reader.pages:
    text = page.extract_text()
    # 从文本中提取金额、日期、开票方等信息
```

### 4.2 嵌入式 XML 提取

部分电子发票（如数电发票）将结构化 XML 嵌入 PDF 中：

```python
from pypdf import PdfReader

reader = PdfReader("invoice.pdf")
catalog = reader.trailer["/Root"]

# 导航路径：/Names/EmbeddedFiles
if "/Names" in catalog:
    names = catalog["/Names"]
    if "/EmbeddedFiles" in names:
        embedded = names["/EmbeddedFiles"]
        if "/Names" in embedded:
            file_names = embedded["/Names"]
            # 遍历文件列表，找到 XML 文件
            for i in range(0, len(file_names), 2):
                name = file_names[i]
                file_spec = file_names[i + 1]
                # 提取 XML 内容
                if name.endswith(".xml"):
                    ef_stream = file_spec["/EF"]["/F"]
                    xml_data = ef_stream.get_data().decode("utf-8")
```

### 4.3 关键字段提取

从文本或 XML 中提取：
- **发票号码**：通常以"发票号码"开头
- **开票方**：通常以"销售方名称"或"开票方"标记
- **金额**：价税合计金额
- **开票日期**：格式通常为 YYYY-MM-DD
- **商品/服务明细**：商品名称、规格、数量、单价

## 5. 特殊情况处理

### 5.1 同一收款方不同业务

- 一笔付款给某人可能包含多个业务（如付{{对方姓名}} ¥6,165.80 = 酷党娱乐 ¥5,835.90 + 胜希渔村 ¥329.90）
- 需根据发票内容拆分到不同行
- **必须与用户确认**拆分方式，不能自行假设

### 5.2 待补开发票

- 部分费用可能暂无发票（如酒店少开）
- 在匹配表中标注"待补开"
- 用户补开发票后更新匹配

### 5.3 个人转账无发票

- 微信/支付宝转账给个人的费用（如付{{对方姓名}}、付顺风车司机）
- 可能无法取得发票
- 在匹配表中标注"个人转账，无发票"
- 需与用户确认是否报销

### 5.4 飞猪旅行机票邮件

- 邮件主题："飞猪旅行电子报销凭证"
- 不含"发票"关键词，常规搜索会漏掉
- 解决方案：
  1. 搜索关键词增加"报销凭证"、"飞猪"
  2. 或扫描全部近期邮件的内容
- 附件可能包含 PDF + OFD，按清理规则保留 PDF

### 5.5 机票方向判断

- PDF 发票中的出发地和到达地可能与预期相反
- **必须仔细核对**PDF 中显示的"出发站"和"到达站"
- 不要根据截图中的付款时间或上下文自行推断方向
- 如有疑问，与用户确认
