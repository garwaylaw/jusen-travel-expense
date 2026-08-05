# jusen-travel-expense

JUSEN 公司差旅报销单自动填写与发票匹配技能。

包含两大工作流程：
- **工作流程A — 报销单填写**：根据用户提供的费用截图，自动识别费用信息并按 JUSEN 报销规则分类填入 Excel 报销单模板
- **工作流程B — 发票下载与匹配**：从邮箱下载电子发票附件，整理文件，提取发票信息并与报销单费用项目逐一匹配

## 功能

### 报销单填写
- 自动识别费用截图（火车票、机票、酒店、滴滴/顺风车、餐饮等）
- 按业务规则分类：长途交通费、住宿费、市内交通费、业务招待费、误餐费
- 日期判定与连续性处理（含跨夜交通、住宿拆分等边界情况）
- 广东省代驾费合并
- 同事同行备注
- 数据验证脚本（检查序号连贯、公式正确、日期连续等）

### 发票下载与匹配
- 从邮箱搜索并下载电子发票附件（支持飞猪旅行等非常规邮件主题）
- 附件文件清理（ZIP解压、多格式去重保留PDF、行程单保留）
- PDF发票信息批量提取（pypdf文本+嵌入式XML）
- 发票与报销单费用项目逐一匹配（支持金额容差±5元、多张发票合并匹配）
- 识别结果缓存机制（节省token，避免重复识别）

## 适用平台

任何满足以下条件的 AI agent 平台：
- 支持图像识别（能读取截图内容）
- 支持文件系统读写
- 支持 Python 脚本执行（openpyxl、pypdf 库）
- 支持 IMAP 邮件读取（Python imaplib）

已在以下平台验证：
- [WorkBuddy](https://www.workbuddy.cn/)

## 文件结构

```
jusen-travel-expense/
├── SKILL.md                          # 技能定义与工作流程（A: 7步 + B: 5步）
├── references/
│   ├── rules.md                      # 完整报销规则详解（11大类）
│   └── invoice_matching.md           # 发票匹配详细指南（容差规则、缓存机制、PDF提取方法）
└── scripts/
    ├── validate_report.py            # 报销单数据验证脚本（openpyxl）
    ├── extract_invoice_info.py       # PDF发票批量信息提取脚本（pypdf，输出JSON缓存）
    └── match_invoices.py             # 发票与报销单自动匹配脚本（openpyxl）
```

## 核心规则摘要

### 报销单填写规则

| 规则 | 说明 |
|------|------|
| 文件命名 | {{称呼}}出差报销单明细模板YYYYMMDD（最晚截图日期） |
| 日期格式 | MM-DD（如 7-14），不加前导零 |
| 终止日期判定 | 下一天有长途交通费/住宿费/市内交通费则为下一天 |
| 跨夜交通 | 次日凌晨2点前到达算同一天 |
| 住宿拆分 | 不同入住日的住宿费必须拆分到独立行 |
| 地址来源 | 仅从长途交通费截图获取 |
| 误餐费 | 北上广深 70元/天，其余 60元/天；跨城按低标准 |
| 误餐费条件 | 行内必须有长途交通费/住宿费/市内交通费（代驾不算） |
| 代驾合并 | 广东省代驾费合并一行 |
| 出发准备 | 前一晚预约次日出行的顺风车，按实际出行日归属 |
| 不可擅自排除 | 所有截图都有用，不确定必须问用户 |

### 发票匹配规则

| 规则 | 说明 |
|------|------|
| 匹配顺序 | 以报销单费用项目为主序，逐一匹配发票 |
| 精确匹配 | 金额+日期+分类完全一致 |
| 容差匹配 | 金额差±5元内，分类一致，日期相近，无其他近似结果 |
| 多张合并 | 多张发票金额合计=报销单金额（如多张餐费发票对应一笔付款） |
| 行程单 | 保留在文件夹中，不参与匹配 |
| 文件清理 | ZIP解压后删除；同一邮件PDF+OFD只保留PDF；独立OFD保留 |

## 使用方式

### 方式一：直接使用

将技能文件下载到本地，按照 `SKILL.md` 中的工作流程执行：

**工作流程A（报销单填写）：**
1. 将 `references/rules.md` 加载为规则上下文
2. 逐张识别用户提供的费用截图
3. 按规则分类和组织数据行
4. 用 openpyxl 写入 Excel 模板
5. 运行 `scripts/validate_report.py` 验证数据

**工作流程B（发票下载与匹配）：**
1. 用 Python imaplib 从邮箱搜索并下载发票附件
2. 整理文件（解压ZIP、去重格式、保留行程单）
3. 运行 `scripts/extract_invoice_info.py` 批量提取PDF发票信息
4. 运行 `scripts/match_invoices.py` 或手动匹配发票与报销单
5. 展示匹配结果供用户确认

### 方式二：集成到 AI agent 平台

将本目录放置到对应平台的技能/插件目录下，按平台规则注册即可。

### 在 WorkBuddy 中安装

```bash
# 克隆到 WorkBuddy 用户级技能目录
git clone https://github.com/garwaylaw/jusen-travel-expense.git ~/.workbuddy/skills/jusen-travel-expense
```

或克隆到项目级技能目录：
```bash
git clone https://github.com/garwaylaw/jusen-travel-expense.git <项目路径>/.workbuddy/skills/jusen-travel-expense
```

## 脚本说明

### validate_report.py

```bash
python scripts/validate_report.py <excel文件路径>
```

检查项：序号连贯、N列SUM公式、日期格式、地址规则、误餐费条件、合计金额、残留数据、日期连续性。

### extract_invoice_info.py

```bash
python scripts/extract_invoice_info.py <发票文件夹路径>
```

批量提取PDF电子发票信息（发票号码、开票方、金额、日期等），输出 `_invoice_cache.json` 缓存文件。

### match_invoices.py

```bash
python scripts/match_invoices.py <报销单Excel路径> <缓存JSON路径>
```

自动匹配发票与报销单费用项目，支持金额容差和多张发票合并匹配，输出匹配对照表。

## 个性化配置

使用前需将以下占位符替换为实际信息：

| 占位符 | 说明 | 示例 |
|--------|------|------|
| `{{姓名}}` | 报销人姓名 | 张三 |
| `{{称呼}}` | 文件命名中的称呼 | 张总 |
| `{{部门}}` | 所在部门 | 市场部 |
| `{{岗位}}` | 岗位名称 | 市场总监 |
| `{{同行同事1}}` | 同行同事姓名 | 李四 |
| `{{同行同事2}}` | 同行同事姓名 | 王五 |
| `{{对方姓名}}` | 付款对象姓名 | 赵六 |

## 依赖

- Python 3.x
- openpyxl (`pip install openpyxl`)
- pypdf (`pip install pypdf`)

## License

MIT
