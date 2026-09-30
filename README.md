# jusen-travel-expense

JUSEN 公司差旅报销单自动填写与发票匹配技能。

包含两大工作流程：

- **工作流程A — 报销单填写**：根据费用凭证（火车票/机票/酒店/滴滴/顺风车/餐饮等），识别费用信息并按报销规则分类填入 Excel 报销单模板
- **工作流程B — 发票下载与匹配**：从邮箱下载电子发票附件，整理归档，与报销单费用项目逐一匹配

## 功能

### 报销单填写
- 费用分类：长途交通费（飞机/火车分列）、住宿费、市内交通费、业务招待费、误餐费
- 日期判定与连续性处理（含跨夜交通、住宿按入住日拆分等边界情况）
- 地址链推导（下一行起始地址 = 上一行结束地址）
- 广东省代驾费合并、同事同行备注
- 数据验证脚本（序号连贯、公式、日期连续、误餐条件等）

### 发票下载与匹配
- 从邮箱搜索并下载电子发票附件（支持飞猪旅行等非常规邮件主题）
- 附件清理（ZIP 解压、多格式去重保留 PDF、行程单保留）
- **本地批量识别**：截图 OCR + PDF 渲染识别，零 API 成本、零 token 消耗
- 凭证识别结果缓存，避免重复识别（**节省 token 的核心机制**）
- 发票与报销单费用项目逐一匹配（金额容差 ±5 元、多张发票合并匹配）
- 按「类型 + 税率」两级文件夹自动归档

---

## OCR 与平台支持（重要）

凭证识别**优先在本地完成**，而不是把图片逐张喂给多模态模型。这既省 token，也避免重复识别。

### 各平台方案

| 平台 | 推荐方案 | 说明 |
|------|---------|------|
| **macOS** | **系统原生 Vision 框架**（本仓库自带） | 零第三方依赖，中文票据识别质量好；需 Xcode Command Line Tools |
| Windows | Tesseract（`tesseract.exe` + `chi_sim`）、或 PowerShell 调 `Windows.Media.Ocr` | 需另装语言包 |
| Linux | `apt install tesseract-ocr tesseract-ocr-chi-sim` | |
| 跨平台通用 | **PaddleOCR / RapidOCR**（Python，onnxruntime） | 中文票据识别优于 Tesseract，`pip` 可装，推荐作为非 macOS 首选 |
| 以上均不可用 | 回退到多模态模型视觉识别 | 原方案。**识别后必须立即写入 `vouchers.json` 缓存**，避免后续重复识别 |

> **为何 PDF 也必须渲染后识别**：全电发票 PDF 的文本层中**标签与数字是分离的**，且顺序会被重排，
> 例如 `（小写） ¥0.57 ¥10.00`（0.57 是**税额**，10.00 才是**价税合计**）。
> 仅靠 PDF 文本层会取到不含税金额，导致报销金额错误。
> 因此 macOS 版用 PDFKit 渲染成图再 OCR；其他平台可用 `PyMuPDF(fitz)` 或 `pdftoppm` 渲染后再送 OCR。

### macOS：编译 OCR 工具

```bash
cd scripts
swiftc -O -parse-as-library -o bin/ocr_vision ocr_vision.swift
```

- 需安装 Xcode Command Line Tools：`xcode-select --install`
- 编译产物 `scripts/bin/ocr_vision` **不入库**（平台相关二进制），首次使用请自行编译
- 性能参考：图片约 0.6s/张，PDF 约 0.7s/份

### 非 macOS：实现等价的 OCR 后端

`voucher_cache.py` 通过 `JTE_OCR_BIN` 环境变量选择 OCR 后端，因此**替换后端无需改代码**，只需实现以下接口约定：

**命令格式**
```
<JTE_OCR_BIN> [--scale <float>] [--max-pages <int>] <文件路径...>
```

**标准输出**（JSON 数组）
```json
[
  {"file": "票据.jpg",       "idx": 0, "text": "识别出的多行文本"},
  {"file": "发票.pdf",       "idx": 1, "pages": 2, "text": "识别出的多行文本"},
  {"file": "坏文件.jpg",     "idx": 2, "error": "unreadable"}
]
```

- `idx`：该文件在入参列表中的下标，**必填**（用于回填结果）
- `pages`：可选，PDF 页数
- 失败条目返回 `error` 字段即可，不要中断整个批次
- 退出码 `0` 表示已处理；非 0 时调用方会跳过该批

**参考实现（Tesseract，Linux/Windows）**
```python
#!/usr/bin/env python3
"""ocr_tesseract.py —— JTE OCR 接口的非 macOS 参考实现
依赖: pip install pytesseract pdf2image pillow  (+ 系统 poppler)
设置: export JTE_OCR_BIN=/path/to/ocr_tesseract.py
"""
import json, sys
from pathlib import Path

def render_pdf(p, max_pages):
    from pdf2image import convert_from_path
    return [im for im in convert_from_path(str(p))[:max_pages]]

def ocr_image(im):
    import pytesseract
    return pytesseract.image_to_string(im, lang="chi_sim+eng")

def main():
    max_pages, scale, files, i = 3, 2.5, [], 1
    while i < len(sys.argv):
        if sys.argv[i] == "--max-pages": max_pages = int(sys.argv[i + 1]); i += 2
        elif sys.argv[i] == "--scale":   scale = float(sys.argv[i + 1]);  i += 2
        else: files.append(sys.argv[i]); i += 1

    out = []
    for idx, f in enumerate(files):
        item = {"file": Path(f).name, "idx": idx}
        try:
            if f.lower().endswith(".pdf"):
                pages = render_pdf(f, max_pages)
                item["pages"] = len(pages)
                item["text"] = "\n".join(ocr_image(im) for im in pages)
            else:
                from PIL import Image
                item["text"] = ocr_image(Image.open(f))
        except Exception as e:
            item["error"] = str(e)
        out.append(item)
    json.dump(out, sys.stdout, ensure_ascii=False)

if __name__ == "__main__":
    main()
```
> 该参考实现未在 macOS 环境验证，按需自行调试。追求更高识别率建议改用 PaddleOCR。

---

## Token 节约机制

核心原则：**凭证一律先本地识别，再读摘要；不要直接把图片/PDF 喂给模型。**

```bash
python3 scripts/voucher_cache.py build --period 202610   # ① 本地识别（增量，命中缓存即跳过）
python3 scripts/voucher_cache.py list                    # ② 紧凑摘要 ≈30 token/条
python3 scripts/voucher_cache.py get 某关键词             # ③ 仅在必要时取单条全文
python3 scripts/voucher_cache.py clear                   # ④ 新建报销时清空
```

实测（26 个凭证文件：11 张截图 + 15 份 PDF）：

| | 逐张喂给模型 | 本地识别 + 摘要层 |
|---|---|---|
| 消耗 | ≈34,500 token | ≈800 token |

其他配套措施：
- **技能文件分层加载**：`SKILL.md` + `references/rules_core.md` 常驻；`rules_match.md` 仅工作流B 加载；`rules_edge.md` 按需加载
- **模型分级**：文件搬运 / 归档 / 跑脚本等确定性任务下放轻量模型；费用归属、地址链、改签判断等推理任务才用强模型
- **缓存账期**：识别结果保留至下次新建报销时清除

### 环境变量

| 变量 | 说明 |
|------|------|
| `JTE_REPORT_DIR` | 报销工作目录（缓存落在 `<该目录>/.workbuddy/cache/vouchers.json`） |
| `JTE_CACHE` | 直接指定缓存文件路径（优先级高于上面） |
| `JTE_SCREENSHOT_DIR` | 交易截图文件夹 |
| `JTE_INVOICE_DIR` | 发票文件夹 |
| `JTE_OCR_BIN` | OCR 后端可执行文件（默认 `scripts/bin/ocr_vision`） |

---

## 文件结构

```
jusen-travel-expense/
├── SKILL.md                      # 技能定义、工作流程、Token 节约纪律
├── references/
│   ├── rules_core.md             # 填单必读：日期/分类/地址/误餐/模板/Excel
│   ├── rules_match.md            # 发票匹配、容差、清理、ETC、归档分类
│   └── rules_edge.md             # 边界：代驾/跨日航班/优惠券/个人转账等
└── scripts/
    ├── voucher_cache.py          # 统一凭证缓存（build/list/get/stats/clear）
    ├── ocr_vision.swift          # macOS Vision OCR 源码（图片 + PDF 渲染）
    ├── validate_report.py        # 报销单数据验证（15 列）
    ├── extract_invoice_info.py   # PDF 文本层提取（OCR 不可用时的兜底）
    └── match_invoices.py         # 发票与报销单自动匹配
```

## 快速开始

```bash
# 克隆到 WorkBuddy 用户级技能目录
git clone https://github.com/garwaylaw/jusen-travel-expense.git ~/.workbuddy/skills/jusen-travel-expense

# macOS 编译 OCR 工具
cd ~/.workbuddy/skills/jusen-travel-expense/scripts
swiftc -O -parse-as-library -o bin/ocr_vision ocr_vision.swift

# 配置路径（也可写入 shell profile）
export JTE_REPORT_DIR=~/报销
export JTE_SCREENSHOT_DIR=~/Downloads/交易截图
export JTE_INVOICE_DIR=~/Downloads/发票

# 识别 + 查看摘要
python3 scripts/voucher_cache.py build --period 202610
python3 scripts/voucher_cache.py list
```

### 工作流程A（报销单填写）

1. 加载 `SKILL.md` + `references/rules_core.md`
2. `voucher_cache.py build` 建立凭证缓存，`list` 看摘要
3. 按规则分类、组织数据行（必要时 `get` 取单条全文）
4. 用 openpyxl 写入 Excel 模板（15 列，小计为 `=SUM(G:N)`）
5. 运行 `scripts/validate_report.py` 验证

### 工作流程B（发票下载与匹配）

1. 用 Python imaplib 从邮箱搜索并下载发票附件（关键词：发票 / 电子发票 / 报销凭证 / 飞猪）
2. 整理文件（解压 ZIP、去重格式、保留行程单）
3. `voucher_cache.py build` 批量识别
4. 运行 `scripts/match_invoices.py` 或手动匹配
5. 展示匹配结果供用户确认，并按「类型 + 税率」归档

---

## 核心规则摘要

### 报销单填写

| 规则 | 说明 |
|------|------|
| 文件命名 | `{{称呼}}出差报销单明细模板YYYYMMDD`（YYYYMMDD = 最晚凭证日期） |
| 日期格式 | MM-DD（如 7-14），不加前导零 |
| 终止日期判定 | 下一天有长途交通费/住宿费/市内交通费则为下一天 |
| 跨夜交通 | 次日凌晨 2 点前到达算同一天 |
| 住宿拆分 | 不同入住日的住宿费必须拆分到独立行 |
| 地址规则 | 发生长途/住宿/市内费用的行都填；起始=前一行结束地址；粒度不到区级 |
| 误餐费 | 北上广深 70 元/天，其余 60 元/天；跨城按低标准 |
| 误餐费条件 | 行内必须有长途/住宿/市内交通费（代驾不算） |
| 代驾合并 | 广东省代驾费合并一行，不填误餐费 |
| 金额口径 | 一律取发票**价税合计**（含税），不是不含税金额 |

### 发票匹配

| 规则 | 说明 |
|------|------|
| 匹配顺序 | 以报销单费用项目为主序逐一匹配（顺序不可反） |
| 精确匹配 | 金额 + 日期 + 分类完全一致 |
| 容差匹配 | 金额差 ±5 元内，分类一致，日期相近，且唯一匹配 |
| 多张合并 | 多张发票金额合计 = 一笔付款（如多张餐费发票） |
| 行程单 | 机票/火车行程单保留但不匹配；**顺风车行程单替代发票参与匹配** |
| 文件清理 | ZIP 解压后删除；同一邮件 PDF+OFD 只保留 PDF；独立 OFD 保留 |
| ETC 通行费 | 邮箱主题「通行费发票通知」→ 单独立行，佛山→广州，金额求和入市内交通费 |

---

## 脚本说明

### voucher_cache.py

```bash
python3 scripts/voucher_cache.py build [--folder F]... [--period 202610] [--force]
python3 scripts/voucher_cache.py list [--full]
python3 scripts/voucher_cache.py get <关键词>
python3 scripts/voucher_cache.py stats
python3 scripts/voucher_cache.py clear
```

- 缓存 key = `文件名|大小|mtime`，文件改动会自动重识别，文件移动会自动刷新路径
- 条目结构：`text`（识别全文）、`hints`（日期/金额/标签）、`meta`（发票号/价税合计/开票方）
- **XML 优先于 OCR**：若 PDF 旁存在同名 XML（含 zip 解压出的 `xml/` 子目录），自动用 XML 的
  `TotalTax-includedAmount` 覆盖 OCR 推断的金额，并额外取得车牌号、通行日期范围等权威字段
  （通行费/全电发票的 XML 比 OCR 可靠得多）
- **价税合计三源投票**：全电发票 OCR 后版面重排，`（小写）` 后第一个数字可能是税额。
  无 XML 时用「大写中文金额 × 小写候选集 × 文件名金额」交叉投票确定金额，直接读 `meta.amount` 即可

### validate_report.py

```bash
python3 scripts/validate_report.py <excel文件路径>
```
检查：序号连贯、O 列 `=SUM(G:N)` 公式、日期格式与连续性、地址规则、误餐费条件、合计金额、残留数据。

### match_invoices.py

```bash
python3 scripts/match_invoices.py <报销单Excel路径> <缓存JSON路径>
```
自动匹配发票与报销单费用项目，支持金额容差与多张发票合并，输出匹配对照表。

### extract_invoice_info.py

```bash
python3 scripts/extract_invoice_info.py <发票文件夹路径>
```
PDF 文本层提取（pypdf 文本 + 嵌入式 XML）。**仅作为 OCR 不可用时的兜底**，对全电发票金额可能不准。

---

## 个性化配置

使用前需将以下占位符替换为实际信息：

| 占位符 | 说明 | 示例 |
|--------|------|------|
| `{{姓名}}` | 报销人姓名 | 张三 |
| `{{称呼}}` | 文件命名中的称呼 | 张总 |
| `{{部门}}` | 所在部门 | {{部门}} |
| `{{岗位}}` | 岗位名称 | {{岗位}} |
| `{{公司全称}}` | 购买方公司全称（识别发票时用于区分购销方） | 某某科技有限公司 |
| `{{同行同事1}}` / `{{同行同事2}}` | 同行同事姓名 | 李四 / 王五 |
| `{{对方姓名1}}` / `{{对方姓名2}}` | 付款对象姓名 | 赵六 / 钱七 |
| `{{IMAP服务器}}` | 邮箱 IMAP 服务器 | imap.example.com |
| `{{报销工作目录}}` / `{{交易截图目录}}` / `{{发票目录}}` | 本地目录 | ~/报销 |

## 依赖

- Python 3.x
- `openpyxl`（Excel 读写）
- `pypdf`（PDF 文本层，兜底用）
- **macOS**：Xcode Command Line Tools（编译 `ocr_vision.swift`）
- **非 macOS**：Tesseract 或 PaddleOCR/RapidOCR（见「OCR 与平台支持」）

## License

MIT
