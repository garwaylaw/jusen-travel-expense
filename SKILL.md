# JUSEN 差旅报销单填写技能

## 概述

JUSEN 公司差旅报销单自动填写与发票匹配。三条工作流：

- **A 报销单填写**：识别费用凭证 → 按规则分类 → 写入 Excel 模板
- **B 发票下载与匹配**：邮箱下载发票 → 整理归档 → 与报销单费用项目逐一匹配
- **C 合思差旅申请单**：网页自动化填写/提交合思费控系统的差旅申请单（独立于 A/B，互不依赖）

## 前置条件

- Python：`python3`（含 pypdf / openpyxl）
- Vision OCR 工具：`scripts/bin/ocr_vision`（已编译；重编译见 `scripts/ocr_vision.swift` 头注释）
- 材料文件夹：交易截图 `~/Downloads/交易截图`，发票 `~/Downloads/发票`
- 模板：`{{报销工作目录}}/{{称呼}}出差报销单明细模板.xlsx`

---

## ⚠️ Token 节约纪律（最高优先级，违者成本翻十倍）

**凭证一律先本地识别，再读摘要。禁止直接 Read 图片或 PDF。**

```bash
PY=python3
cd ~/.workbuddy/skills/jusen-travel-expense/scripts

# 1) 本地识别（Vision OCR，零 token），增量：命中缓存即跳过
$PY voucher_cache.py build --period 202610        # 约 10s / 30 个文件

# 2) 只读紧凑摘要：约 30 token/条（对比逐张喂图 ≈ 1500 token/张）
$PY voucher_cache.py list

# 3) 仅当摘要不足以判断时，取单条全文
$PY voucher_cache.py get 源味香

# 4) 解析器升级后从已缓存文本重算 meta（不重新 OCR，秒级）
$PY voucher_cache.py refresh

# 5) 新建报销时清空（用户确认的账期切换点）
$PY voucher_cache.py clear
```

- 缓存位置：`报销/.workbuddy/cache/vouchers.json`，key = `文件名|大小|mtime`，文件改动自动重识别、文件移动自动刷新路径
- 缓存字段：`text`（OCR 全文）、`hints`（日期/金额/标签）、`meta`（发票号/价税合计/开票方）
- **全电发票 XML 优先于 OCR**：若 PDF 旁存在同名 XML（含 zip 解压出的 `xml/` 子目录），
  自动用 XML 的 `TotalTax-includedAmount` 覆盖 OCR 推断的金额，并额外取得车牌、通行日期范围等权威字段
- **模型分级**：文件搬运/归档/跑脚本等确定性任务下放到 lite 模型子代理；费用归属、地址链、改签判断等推理任务才用主模型

**技能文件分层加载（不要一次全读）**：

| 场景 | 加载 |
|------|------|
| 任何情况 | 本文件 |
| 填报销单 | `references/rules_core.md` |
| 发票匹配/归档 | `references/rules_match.md` |
| 遇到边界情况 | `references/rules_edge.md` |
| 合思差旅申请单（网页） | `references/rules_hesi.md`（只加载本文件 + 该文件，不加载其余 rules） |

---

## 报销单模板结构（15 列）

| 列 | 字段 | | 列 | 字段 |
|----|------|-|----|------|
| A | 序号 | | I | 住宿费 |
| B | 起始日期 | | J | 市内交通费 |
| C | 终止日期 | | K | 业务招待费 |
| D | 起始地址 | | L | 私车公用里程费 |
| E | 结束地址 | | M | 其他费用 |
| F | 业务事项 | | N | 误餐费 |
| G | 长途交通费**(飞机)** | | **O** | **小计 `=SUM(G:N)`** |
| H | 长途交通费**(火车)** | | | |

- 表头第 3 行，数据第 4 行起；抬头：部门={{部门}}，姓名={{姓名}}，岗位={{岗位}}
- 底部有合并单元格（B23:O23 说明行、签字行），清除数据时须排除

---

## 工作流程 A：报销单填写

1. **确认输入**：模板路径、材料文件夹、输出文件名 `{{称呼}}出差报销单明细模板YYYYMMDD`（YYYYMMDD = 所有凭证中最晚费用日期）
2. **建立缓存**：跑 `voucher_cache.py build` → `list` 看摘要
3. **费用分类**：见 `rules_core.md`（长途交通分飞机/火车两列、住宿、市内交通、业务招待、误餐费）
4. **组织数据行**：日期/地址/住宿拆分/误餐费规则见 `rules_core.md`
5. **写入 Excel**：
   ```python
   COLS = {'A':1,'B':2,'C':3,'D':4,'E':5,'F':6,'G':7,'H':8,
           'I':9,'J':10,'K':11,'L':12,'M':13,'N':14,'O':15}
   # 每行先清空 G~N，再按显式列映射写入；金额必须是数值类型
   ws[f'O{row}'] = f'=SUM(G{row}:N{row})'
   ```
   - 写入前检查 `ws.merged_cells.ranges`；复制行样式用 `copy()`
   - ⚠️ **不要在数据行中间用 `ws.insert_rows()`**：它既不更新 SUM 引用，也不搬移合并单元格
     （模板尾部有 `B23:O23` 合并区），会导致小计公式整体错位一行。
     安全做法是**手工下移**：
     ```python
     # 数据行首行=R0（通常4），末行=R1（通常14）；自下而上复制，避免覆盖
     for r in range(R1, R0-1, -1):
         for c in range(1, 16):
             s, d = ws.cell(r, c), ws.cell(r+1, c)
             d.value, d._style = s.value, copy(s._style)
     for c in range(1, 16):                       # 清空首行（保留样式）
         ws.cell(R0, c).value = None
     for r in range(R0, R1+2):                    # 序号 = 行号-(R0-1)
         ws.cell(r, 1).value = r - R0 + 1
     for r in range(R0, 合计行):                  # 重写全部小计公式
         ws[f'O{r}'] = f'=SUM(G{r}:N{r})'
     ```
     完成后必须跑 `validate_report.py` 复查序号连贯性与 O 列公式
6. **验证**：`$PY scripts/validate_report.py <excel路径>`（校验序号连贯、公式、日期、地址、误餐条件、合计、残留）
7. **交用户确认**：重点核对住宿拆分、日期连续、同事备注位置、误餐城市标准、大额个人转账归类

## 工作流程 B：发票下载与匹配

1. **下载**：IMAP `{{IMAP服务器}}:993`（账号从用户配置读取），用 `BODY.PEEK` 避免标记已读；关键词 `发票`/`电子发票`/`报销凭证`/`飞猪`。IMAP 不支持中文 `search()`，需遍历主题
2. **清理**：ZIP 解压后删 ZIP；同一邮件同时有 PDF+OFD/XML 时删 OFD/XML（**独立的 OFD 保留**）；行程单保留；国内住宿不附结账单
3. **识别**：`voucher_cache.py build` 增量入库
4. **匹配**：**以报销单费用项目为主序**逐一匹配发票（顺序不可反），规则见 `rules_match.md`
5. **展示**：按用户指定的 6 列格式（日期｜报销单项目｜金额｜截图｜发票｜匹配）逐笔输出，
   住宿须括注同行名单，末尾附「待补票汇总」+「有票无截图」清单。格式详见 `rules_match.md` 第 12 章；
   多余发票单独列出提醒
6. **归档分类（必做，不得省略）**：按「类型 + 税率」建两级文件夹并移动，
   见 `rules_match.md` 第 9 章。**这是报销流程的收尾步骤，做完才算交付**；
   税率直接读缓存 `meta.tax_rate`（`voucher_cache.py list` 已含该字段）
   - 目录：`飞机/<税率>`、`火车/`、`住宿/<税率>`、`业务招待/<税率>`、
     `打车（有发票）/<税率>`、`打车（无发票只有行程单）/`、`通行费/`、`会议费/<税率>`
   - 有发票的行程单与其发票**同放一个税率文件夹**；无发票的行程单单独归入
     `打车（无发票只有行程单）/`
   - 归档后跑一次 `voucher_cache.py build` 刷新缓存里的 path（命中缓存，不会重识别）

## 工作流程 C：合思差旅申请单（网页自动化）

> 与 A/B 完全独立：不涉及 Excel 模板、OCR 与发票，仅网页操作。规则全部见 `rules_hesi.md`。

1. **打开**：用户提供的已登录 URL（accessToken 每次需刷新）+ `/tmp/pw-config.json` 启动
2. **填写**：成本中心先填（联动法人实体）→ 行程规划逐段添加（先选交通方式再填城市，防清空）→ 预计金额
3. **纪律**：每保存一段行程即「存草稿」；提交前按 `rules_hesi.md` 第 7 章清单校验
4. **提交**：抽屉「提交」→ 确认框「审批流程/推送考勤数据」→「提交」→「知道了」

## 资源文件

| 文件 | 用途 |
|------|------|
| `references/rules_core.md` | 填单必读：日期/分类/地址/误餐/模板/Excel |
| `references/rules_match.md` | 发票匹配、容差、清理、ETC、归档分类 |
| `references/rules_edge.md` | 边界：代驾、跨日航班、优惠券、个人转账等 |
| `references/rules_hesi.md` | 合思差旅申请单网页自动化（交互方式/行程段/日期面板/提交） |
| `scripts/voucher_cache.py` | **统一凭证缓存**（OCR + 摘要 + get + clear） |
| `scripts/ocr_vision.swift` | Vision OCR 工具源码（图片 + PDF 渲染） |
| `scripts/validate_report.py` | 报销单验证（15 列） |
| `scripts/extract_invoice_info.py` | PDF 文本层提取（OCR 兜底） |
| `scripts/match_invoices.py` | 发票-报销单自动匹配 |
