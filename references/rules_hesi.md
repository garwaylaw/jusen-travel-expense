# 工作流程 C：合思费控系统差旅申请单（网页自动化）

> 独立于工作流程 A/B（报销单 Excel 与发票匹配）。当用户要求在合思（ekuaibao.com）
> 填写/提交差旅申请单时，只加载本文件 + SKILL.md，**不要**加载 rules_core / rules_match / rules_edge。

## 1. 前置条件

- 用户已登录合思，提供带 `accessToken` 与 `ekbCorpId` 的 URL（accessToken 会过期，每次需用户提供新链接）：
  `https://app.ekuaibao.com/web/hybrid.html?accessToken=<TOKEN>&ekbCorpId=<ID>#/new-homepage`
- playwright-cli 启动配置 `--config=/tmp/pw-config.json`（含 `--no-sandbox --disable-dev-shm-usage --disable-gpu`，viewport 1440x900）。
  配置内容：
  ```json
  {"browser":{"launchOptions":{"args":["--no-sandbox","--disable-dev-shm-usage","--disable-gpu"]},"contextOptions":{"viewport":{"width":1440,"height":900}}}}
  ```
- 浏览器易崩溃/会话易失效（报错 `Broker request outcome unknown: execution attempt 不存在或已关闭`）：
  先 `playwright-cli close` 再 `open` 重开；整页重开不影响已存草稿。

## 2. 交互方式（核心纪律）

- **不要用 snapshot / screenshot / run-code**：合思页面 DOM 巨大（3700+ 节点），这些命令
  频繁超时失败（报 `execution attempt 不存在或已关闭`），重试只会浪费时间。
  统一用 `eval` + 真实鼠标键盘：
  - 读取状态：`eval "document.body.innerText"` + `matchAll` 关键标签截取（一次 eval 读一段完整区域，
    不要为多个问题发多次零散 eval）
  - 点击：`eval` 拿 `getBoundingClientRect()` 坐标 → `mousemove x y` → `mousedown` → `mouseup`
  - 输入：先点击聚焦，再用 `playwright-cli type "文字"`（React 受控组件 fill 无效，type 走真实键盘事件）
- **省 token 要点**：
  - 验证行程段：一次 eval 遍历全部 `.trips-item` 输出汇总行，而不是每行一次 eval
  - 「测量坐标 + dispatchEvent 触发」可合并进同一个 eval（如月份切换按钮 `btn.click()`）；
    但日历**选日**必须切月后等待重渲染再单独测量（见踩坑 #10/#11）
  - 内部推理时只看 innerText 截片段（`indexOf` + `slice`），不输出整页文本
- ⚠️ eval 的 JS 字符串里**不要含双引号**（会截断 bash 参数），单引号包裹选择器。
- ⚠️ playwright `mousemove x y` 参数顺序是 **x,y**；从 `innerText` 推坐标时注意有的输出是 `y,x` 格式。
- ⚠️ 视口外元素（y>900）鼠标点不到：先 `el.scrollIntoView({block:'center'})` 再重新取坐标。
- 按钮中心 = `x + width/2, y + height/2`。

## 3. 打开草稿 / 新建单据

- 首页 →「我的单据」区找草稿卡片（含单号如 `{{单号}}`）：
  ```js
  // 找到含单号的叶子元素，向上找 .bill-list-item-wrapper 再 click()
  ```
- 单据以右侧抽屉（eui-drawer）打开，标题「编辑单据/单号…」。
- 已保存的头部字段在重开时都在；**行程段若上次没存草稿就会丢**——所以每步都存草稿。

## 4. 头部字段填写顺序（重要）

1. **成本中心先填**（法人实体依赖它联动才可选）：
   - 定位：label「成本中心」下方的 `input.eui-select-selection-search-in`
   - 点击该 select（向上找 `.eui-select-selector` 再 click）→ 下拉树出现
   - `type "国内营销"` 过滤 → 真实鼠标点击「{{成本中心}}」树节点
   - 树节点直接 `el.click()` 有时不生效，优先用真实鼠标坐标点击
2. **法人实体**：点开后是 `eui-select-tree-title` 列表，真实鼠标点击「{{公司全称}}(101)」
3. 出差类型（外地出差 CODE2）、拜访客户（出差城市+「代理商」，如「苏州代理商」逗号分隔）、
   出差事由、差旅起止时间、天数：普通输入框可用原生 value setter + input/change 事件，或点击后 type。
4. 出行人只填{{姓名}}一人（默认已带）。

## 5. 行程规划（每段一个弹窗）

### 5.1 添加
- 「单程 / 往返」按钮在 `.add-button-wrapper`；点「单程」弹出「添加单程」modal（ant-modal-content）。

### 5.2 弹窗内填写顺序（关键！）
1. **先选交通方式**：modal 顶部是 `ant-radio-button-wrapper` 组：`飞机/酒店/火车/用车/通用`
   （飞机=默认选中）。点击目标交通方式。
   ⚠️ **切换交通方式会清空已填的城市**，所以必须先选交通方式再填城市。
2. **填城市**：两个「请选择城市」select（modal 内坐标约 516,317 / 771,317，仍以实测为准）：
   - 点击 → `type "城市名"` → 搜索结果下拉中选**城市级**选项
   - ⚠️ 搜索结果分「城市」与「区/县」两节，叶元素文本可能同名（如「广州」vs「广州市区」）。
     取 `textContent.trim() === '城市名'` 的**第一个**匹配（城市节在前）；误选区县级会显示成「广州市区」。
   - 已选错时：重新点开该 select → type 搜索 → 重选城市级。
3. **填出发日期**：点日期输入框（placeholder「请选择日期」，约 541,397）弹日历面板。
   - 月份导航：`[class*=picker-header-prev-btn]` / `next-btn`（**避开 super-prev/super-next**，
     那是跨年跳转，容易跳到 2025 年）。默认打开当月（2026-12），目标 11 月时点一次 prev。
   - ⚠️ **相邻月尾随格陷阱**：11 月视图第一行还排着 10 月的尾随日期，同一天数出现两个单元格
     （如 26 在 row1[514,511]=10月、row5[624,631]=11月）。选**类名含 `eui-picker-cell-in-view`
     且不含 `cell-selected`** 的那个，或 y≈631 行（11 月最后一周所在行）的格。
   - 切月后 React 异步重渲染：先 `sleep 1-2` 再重新 `getBoundingClientRect` 取坐标，不要用旧坐标。
   - 输入框 readOnly，键盘输入无效，只能点选。
4. **保存段**：点 modal 内「保存」（约 932,483）。
   验证：`.trips-item` 列表逐行读 `[class*=date-line]/[class*=trip-type]/[class*=start]/[class*=end]`。

### 5.3 立即存草稿
- **每保存一段行程就点一次「存草稿」**（抽屉底部按钮，scrollIntoView 后取坐标）。
- 出现「保存成功」toast 才算成功；存草稿后抽屉会关闭，需重新打开草稿继续下一段。
- 打开新段弹窗时注意：弹窗新增（添加单程）与编辑已有段（编辑行程）都可能开在相同位置，
  点 `.trips-item` 行时避开与「单程」按钮重叠的坐标，优先点行内 `date-line` 文本。

## 6. 预计金额与提交

- 预计金额：placeholder「请输入预计金额」的 input，点击后 `type "36214.80"`；
  验证其下方大写自动生成（如「叁万陆仟贰佰壹拾肆元捌角」）。金额=报销单合计。
- 提交：抽屉底部「提交」→ 弹「审批流程/推送考勤数据/EBot」确认框（eui-modal）→ 点框内「提交」
  → 「提交成功，请耐心等待审批」→ 点「知道了」。
- 提交后单据从「我的单据」待提交列表消失，进入审批流。

## 7. 验证清单（提交前）

- [ ] 成本中心 = {{成本中心}}；法人实体 = {{公司简称}}
- [ ] 行程段数与城市/日期/交通方式逐行核对（从 `.trips-item` 读取）
- [ ] 天数、起止日期与行程段首尾一致
- [ ] 预计金额与报销单合计一致
- [ ] 最后一次「存草稿」出现「保存成功」

## 8. 踩坑记录（2026-12-01 实战，避免重复犯错）

以下每条都实际翻过车，按出现顺序编号：

1. **行程段没存草稿 → 前功尽弃**：会话中断/浏览器崩溃后草稿里只剩头部字段，
   已填的行程段全丢，只能重填。→ **每保存一段立即「存草稿」**，出现「保存成功」才算数。
2. **snapshot/screenshot/run-code 必挂**：合思 SPA DOM 过大，这三个命令稳定失败。
   → 全部用 eval + innerText + 真实鼠标键盘（见第 2 章），失败后不要反复重试同一命令。
3. **mousemove 参数顺序是 x,y**：从 innerText 汇总坐标时若输出格式写成 `y,x`，
   直接喂给 mousemove 会点到屏幕外或错误位置。→ 统一在 eval 里返回 `[x,y]`。
4. **Escape 会关掉单据抽屉**：用 `press Escape` 测试键盘可用性时，把已打开的编辑抽屉关掉了。
   → 不要在表单打开时随意发全局按键。
5. **React 受控输入 `fill` 无效**：值不进组件 state。→ 点击聚焦后用 `type` 逐键输入。
6. **下拉树节点 `el.click()` 不生效**（法人实体）：React 合成事件不吃程序化 click。
   → 改真实鼠标 `mousemove+mousedown+mouseup` 按坐标点。
7. **先填城市后切交通方式 → 城市被清空**：交通方式单选切换会重置城市（不同交通方式可选城市不同），
   保存时报「出发城市不能为空/到达城市不能为空」。→ **弹窗内先点交通方式，再填城市**。
8. **城市误选区县级**：搜索结果「城市」节在前、「区/县」节在后，叶元素文本相近
   （广州 vs 广州市区），按「取最后一个匹配」选到了区县级，显示成「广州市区」。
   → 取 `textContent.trim()===城市名` 的**第一个**匹配；已选错则重开下拉重选。
9. **日历点 super-prev 跳年**：`super-prev/super-next` 是跨年跳转，误点直接跳到 2025 年。
   → 只用 `picker-header-prev-btn/next-btn` 逐月切换。
10. **相邻月尾随格陷阱**：11 月视图第一行还排着 10 月的尾随日期，同一天数出现两个单元格
    （26@row1=10月 vs 26@row5=11月），点了 row1 的 26 结果日期停在 2026.10.26 反复改不掉。
    → 选类名含 `eui-picker-cell-in-view` 且不含 `cell-selected` 的格；
    列出所有同日数格子的坐标+类名后再点。
11. **切月后用旧坐标点击无效**：React 异步重渲染，切月后立刻测的坐标可能是旧 DOM 的。
    → 切月（eval 里 click next/prev）→ `sleep 1-2` → **重新** getBoundingClientRect → 再鼠标点击。
12. **新增段按钮与行程行坐标重叠**：scrollIntoView 后「单程」按钮和某行程行中心可能几乎同坐标，
    想编辑已有段却点开了新的空弹窗（弹窗标题「添加单程」vs「编辑行程」可区分）。
    → 编辑已有段优先点行内 `date-line` 文本；点开后先核对 modal 标题与字段值。
13. **eval JS 字符串含双引号截断 bash 参数**：`style*="display: none"` 这类写法会让整条命令解析失败。
    → eval 里一律用单引号，避免写含双引号的 CSS 选择器。
14. **视口外元素点不到**：按钮 y>900 时鼠标事件落空（不报错，就是没反应）。
    → 先 `scrollIntoView({block:'center'})`，再重新取坐标。
15. **会话/浏览器频繁崩溃**（`Broker request outcome unknown: execution attempt 不存在或已关闭`）：
    不影响服务器端已存草稿。→ `playwright-cli close` 重开 → 重新 goto → 点草稿卡片继续。
16. **提交确认框是 eui-modal 不是 ant-modal**：检查弹窗时只查 `.ant-modal-content` 会漏掉它。
    → 提交后同时查 `ant-modal-content` 与 `eui-modal-content`。
