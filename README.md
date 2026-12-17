# Single-Product User Task Library Skill（单品售前「用户任务库」全链路 Skill）

> **把客服团队从“一线应答部门”，升级为跨部门的客户洞察与经营反馈中枢。**
>
> 这是一套面向电商单品售前转化的 **Agent Skill + 自动化工作簿生成工具**。它把零散的参数 FAQ 和生硬的“AI 模板腔话术”，升级为 **「吃透一个单品」的全链路作战体系**：严格纯售前锁口径 × 一任务一 Sheet 架构 × 去 AI 味真人白话 × 愉悦预期与价值感塑造 × 人机双轨与多轮分支 × 750px 图文规范 × 调前/调后自动化动态图表。

---

## 一、直观感受：普通话术 / AI 模板腔 vs 本 Skill 调优后

很多人用大模型写售前话术，容易写出**满屏“亲爱的 + `～`”、法务说明书腔、一上来就打退堂鼓或把天聊死**的废话。本 Skill 用明确的风格红线与买家视角自检，把话术拉回“活人高转化客服”的手感：

| 高频痛点场景 | ❌ 常见 AI 模板腔 / 防客诉腔 | ✅ 本 Skill 产出（真人短气泡 `\|\|` + 价值与预期引导） |
| :--- | :--- | :--- |
| **嫌贵 / 优惠礼赠临门** | “理解您比价~ 我帮您看别家是不是同款同规格；链接还送润滑液很划算。” *(主轴锁死比价，没有收货画面)* | **先画面再落地**（分册不同画面不同，见 [02c](references/02c_category-imagination-playbook.md)）：仿真阳具例 → `打开是温润软弹的液态硅胶，涂上润滑一点一点送进去，深浅快慢都在您手里，想停就停。` `\|\|` `第一次建议小号；这单带润滑和穿戴裤的话开箱就能用。您想先拿小号还是中号？` *(客户揪住「别家更便宜」时，才轻带回体验差异，绝不开场邀战比价)* |
| **怕买回去没感觉 / 拆封不退** | “拆封不退是行业规则。体验因人而异，如果是商品质量问题，按本单质保政策处理。” *(下单前反复提“质量问题”，破坏购买期待)* | `贴身用品拆封后按卫生规范确实不支持无理由退换，这也是为了保证每台到手都是全新未拆封的。` `\|\|` `其实新手最容易享受上手的节奏，是第一次涂点水溶性润滑液、从1档柔和档慢慢感受，给身体几分钟进入状态，找到舒服的点再按心情调档，把它当成一段轻松的独处时光，很容易找到自己的节奏。` |
| **追问资料未登记的细分参数** *(如最慢档每分钟几次)* | “抱歉亲，具体次数资料里没有标注，我帮您跟产品确认，稍后回复您。” *(查表式摊手，直接把天聊死)* | `实际体验并不是次数越多越好，太快没缓冲反而容易生硬。这款支持多档调速，从轻柔慢档慢慢过渡到强节奏，衔接很顺滑。` `\|\|` `您平时更偏爱温柔循序渐进的放松感，还是喜欢节奏明快一点的？` |

---

## 二、完整十步作战流程（具体每一步怎么做）

```mermaid
flowchart LR
    S1["1. 取数去噪<br/>近3月纯售前+6类去噪"] --> S2["2. 实测场景<br/>逐条测场景+留session"]
    S2 --> S3["3. 先补核心词<br/>无法识别二次分类复跑"]
    S3 --> S4["4. 拆任务填主表<br/>4标准拆任务+14列主表"]
    S4 --> S5["5. 对旧话术拍冲突<br/>拉原话术忌答+T-1拍板"]
    S5 --> S6["6. 写双出口白话<br/>语气锚点+人机双轨+追问"]
    S6 --> S7["7. AE质检与绑定<br/>12条打勾+9项系统绑定"]
    S7 --> S8["8. 出表与成链导入<br/>3字段成链+强制原问答"]
    S8 --> S9["9. 决策树与留存<br/>HTML决策树+主表存档"]
    S9 --> S10["10. 周度闭环反哺<br/>W1~W4回填+页面优化"]
```

| 步 | 负责角色 | 具体怎么做（操作指引） | 产出物 | 验收卡口（不达标不往下走） | 对应手册 |
| :---: | :--- | :--- | :--- | :--- | :--- |
| **1** | 训练师 | 用**链接 ID 正则反查**导出近 3 个月（至少 ≥3 周）会话明细；4 步清洗剥离售后与伪售前；删 6 类噪音但保留业务碎片并做上文继承；算出全品当日成交率基线 | 严格纯售前全量原声表 | 原声未抽样、可归类率 ≥85%、单链接命中率 3%–10% | [01](references/01_data-caliber-and-task-mining.md) · [07](references/07_ten-step-production-sop.md) |
| **2** | 训练师 | 将全量原声**逐条实测**智能客服当前命中的场景名（绝不按规则推算，并同步保留 `session_id`） | 原声→场景对照表 | 场景数为几百量级，且保留会话归属 | [07](references/07_ten-step-production-sop.md) |
| **3** | 训练师+主管 | 抽出「无法识别 + 表达疑问」原声，结合系统已有行业场景清单做二次分类（严禁自造场景名），**先补核心词复跑验证**再写话术 | 修正后场景归属表 | 人工逐条审过，复跑后无法识别率明显下降（目标 <10%） | [01](references/01_data-caliber-and-task-mining.md) · [07](references/07_ten-step-production-sop.md) |
| **4** | 主管+训练师 | 用 **4 条硬标准**拆出 5–10 个用户任务；算「下一句」追问；**逐品穷尽买家问法**填 **14 列主表**——同语义答案可共用但**全部问法变体都收录**，语义／答法不同必须剥场景；训练师对每条问法**实测命中场景**；长尾进兜底层 | 任务边界 + 14 列主表 + 问法命中测试记录 | 任务数锁定、I 列变体穷尽、K 列顾虑非空、同义簇变体命中正确场景＝100% | [01](references/01_data-caliber-and-task-mining.md) · [07](references/07_ten-step-production-sop.md) · [08](references/08_multi-category-adaptation.md) |
| **5** | 训练师+主管 | 拉取系统原话术（回填 4 列，重点提取灰底框完整版与**忌答**）；按三源可靠性排序核查 5 类事实冲突，交运营/产研在 T-1 拍板定死唯一口径并挂**版本戳** | 原话术参考 + 冲突拍板表 | 0 处参数打架；未拍板项已改用保守表述 | [01](references/01_data-caliber-and-task-mining.md) · [06](references/06_qa-checklist-and-guardrails.md) |
| **6** | 训练师 | 先定店铺**语气人设锚点**；按五段式心法 + 去 AI 味红线撰写**双出口初稿**：机器人版单句自包含 ≤150 字，人工版用 `\|\|` 短气泡（15–45 字）；探需只问会改变 SKU 结论的 2–3 项；主动补齐第 4 段权威与第 5 段临门；完成**素材先核**与成品 5 问/FABE 校验 | 双出口话术 + 多轮分支树 | 过 4 项买家视角自检 + 成品 5 问，0 表演腔与未核素材 | [02](references/02_script-design-and-style-guide.md) · [02b](references/02b_multi-turn-branches-and-rewrites.md) · [05](references/05_complete-benchmark-playbook.md) |
| **7** | 组长+训练师 | 逐条执行 **`99_上线前AE质检表`**（A 事实 / B 红线 / C 结构 / D 匹配 / E 三端实测）；核对 **9 项系统绑定**（尤其订单状态限「售前,发货前」防抢答售后、单图 ≤5M） | 审核通过话术 + 绑定清单 | A–E 12 项全部打勾、10 类禁用词 0 命中 | [06](references/06_qa-checklist-and-guardrails.md) · [07](references/07_ten-step-production-sop.md) |
| **8** | 训练师 | 运行 `build_task_library_workbook.py --input ...` 一键生成多 Sheet 工作簿（可导入钉钉/飞书）；智能客服按 **3 字段成链**（首次回复+二次回复+上文核心词）批量导入，7 类高危项锁死**强制原问答** | 多 Sheet 工作簿 + 已导入知识库 | 导入成功数 = 提交数，测试窗抽检 10 条命中 | [03](references/03_visual-cards-and-cross-team-loop.md) · [04](references/04_workbook-architecture-and-tracking.md) · [07](references/07_ten-step-production-sop.md) |
| **9** | 训练师+组长 | 14 列主表按版本号共享留存（旧版不删）；基于 [decision_tree_template.html](assets/decision_tree_template.html) 汇编本品选款决策流程图用于新人培训 | 归档主表 + 决策树 HTML | 团队可查可复训，知识组织层与对话执行层对齐 | [assets/decision_tree_template.html](assets/decision_tree_template.html) · [07](references/07_ten-step-production-sop.md) |
| **10** | 组长+主管 | 上线 48h 内抽检 30 条真实会话记返工频次；每周在 `00_大盘与任务追踪图表` 回填 W1–W4 成交率与命中率，3 张图表自动出净提升（pp）；连续 2 周达标定版，高频仍居高不下项回传运营改详情页/随箱卡 | 周度追踪看板 + 页面反哺单 | 四项指标有基线有回填，形成话术+页面双闭环 | [03](references/03_visual-cards-and-cross-team-loop.md) · [04](references/04_workbook-architecture-and-tracking.md) |

---

## 三、核心能力：解决电商售前 6 大真实业务痛点

1. **拒绝“脏数据定方向”**：明确 3 大数据避坑铁律——拉长至近 3 个月并披露缺口、4 步严格剥离售后与购后伪售前、**禁止用会话级转人工率误判单个简单场景（如隐私发货）**，建立「全品 / 任务 / 细分场景」三层当日成交率基线与红黄绿灯分级。
2. **拒绝“一张大表塞所有人群”**：按真实人群与任务动机拆成 `00_大盘与任务追踪图表 + T1~TN 一任务一 Sheet`，每个任务顶部写清 `Who / What / How` 与 `【深度思考与破局策略】`，一线客服打开就能直接复制，管理层打开 `Sheet 1` 一眼看清 ROI。
3. **拒绝“AI 表演腔、法务腔与自证清白”**：
   - 写前先定**店铺语气锚点**（称呼习惯、人设 + 3–5 条本店真实高转化原话）；
   - 明确**禁用清单**：禁表演式共情（`扫兴/满心期待/换谁都会……`）、禁自证清白口癖（`我跟您说实话/实话实说/我不乱报`）、禁过度承诺（`绝对静音/无条件换新/100%`）、禁 AI 书面标点（`——`、`；`、括号长免责）；
   - **先造收货／使用的美好想象，少把对话拉回负面词或比价**；临门与嫌贵按「先造画面 → 立体验 → 轻接礼赠／规格 →（仅必要时）探参照 → 给路径」，十八分册主轴见 [02c](references/02c_category-imagination-playbook.md)。Agent／OpenClaw：**仅临门意图按需精读对应分册一节**，不整本灌入、不为提速改成卖点软说。
4. **拒绝“一问一答卡壳”与人机混用**：
   - 基于真实会话共现拆出**多轮条件分支（已知不重问 + 客户回什么怎么跟）**；
   - 区分**机器人强制原问答（单条自包含、结论前置）**与**人工跟进（`||` 短气泡 15–45 字 + 轻钩子）**；
   - 内置**缺参数/缺资料时的冰山三步承接法**，不瞎编也不查表式摊手。
5. **拒绝“参数幻觉、素材放空炮与合规踩雷”**：
   - 上线前必查 5 类高频事实口径冲突（硬件参数 / 分贝参照 / 充放电与分批次快充 / APP 切换 / 加温室温边界）；
   - 严守**素材先核再写**（确认库里确有可发原件再写进话术，不用“稍后发您”缓冲）、750px 边界说明卡与安全红线（如禁教盖被子降噪、电器进水禁教晾干再通电）。
6. **拒绝“改完话术没下文”**：内置 [build_task_library_workbook.py](scripts/build_task_library_workbook.py) 一键生成含 **3 张原生动态图表**（周度大盘趋势 / 各任务调前 vs 调后 / TOP 红灯场景调前 vs 调后）、事实冲突拍板表、未覆盖问法登记区的标准 `.xlsx`，可直接导入钉钉在线表格 / 飞书表格 / Excel 自动联动刷新。

---

## 四、5 分钟快速上手

### 1. 安装 Skill 到本地 Agent 环境

#### macOS / Linux
```bash
git clone https://github.com/iamlala10291/single-product-user-task-library.git
cd single-product-user-task-library
chmod +x install.sh && ./install.sh
```

#### Windows (PowerShell)
```powershell
git clone https://github.com/iamlala10291/single-product-user-task-library.git
cd single-product-user-task-library
.\install.ps1
```

> **更新已有安装**：安装器会保留已有目录。已在目标目录克隆本仓库的用户可在确认没有本地改动后使用 `git pull --ff-only`。手工安装过的版本可先用 `bash install.sh ../staging` 或 `.\install.ps1 -Roots ../staging` 在临时目录试装，对照差异再合并。

### 2. 用“折叠通勤杯”示例跑通自己的商品工作簿

需要 Python 3.9+ 和 `openpyxl`。在仓库外复制并改写 [scripts/input.example.json](scripts/input.example.json)，按 [字段说明与验收办法](references/04_workbook-architecture-and-tracking.md) 核对后生成：

```bash
python3 -m pip install openpyxl
python3 scripts/build_task_library_workbook.py --input scripts/input.example.json --output example.xlsx
```

若想预览完整的 8-Sheet 脱敏样板（含 7 大人群任务与 3 张动态图表），可省略 `--input` 运行：

```bash
python3 scripts/build_task_library_workbook.py --output ./demo_task_library.xlsx
```

> ⚠️ 演示样板中的参数、售后政策、目标和问法仅供学习结构与语气，**不能直接沿用到其他商品或直接导入机器人**。每个单品必须从真实会话重新提炼任务，并按人工、机器人、详情页三端分别实测后上线。

### 3. 运行单元测试与红线巡检

```bash
python3 -m unittest discover -s tests -v
```

测试套件会自动校验：派生转化率计算、图表数据区引用、异常输入拦截，以及样板话术是否触发禁用词/安全红线。

---

## 五、直接发给 AI 的标准指令模板

安装好本 Skill 后，可以直接把以下指令发给支持 Skills 的 AI Agent（替换括号内容）：

```text
请使用 single-product-user-task-library 技能，帮我彻底吃透【单品名称 / 商品ID】：
1. 基于我提供的近3个月售前会话数据，按严格纯售前口径清洗（剥离售后与伪售前），算出全品、各用户任务、各细分场景的当日成交率与追问共现；
2. 交叉核对商品知识库与线上旧话术，先列出所有事实口径冲突；
3. 先与我确认本店客服语气人设（称呼、风格与3-5条高转化原话），再按「00_大盘与任务追踪图表 + T1~TN 一任务一Sheet」输出完整工作簿；
4. 全部话术按去AI味红线校准（自然白话、人工用 || 分短气泡、先造愉悦画面与价值感、缺参数走冰山承接、不写未核素材与自证清白口癖），过完4项买家视角自检后生成含3张原生动态图表的 Excel。
```

---

## 六、工作簿交付结构一览

| Sheet | 面向角色 | 核心内容 |
| :--- | :--- | :--- |
| **`00_大盘与任务追踪图表`** | 客服主管 / 运营 / 负责人 | 全品周度趋势表 + 各任务调前 vs 调后 W1–W4 成效表 + 红灯场景追踪表 + 事实冲突拍板表 + 未覆盖问法登记区 + **3 张原生动态图表** |
| **`T1_任务简称` ~ `TN_任务简称`** | 一线客服 / AI 训练师 | 顶部 `Who / What / How` 与 `【深度思考与破局策略】`；正文 10 列（对话阶段 / 用户顾虑 / 细分场景与追问 / 快捷编码 / 标准话术 / 已核图文素材 / 设计逻辑 / 旧话术漏洞与版本演进 / 调前基线 / 调后最新转化） |
| **`99_上线前AE质检表`** | 客服组长 / 质检 | 内置 A 事实 / B 红线 / C 结构 / D 匹配 / E 抽检闭环 12 条上线前逐项打勾卡口与返工记录 |

---

## 七、仓库目录与手册导航

```text
single-product-user-task-library/
├── SKILL.md                                         # Skill 触发规则、10 条验收门禁与 6 步工作流
├── README.md                                        # 项目总览、效果对比与快速上手
├── README_团队上手指南.md                             # 客服主管 / AI 训练师 / 运营 10 分钟落地指南
├── install.sh / install.ps1                         # macOS / Linux / Windows 一键安装脚本
├── references/
│   ├── 01_data-caliber-and-task-mining.md           # 严格纯售前锁口径、3 大避坑铁律与 5 类事实冲突
│   ├── 02_script-design-and-style-guide.md          # 醉清风服务理念底座、语气人设锚点、真人白话与去AI味红线、议价价值感、缺参数承接与售后四步
│   ├── 02b_multi-turn-branches-and-rewrites.md      # 4 套多轮条件分支树（人机双轨）+ 5 组 Bad→AI腔→真人高转化改写
│   ├── style_guardrails.json                        # 机器可读的红线词与服务理念体检规则（单测与批量评测共享）
│   ├── 03_visual-cards-and-cross-team-loop.md       # 图文结合规范、750px 边界卡、素材先核红线、强制原问答与页面反哺
│   ├── 04_workbook-architecture-and-tracking.md     # 多 Sheet 布局、JSON 字段说明、公式验收与双周复盘方法
│   ├── 05_complete-benchmark-playbook.md            # 经实战打磨的 7 大用户任务完整脱敏样板（真人白话校准版）
│   ├── 06_qa-checklist-and-guardrails.md            # 上线前 A–E 质检打勾清单、10 类可执法禁用词、三源排序与三工位分工
│   ├── 07_ten-step-production-sop.md                # 全链路十步生产 SOP（14 列主表、场景实测、双出口交付、9 项绑定与导入排错）
│   └── 08_multi-category-adaptation.md              # 5 大品类（女用/男用/内衣/避孕套/情趣液体）适配差异、任务模板与禁忌
├── assets/
│   └── decision_tree_template.html                  # 单品选款决策流程图 HTML 模板（五段式 × 6 轮对话执行层）
├── scripts/
│   ├── build_task_library_workbook.py               # 标准工作簿、3 张原生动态图表与 99_上线前AE质检表生成器
│   └── input.example.json                           # 跨品类通用的折叠杯输入样例（JSON）
└── tests/
    └── test_workbook.py                             # 自动化单测（公式/图表/校验 + 话术红线自动巡检）
```

---

## 八、关联技能与团队协作交接

本 Skill 可独立使用，也可与同系列另外两个开源 Skill 组成「单品复核 → 品类洞察 → 售前任务库」闭环。例如面对同一句客户咨询“放包里方便吗”（可能关心空杯折叠尺寸，也可能担心装水后漏水）：

1. **单品复核**（[product-voc-onepage-skill](https://github.com/iamlala10291/product-voc-onepage-skill)）：区分购买前担忧和已发生的漏水，核实同一笔订单是否被重复计算；
2. **品类用户洞察**（[zqf-category-user-insight](https://github.com/iamlala10291/zqf-category-user-insight)）：比较不同规格和渠道，结合回访还原使用过程并记录反例；
3. **售前任务库（本仓库）**：分出空杯收纳和装水携带两条追问，分别核对人工、机器人与详情页，上线后按 W1–W4 复测转化。

> 跨团队交接只传递脱敏场景、统计范围、分子分母、证据等级和待核项；各工具输入格式不同，按字段说明映射，示例数字不跨表拼接。

---

## 九、隐私与脱敏说明

本仓库为公开方法论与通用样板 Skill，所有示例数据均已彻底脱敏，不含真实客户信息、企业内部人员实名、私有数据库或内网链接。实际应用于企业内部单品时，请在本地离线清洗原始会话数据后再填入模板。

---

## 十、更新记录（公开仓库）

| 日期 | 提交 | 摘要 |
| :--- | :--- | :--- |
| 2026-12-17 | `7874eda` | **同语义多问法全收录 + 训练师逐条测命中**：答案可共用，每一种问法变体必须进 I 列／触发词；训练师对每条问法实测定位场景，飘景或无法识别＝未过关（见 [01](references/01_data-caliber-and-task-mining.md) §7.2、[07](references/07_ten-step-production-sop.md) 第 2–3 步、[06](references/06_qa-checklist-and-guardrails.md) D 层） |
| 2026-12-17 | `8a7cb81` | **单品问法穷尽与语义剥离**：仅完全同义可合并答案；语义不同或答法必须不同（含 Who／任务差）必须剥场景（[01](references/01_data-caliber-and-task-mining.md) §7） |
| 2026-12-17 | `5fcc18d` | **02c 按需精读、不降智不拖时延**：仅临门／优惠／嫌贵读对应分册一节；禁止用卖点软说换速度 |
| 2026-12-17 | `05d3cc1` | **新增 [02c 十八分册美好想象专册](references/02c_category-imagination-playbook.md)**：临门先分册画面再券赠；联动 `02`／`02b`／`05`／`06`／`08`／`style_guardrails.json` |