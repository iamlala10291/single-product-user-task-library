# Single-Product User Task Library Skill（单品售前用户任务库全链路 Skill）

> 把客服团队从“一线应答部门”升级为**跨部门客户与经营反馈中枢**。
> 本 Skill 将单品售前话术从零散的 FAQ 清单，升级为 **「吃透一个单品」的全链路作战体系**：严格纯售前锁口径 + 一任务一 Sheet 架构 + 销售心法与冰山同理心 + 五段式纵深剧本与多轮衍生追问 + 现有至第四版话术迭代 + 图文结合与 750px 合规卡 + 克制自然回复 6 大铁律 + 跨部门页面反哺 + 调前/调后自动化成效图表。

## 换成自己的商品

先用虚构的折叠杯通跑一次。需要 Python 3.9+ 和 openpyxl。在仓库外复制并改写 [JSON 样例](scripts/input.example.json)，按[字段说明和验收办法](references/04_workbook-architecture-and-tracking.md)核对后再配置。省略 --input 会生成原七任务演示，演示中的参数、售后承诺、目标和问法只适用于演示，不能直接沿用到其他商品。

```sh
python3 -m pip install openpyxl
python3 scripts/build_task_library_workbook.py --input scripts/input.example.json --output example.xlsx
```

每个单品从真实会话重新提炼任务。人工客服和机器人都需要覆盖，已有机器人配置先查重。模板外的问题先登记在总览底部，保留未归类问法和处理依据。客服维护答案，运营补真实漏答案例并改页面。上线前按相同问法分别测试人工、机器人和页面。

## 团队交接示例

同一句“放包里方便吗”，可能问折叠尺寸，也可能担心漏水。可任选一步独立使用。

1. 单品复核时区分购买前担忧和已发生的漏水，核实同一笔订单是否被重复计算。
2. 做品类分析时比较不同规格和渠道，邀请愿意回访的客户还原上次使用过程，记录反例。
3. 维护任务库时分出空杯收纳和装水携带两条追问，分别核对人工回答、机器人和页面，再复测。

只交接脱敏场景、统计范围、分子分母、证据等级和待核项。各工具的输入格式不同，按说明映射，示例数字不跨表拼接。

[单品 VOC 复核](https://github.com/iamlala10291/product-voc-onepage-skill) · [品类用户洞察](https://github.com/iamlala10291/zqf-category-user-insight)

## 为什么做这个 Skill？（解决 6 大真实业务痛点）

1. **拒绝“一张大表塞所有人群”**：按真实人群与任务动机拆成 `1 个大盘图表 Sheet + N 个一任务一 Sheet`，每个任务顶部写清 `Who/What/How` 与 `【深度思考与破局策略】`，干净清爽、客服打开就能直接用。
2. **拒绝“脏数据定方向”**：明确 3 大数据防坑铁律——拉长近 3 个月周期披露缺口、4 步剥离伪售前与售后意图、**禁用会话级转人工率误杀隐私发货等简单场景**，建立全品/任务/场景三层当日成交率基线。
3. **拒绝“只给话术不讲逻辑”**：每条话术融合**冰山潜台词拆解 + 销售四部曲/FABE/SPIN + 内部同理心**，写透“为什么这么设计”，并支持 **现有 → 历史 → 第一/二/三/四版** 多轮版本演进追踪。
4. **拒绝“一问一答卡壳”与重复折腾**：结合真实会话共现拆出**衍生追问链与多轮条件分支（已知不重问 + 客户回什么怎么跟）**，区分机器人单条自包含与人工 `||` 短气泡节奏，并沉淀**缺参数时的冰山四步承接法**（不编数也不查表式摊手）。
5. **拒绝“AI 表演腔、法务说明书腔与踩红线”**：明确**去 AI 味禁用词与白话翻译表**（禁表演式共情、禁过度承诺、禁破折号/分号/括号长免责、禁不核原件随口说“稍后发”、禁教盖被子降噪与进水晾干再通电）+ **750px 图文结合与强制原问答清单**。
6. **拒绝“改完话术没下文”**：内置 `scripts/build_task_library_workbook.py` 一键生成含 **3 张原生动态图表**（周度大盘趋势 / 7 大任务调前 vs 调后 / TOP10 红灯场景调前 vs 调后）的标准 `.xlsx`，可直接导入钉钉在线表格 / 飞书表格 / Excel 自动刷新。

## 目录结构

```text
single-product-user-task-library/
├── SKILL.md                                         # Skill 触发规则、10 条核心门禁与 6 步工作流
├── README.md                                        # 项目介绍与快速安装
├── README_团队上手指南.md                             # 客服主管 / AI 训练师 / 运营实战操作指南
├── install.sh                                       # macOS / Linux 一键安装脚本
├── install.ps1                                      # Windows PowerShell 一键安装脚本
├── references/
│   ├── 01_data-caliber-and-task-mining.md           # 严格纯售前锁口径、3 大避坑铁律与 5 类事实冲突
│   ├── 02_script-design-and-style-guide.md          # 语气人设锚点、真人白话与去AI味红线、缺参数冰山四步承接、口径漂移校准与买家自检门禁
│   ├── 02b_multi-turn-branches-and-rewrites.md      # 4 套多轮条件分支决策树(含人机双轨) + 5 组 Bad→AI模板腔→真人高转化改写
│   ├── 03_visual-cards-and-cross-team-loop.md       # 图文结合规范、750px 边界卡、私密合规、强制原问答与页面反哺
│   ├── 04_workbook-architecture-and-tracking.md     # 8-Sheet 布局规范、自动公式与 3 张原生动态图表
│   └── 05_complete-benchmark-playbook.md            # 经实战打磨的 7 大用户任务完整脱敏剧本样板
└── scripts/
    └── build_task_library_workbook.py               # 一键生成 8-Sheet 标准样板工作簿（含动态图表）
```

## 快速安装

### macOS / Linux
```bash
git clone https://github.com/iamlala10291/single-product-user-task-library.git
cd single-product-user-task-library
chmod +x install.sh && ./install.sh
```

### Windows (PowerShell)
```powershell
git clone https://github.com/iamlala10291/single-product-user-task-library.git
cd single-product-user-task-library
.\install.ps1
```

## 快速生成样板工作簿

```bash
pip install openpyxl
python3 scripts/build_task_library_workbook.py --output ./demo_task_library.xlsx
```

## 隐私与脱敏说明

本仓库为公开方法论与通用样板 Skill，所有示例数据均已脱敏，不含真实客户信息、内部人员实名或企业私有数据库连接。实际用于企业内部单品时，请在本地离线处理原始会话数据后再填充至本模板。

### 更新已有安装

安装器会保留已有目录。已在目标目录克隆本仓库的用户可在确认没有本地改动后使用 `git pull --ff-only`。手工安装过的版本可先用 `bash install.sh ../staging` 或 PowerShell 的 `.\install.ps1 -Roots ../staging` 在临时目录试装，对照差异再合并。不要直接用样例中的参数或承诺接待客户。
