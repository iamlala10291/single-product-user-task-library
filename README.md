# Single-Product User Task Library Skill（单品售前用户任务库全链路 Skill）

> 把客服团队从“一线应答部门”升级为**跨部门客户与经营反馈中枢**。
> 本 Skill 将单品售前话术从零散的 FAQ 清单，升级为 **「吃透一个单品」的全链路作战体系**：严格纯售前锁口径 + 一任务一 Sheet 架构 + 销售心法与冰山同理心 + 五段式纵深剧本与多轮衍生追问 + 现有至第四版话术迭代 + 图文结合与 750px 合规卡 + 克制自然回复 6 大铁律 + 跨部门页面反哺 + 调前/调后自动化成效图表。

## 为什么做这个 Skill？（解决 6 大真实业务痛点）

1. **拒绝“一张大表塞所有人群”**：按真实人群与任务动机拆成 `1 个大盘图表 Sheet + N 个一任务一 Sheet`，每个任务顶部写清 `Who/What/How` 与 `【深度思考与破局策略】`，干净清爽、客服打开就能直接用。
2. **拒绝“脏数据定方向”**：明确 3 大数据防坑铁律——拉长近 3 个月周期披露缺口、4 步剥离伪售前与售后意图、**禁用会话级转人工率误杀隐私发货等简单场景**，建立全品/任务/场景三层当日成交率基线。
3. **拒绝“只给话术不讲逻辑”**：每条话术融合**冰山潜台词拆解 + 销售四部曲/FABE/SPIN + 内部同理心**，写透“为什么这么设计”，并支持 **现有 → 历史 → 第一/二/三/四版** 多轮版本演进追踪。
4. **拒绝“一问一答卡壳”**：结合真实会话共现拆出**衍生追问链与多轮条件分支（客户回复什么怎么跟）**，并补齐熄灯、代收、首次时长、断连排查、进水应急、改地址、开电子发票等真实细节。
5. **拒绝“硬推销腔与参数幻觉”**：沉淀 **6 大克制回复铁律**（不把承诺说死留余地、不编造未核实数字、不承诺主观效果、收费/批次/距离透明、零新困惑洗护、不拉踩竞品）+ **750px 图文结合与强制原问答清单**。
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
│   ├── 02_script-design-and-style-guide.md          # 销售心法、冰山同理心、多轮条件分支、6 大风格铁律与 1-4 版迭代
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
