# Single-Product User Task Library Skill（单品售前用户任务库全链路 Skill）

> 将单品售前话术从“堆砌参数的 FAQ 清单”，升级为 **「一任务一 Sheet + 冰山顾虑破局策略 + 五段式纵深剧本与衍生追问 + 克制自然回复风格 + 调前/调后自动化成效图表」** 的标准作业体系。

## 核心特点

1. **严格纯售前锁口径**：剥离售后队列、售后意图与购后伪售前文本，建立 **全品 → 任务级 → 场景级** 三层当日成交率基线，拒绝用会话级转人工率误判单一问题。
2. **一任务一 Sheet 架构**：不把所有人群硬塞在一张大表里。`Sheet 1（00_大盘与任务追踪图表）` 负责管理追踪与 3 张原生动态图表；`Sheet 2..N（T1~T7）` 每个独立人群/用户任务独占 1 个 Sheet，打开即可直接复制话术。
3. **策略思考置顶 + 五段式纵深**：每个任务 Sheet 顶部固定 `Who/What/How` + `【深度思考与破局策略】`，正文按「一提问 → 二共情（含衍生追问与应急预案）→ 三价值 → 四权威 → 五增值收口」纵向展开。
4. **克制、精准、留余地的回复风格（6 大铁律）**：不把快递/静音承诺说死、不编造未核实数字、不承诺主观效果、透明交代收费/批次/距离边界、零新困惑洗护指令、补齐熄灯/断连/进水/改地址/开票等真实细节追问。
5. **跨平台可导入**：内置 `scripts/build_task_library_workbook.py`，一键生成含原生动态图表的 `.xlsx`，可直接导入钉钉在线表格 / 飞书表格 / Excel 使用。

## 目录结构

```text
single-product-user-task-library/
├── SKILL.md                                    # Skill 触发规则与 6 步核心工作流
├── README.md                                   # 项目说明与快速上手
├── install.sh                                  # macOS / Linux 一键安装脚本
├── install.ps1                                 # Windows PowerShell 一键安装脚本
├── references/
│   ├── 01_data-caliber-and-task-mining.md      # 严格纯售前口径、三层转化率与追问共现挖掘
│   ├── 02_script-design-and-style-guide.md     # 五段式设计心法、6 大克制回复风格铁律与任务蓝图
│   └── 03_workbook-architecture-and-tracking.md# 8-Sheet 布局规范、3 张原生动态图表与智能客服闭环
└── scripts/
    └── build_task_library_workbook.py          # 一键生成 8-Sheet 标准样板工作簿（含动态图表）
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

## 快速试用生成样板 Excel

```bash
pip install openpyxl
python3 scripts/build_task_library_workbook.py --output ./demo_task_library.xlsx
```

## 隐私与脱敏说明

本仓库为公开方法论与通用样板 Skill，所有示例数据均已脱敏，不含真实客户信息、内部人员实名或企业私有数据库连接。实际用于企业内部单品时，建议在本地离线处理原始会话数据后再填充至本模板。
