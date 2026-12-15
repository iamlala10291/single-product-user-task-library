# 团队共创指南（Collaborator 分支 + PR 协作规范）

欢迎一起共创维护 `single-product-user-task-library`！为保证公开仓库的内容质量与脱敏安全，所有改动统一走 **「新建分支 → 本地测试与脱敏 → 提 Pull Request → 主管审核合并」** 流程。

---

## 一、首次拉取仓库

收到 GitHub 协作者邀请并点击 **Accept invitation** 后，在本地执行：

```bash
git clone https://github.com/iamlala10291/single-product-user-task-library.git
cd single-product-user-task-library
```

---

## 二、日常共创 4 步走

### 第 1 步：先同步最新 `main`，再建自己的功能分支
```bash
git checkout main
git pull --ff-only origin main
git checkout -b feat/你的改动简称   # 例如 feat/male-category-cases 或 fix/qa-checklist
```

### 第 2 步：修改文档 / 脚本，并跑通全部单元测试
```bash
python3 -m unittest discover -s tests -v
```
所有测试必须显示 `OK`（包含公式校验与话术红线自动巡检）。

### 第 3 步：公开发布脱敏自检（必须 0 泄露）
提交前请确认改动中**绝对不含**：
- 真实客户昵称、手机号、订单号、原始聊天记录全文
- 内部员工实名、未公开的店铺内部经营数据（允许保留醉清风公开版服务理念与公开子品牌心智，不含私有运营细节）
- 真实商品链接 ID、本地磁盘路径（如 `/Volumes/...`、`/Users/...`）或企业内网接口地址
- 未脱敏的真实经营营收、单品完整销量或私有数据库凭证

### 第 4 步：推送分支并发起 Pull Request（PR）
```bash
git add -A
git commit -m "feat: 简述本次共创改动"
git push -u origin feat/你的改动简称
```
随后打开 GitHub 仓库页面，点击 **Compare & pull request**，勾选 PR 模板里的脱敏与测试清单，等待仓库管理员审核合并即可。

---

## 三、建议分工边界
- **方法论与手册（`references/`、`SKILL.md`、`README.md`）**：补充品类适配、多轮分支、系统实操踩坑、质检清单与脱敏样板。
- **脚本与单测（`scripts/`、`tests/`）**：新增模板字段或校验规则时，请同步补齐 `tests/test_workbook.py` 对应单测。
