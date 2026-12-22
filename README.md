# Academic Writing Skills (YSU Master's Thesis Customized Edition)

基于开源项目 [`WenyuChiou/academic-writing-skills`](https://github.com/WenyuChiou/academic-writing-skills)（`academic-writing-skills-zh-cn` 简体中文版）与 [`ChipsAhoyM/dissertation-polisher-zh`](https://github.com/ChipsAhoyM/dissertation-polisher-zh) 深度融合定制的 **燕山大学机械硕士学位论文（车辆工程）全流程写作、润色、去 AI 痕迹与排版技能包**。

> [!IMPORTANT]
> **协作者必读**：任何向本仓库提交修改的协作者或贡献者，请先阅读并严格遵守 [**协作修改与提交规范（CONTRIBUTING.md）**](CONTRIBUTING.md)！
> 核心红线：**改前必先 `git pull --rebase` · 严禁对 `main` 强推 · 推荐建分支提 PR 审核 · Commit 按 `<type>(<scope>): <说明>` 书写 · 严禁上传个人姓名/本机路径/论文原稿。**

## 定制新增核心能力

1. **燕山大学专业学位硕士学位论文官方格式规范**（[references/ysu-master-thesis-spec.md](references/ysu-master-thesis-spec.md)）：
   - 精确提取自燕山大学专业学位硕士学位论文 Word 模板（学校代码 `10216`，机械硕士·车辆工程）。
   - 完整覆盖 A4 页面边距（上下 3.0 cm、左右 2.8 cm）、奇偶页不同双横线页眉（偶数页 `燕山大学机械硕士学位论文`，奇数页当前章名）、各级标题黑体字号（章小二 18 pt / 节小三 15 pt / 条四号 14 pt）、正文宋体+Times New Roman 小四 12 pt（首行缩进 2 字符，行距 ≥ 22 pt）、按章编号（`第1章`、`图1-1`、`表6-1`、`(4-11)`）、三线表线宽（顶底 1.5 pt / 表头 0.5 pt，表内统一五号 10.5 pt 紧凑单倍行距）与续表、制表位公式排版（18.19 / 36.38 字符）、每页 `①` 起脚注、摘要（500~650 字）与结论（≤ 2 000 字）写作红线及 GB/T 7714 参考文献规范。
2. **MathType 7.0 默认 `Math` 样式全自动转换与零错校验**：
   - 强制所有独立与行内公式采用原生 **MathType 7.0 (`Equation.DSMT4`)** 编写，统一使用默认 `Math` 样式。
   - 严格禁止花体字（`\mathcal`）、黑板粗体（`\mathbb`）、粗体（`\mathbf`/`\boldsymbol`）、`\succeq`/`\preceq`、`\begin{aligned}` 及行内 `$[`；大于等于/小于等于统一采用平底 `\ge` / `\le`。
   - 附带一键转换脚本 [scripts/convert_mathtype.ps1](scripts/convert_mathtype.ps1) 与预检/红字 WMF 自动核查脚本 [scripts/verify_mathtype_wmf.py](scripts/verify_mathtype_wmf.py)。
3. **专业术语首次中英文全称规范**：
   - 全文首次出现英文专业术语或缩写时强制标注 `规范中文全称（English Full Name, ABBR）`，锁定常用标准译名（如“克拉美–罗不等式”），后续保持全文一致。
4. **出版级科研绘图规范（燕大经典国标风格）**：
   - 单子图 4:3（300 DPI），双子图 Word 并排居中 + 原生五号宋体 `(a)/(b)` 分图题；L 型去上右边框黑轴、无背景网格线、国标斜杠单位（如 `横向坐标 Y/mm`、`RMSE/N`）、MATLAB/Origin 经典配色与直角黑框图例。
5. **中文学位论文深度润色、去 AI 痕迹与审阅报告**（[references/zh-dissertation-polisher.md](references/zh-dissertation-polisher.md)）：
   - 融合 `dissertation-polisher-zh` 精华规则并完成燕山大学模板消歧（章号 `第X章`、图 `图X-Y`、表 `表X-Y`、摘要 500~650 字分号关键词、结论 ≤ 2 000 字）。
   - 支持 `.docx`/`.doc`/`.pdf`/`.tex` 与文本粘贴，自动执行八条核心润色规则（灭“我们”、删 AI 填充词、校准“本文/本章/本节”作用域、破机械三段式、章节衔接、术语一致、精确动词、量化表述）、A/B 类论文专项检测、跨章术语/符号/GB/T 7714 参考文献一致性审计，并生成 70 分制结构化 `{文件名}_审阅报告.md`。

## 在 Antigravity / Claude Code / Cursor 中安装使用

将本仓库克隆到全局 Agent 技能目录，新开对话即可自动生效：

```powershell
# Windows (Antigravity 全局技能目录)
git clone https://github.com/szh616616-dev/ysu-thesis-writteing-skill.git "$HOME\.agents\skills\academic-writing-skills-zh-cn"
```

```bash
# macOS / Linux (Antigravity 全局技能目录)
git clone https://github.com/szh616616-dev/ysu-thesis-writteing-skill.git ~/.agents/skills/academic-writing-skills-zh-cn
```

> 使用 Claude Code / Codex 时，可将克隆目标路径替换为 `~/.claude/skills/ysu-thesis-writing-skill` 或 `~/.codex/skills/ysu-thesis-writing-skill`。

## 常用脚本命令

```powershell
# 1. Word 草稿公式合规预检（拦截花体字、\mathbf、aligned、$[ 等）
python scripts/verify_mathtype_wmf.py --mode preflight draft.docx

# 2. 批量将 Word 草稿中的所有 \[...\] 与 $...$ 转换为原生 MathType 7.0 对象
powershell -ExecutionPolicy Bypass -File scripts/convert_mathtype.ps1 -InputPath draft.docx -OutputPath final_mt.docx

# 3. 转换后自动检测 0 红字报错 WMF 与 0 残留符号
python scripts/verify_mathtype_wmf.py --mode post final_mt.docx
```

## 协作修改与提交规范

本项目欢迎同门及燕山大学同学共同完善！提交任何改动前，请务必查阅完整的 [**CONTRIBUTING.md**](CONTRIBUTING.md) 并遵循以下要点：

1. **先同步再修改**：动手前执行 `git pull --rebase`，建议新建分支（如 `feat/xxx`、`fix/xxx`）并提 Pull Request（PR）审核合并，**禁止对 `main` 强推**。
2. **规范 Commit 信息**：统一采用 `<type>(<scope>): <说明>`（如 `feat(ysu-spec): 补充某学院模板细则`、`fix(mathtype): 修复公式校验边界`）。
3. **分文件协作减少冲突**：其他学院或专业差异规范请新建 `references/ysu-<学院或专业>-overlay.md`，避免直接覆盖现有通用模板。
4. **严格保护隐私**：严禁上传个人姓名、学号、导师姓名、本机绝对路径及个人论文 `.docx`/`.pdf` 原稿。
5. **PR 自动校验**：提交 PR 时请如实填写系统自动加载的 PR 模板并勾选全部自检项。

## 致谢与许可

上游核心学术写作框架来自 [WenyuChiou/academic-writing-skills](https://github.com/WenyuChiou/academic-writing-skills)，中文学位论文去 AI 痕迹与逐章审阅工作流融合自 [ChipsAhoyM/dissertation-polisher-zh](https://github.com/ChipsAhoyM/dissertation-polisher-zh)，本仓库在二者基础上完成了燕山大学机械硕士学位论文模板消歧整合与 MathType 7.0 自动化工具链扩展。
