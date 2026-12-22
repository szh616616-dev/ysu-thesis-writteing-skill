# 协作修改与提交规范（Contributing Guide）

欢迎共同维护与完善 **燕山大学硕士学位论文写作 Skill**！为避免多人协同修改导致规范冲突、文件覆盖或误传个人隐私，所有协作者与贡献者在修改和提交本仓库前，**请务必严格遵守以下规定**。

---

## 一、基本协作原则（必读）

1. **改前必先同步**：每次开始修改前，必须先执行 `git pull --rebase`，确保基于最新版本工作。
2. **严禁强制覆盖主分支**：禁止对 `main` 分支执行 `git push --force` 或直接删除他人已合并的规范条款。
3. **推荐分支 + PR 审核流程**：
   - 除微小错别字修正外，建议新建功能分支进行修改，再通过 **Pull Request（PR）** 提交审核：
     ```powershell
     git checkout main
     git pull --rebase
     git checkout -b feat/你的修改主题   # 例：feat/add-electrical-college-overlay
     ```
   - 推送分支并在 GitHub 发起 PR，由仓库维护者（`@szh616616-dev`）审核通过后合入 `main`。
4. **隐私与数据安全红线**：
   - **严禁提交**个人姓名、学号、导师姓名、手机号/邮箱等隐私信息；
   - **严禁提交**本机绝对路径（如 `C:\Users\xxx\...`、`D:\thesis\...`）；
   - **严禁提交**未公开的毕业论文原稿、实验原始数据或 `.docx` / `.doc` / `.pdf` 个人文档。

---

## 二、目录分工规范（减少合并冲突）

多人协同维护 Skill 时，请按职责修改对应文件，尽量避免多人同时大改同一个文件：

| 修改内容 | 对应文件 / 建议位置 | 注意事项 |
|---|---|---|
| 技能触发入口与总控规则 | `SKILL.md` | **严禁破坏**顶部 YAML frontmatter（`name` / `description`） |
| 燕山大学通用硕士论文排版规范 | `references/ysu-master-thesis-spec.md` | 修改字号/页边距/编号须以学校官方模板实测为准 |
| 其他学院/专业/导师的个性规范 | 新建 `references/ysu-<学院或专业>-overlay.md` | **不要直接覆盖机械/车辆规范**，独立建文件并在 `SKILL.md` 挂载链接 |
| MathType 转换与校验脚本 | `scripts/convert_mathtype.ps1`、`scripts/verify_mathtype_wmf.py` | 修改后必须实测通过 preflight 与 post 零红字检测 |
| 科研绘图样式与模板 | `assets/publication_clean.mplstyle`、`assets/publication_figure_template.py` | 保持 300 DPI、宋体+Times New Roman、刻度朝内标准 |

---

## 三、Git 提交信息规范（Conventional Commits）

所有 `git commit -m` 必须遵循统一格式，便于追踪每次规则变更：

```text
<type>(<scope>): <简明清晰的修改说明（建议50字以内）>
```

### 允许的 `<type>` 类型
- `feat`：新增规范条款、新学院模板叠加层、新自动化脚本或绘图模板
- `fix`：修复排版参数误差、脚本 Bug、公式转换报错或术语错误
- `docs`：更新 `README.md`、`CONTRIBUTING.md` 或说明文档
- `refactor`：优化提示词结构或整理目录（不改变实质规范）
- `chore`：更新 `.gitignore` 或其他杂项维护

### 正反示例
- **规范示例**：
  - `feat(ysu-spec): 补充燕山大学博士学位论文摘要字数与页眉差异`
  - `fix(mathtype): 修复行内含大括号公式的正则匹配边界`
  - `docs(readme): 补充 macOS 安装与故障排查说明`
- **禁止示例**：
  - `update`、`改了一下`、`111`、`fix bug`（无具体信息，审核将打回）

---

## 四、提交前自检清单（Checklist）

在执行 `git push` 或发起 PR 前，请逐项确认：

- [ ] 已执行 `git pull --rebase`，无未解决的冲突标记（`<<<<<<<` / `>>>>>>>`）
- [ ] `SKILL.md` 顶部 `---` YAML frontmatter 完整有效
- [ ] 新增/修改的规范与现有核心红线不冲突（MathType 7.0 默认 `Math` 样式、禁花体与粗体、首次出现专业术语中英文全称、300 DPI 科研绘图）
- [ ] 已排查未夹带任何个人姓名、本机路径、临时文件或个人论文原稿
- [ ] 若修改了 `scripts/` 下任意脚本，已在本地实测运行通过
- [ ] Commit 信息符合 `<type>(<scope>): <说明>` 规范

---

## 五、常见问题处理

- **推送被拒（`rejected - fetch first`）**：说明有其他人刚推送了新改动，执行以下两行即可同步：
  ```powershell
  git pull --rebase
  git push
  ```
- **遇到冲突不知道怎么解**：不要强推，直接把冲突文件名发给群里或让 AI 助手协助合并后再推送。

感谢每一位协作者的细致维护，共同把这套燕山大学论文写作 Skill 打磨得更好用！
