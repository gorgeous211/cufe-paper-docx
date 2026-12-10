# 项目执行规则（AGENTS.md）

## 全局红线
- **数据真实**：正文所有统计数字必须读取自 `outputs/metrics.json` 或 `outputs/tables/*.csv`，严禁估算、硬编码或编造。
- **原始保护**：严禁修改 `data/raw/` 内任何原始文件；所有实验代码必须固定随机种子 `seed=42`。
- **文献核验**：仅引用 `paper/references.bib` 中经人工核验的文献，严禁虚构参考文献。
- **阶段门控**：每完成一个阶段先汇报产出并等待用户确认，严禁未经确认直接跳入下一阶段。
- **环境规范**：所有 Python 命令必须通过 `uv run --python .venv python` 执行，严禁污染系统环境。

## 阶段路由
- **课程要求优先**：开始前必读 `docs/course_requirements.md`（及 `docs/requirements/` 内原件）；若具体课程在字数、文献条数或版式上另有要求，以课程要求为准。
- **绘图规范**：所有绘图脚本强制导入 `src/plot_style.py`，禁止自行覆盖图框、配色或字体样式。
- **写作规范**：撰写或修改 `paper/draft.md` 前必读 `docs/style_writing.md`。
- **交付质检**：导出交付前必跑 `uv run --python .venv python src/check_format.py`（可按课程要求传 `--max-chars` / `--max-refs`），零错误方可通过。

## `docx` Skill 调用策略
- **禁止调用阶段**：数据清洗、实证分析、画图、撰写 `paper/draft.md` 期间严禁调用 `docx` skill。
- **强制调用节点**（仅限以下三个节点）：
  1. 初始化解析 `docs/cover_template.docx` 的 XML 结构与校徽媒体资源；
  2. 构建或更新 `.docx` 编译脚本并生成 `paper/final_paper.docx`（统一遵循 skill 的 OOXML / `docx-js` 路线，严禁混用 `python-docx`）；
  3. 每次生成或修改 `.docx` 后，运行 skill 的 XML 校验与 LibreOffice 转 PDF + `pdftoppm` 逐页转图，逐页目视验收封面下划线对齐、字体渲染、三线表与公式编号，确认无视觉缺陷后再交付。
