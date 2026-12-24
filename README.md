# 《统计研究》体例课程论文通用工程模板

本工程用于规范化开展基于实证数据的课程论文研究与自动排版交付，默认遵循中央财经大学课程论文封面规范及《统计研究》论文体例（见 [docs/style_writing.md](docs/style_writing.md) 与 [AGENTS.md](AGENTS.md)）。

## 目录结构

```text
├── AGENTS.md                  # 协作与实证工作流红线
├── package.json               # Node 依赖（docx / js-yaml）
├── requirements.txt           # Python 基础依赖
├── data/
│   ├── raw/                   # 原始数据（只读，严禁直接修改）
│   └── processed/             # 清洗与衍生数据集
├── docs/
│   ├── requirements/          # 存放各门课程老师下发的原始要求（.doc/.pdf/截图等）
│   ├── course_requirements.md # 当前课程考核要求与参数映射表（按课程替换）
│   ├── cover_info.yaml        # 封面信息配置（留空则生成空白下划线封面）
│   ├── cover_template.docx    # 原始封面参考模板
│   ├── cufe_logo.png          # 校徽素材
│   ├── reference_style.docx   # 《统计研究》参考版式
│   ├── example.docx           # 示例输出文档（含封面，可直接打开预览）
│   └── style_writing.md       # 默认写作与排版细则（《统计研究》适配版）
├── outputs/
│   ├── figures/               # 符合《统计研究》规范的 300 DPI 插图
│   ├── tables/                # 实证结果三线表 CSV 数据
│   └── metrics.json           # 核心统计指标汇总（正文数据唯一来源）
├── paper/
│   ├── sections/              # 分章 Markdown 草稿
│   ├── references.bib         # 人工核验文献库（<= 30 条，中前英后）
│   ├── outline.md             # 论文写作大纲
│   ├── draft.md               # 合稿后的完整 Markdown 文稿
│   └── final_paper.docx       # 编译生成的最终 Word 文档
└── src/
    ├── clean_data.py          # 数据清洗示例脚本（按新数据集修改）
    ├── plot_style.py          # 《统计研究》13 条绘图样式封装
    ├── check_format.py        # 格式、数值位数、引文一致性自动化质检
    └── build_docx.mjs         # Markdown → 摘要/目录/正文/参考文献《统计研究》版式 Word 编译脚本
```

## 快速开始

### 1. 初始化环境

```powershell
# Python 虚拟环境（基于 uv）
uv venv .venv --python 3.12
uv pip install --python .venv -r requirements.txt

# Node 编译依赖（用于生成 .docx）
npm install
```

### 2. 标准写作工作流

1. **登记课程要求与封面**：将老师下发的原文件放入 `docs/requirements/`，填写 `docs/course_requirements.md`，并按需编辑 `docs/cover_info.yaml`（若需后期手动填写，保持各字段为 `""` 即可生成空白下划线封面）。
2. **数据与实证**：将原始数据放入 `data/raw/`，编写清洗与建模脚本，将关键指标输出至 `outputs/metrics.json` 与 `outputs/tables/*.csv`。
3. **规范作图**：所有绘图脚本统一导入 `src/plot_style.py`，输出至 `outputs/figures/`。
4. **撰写文稿**：依据 `docs/course_requirements.md` 与 `docs/style_writing.md` 分章撰写 `paper/sections/*.md` 与 `paper/references.bib`，合稿为 `paper/draft.md`。
5. **自动质检与导出**：
   ```powershell
   # 格式与引文质检（可按课程要求调整 --max-chars 与 --max-refs，设为 0 则不限制）
   uv run --python .venv python src/check_format.py --max-chars 0

   # 编译 Word 文档（自动在正文前生成封面页；公式以 Word 原生公式输出）
   node src/build_docx.mjs --input paper/draft.md --output paper/final_paper.docx

   # 生成示例文档（内置冒烟测试样例，含封面，输出至 docs/example.docx）
   node src/build_docx.mjs --smoke-test --output docs/example.docx
   ```

## 复用开启新论文时的重置清单

每次基于本模板开始新课程论文时，仅需保留通用基础设施并重置以下位置：
1. 替换 `docs/requirements/` 中的原文件并更新 `docs/course_requirements.md`、`docs/cover_info.yaml`；
2. 清空 `data/processed/`、`outputs/tables/`、`outputs/figures/`、`outputs/metrics.json`；
3. 替换 `data/raw/` 原始数据并重写 `src/` 下的清洗、建模与作图脚本；
4. 重置 `paper/references.bib`，删除旧 `paper/sections/*.md`、`paper/outline.md`、`paper/draft.md`。

## 许可证

本项目采用 [MIT License](LICENSE) 开源。
