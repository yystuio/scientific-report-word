# scientific-report-word

科研报告 Word 标准化技能（Agent Skill，兼容 Kimi Code / Claude Code 类技能目录规范），用于创建、规范化和自动审查科研报告、研究报告、技术报告、课题报告与项目总结等 `.docx` 文档。

## 功能特性

- **统一版式**：A4 页面、页眉页脚与页码、封面、中英文摘要与关键词、自动目录域。
- **规范层级**：使用 Word 原生 `Heading 1`—`Heading 3` 样式（黑体加粗、层级缩进与段前段后间距），编号体系统一。
- **正文排版**：中文宋体、英文与数字 Times New Roman，12 pt，1.5 倍行距，两端对齐，首行缩进 2 字符；保留孤行控制、不对正文启用“段中不分页”，避免页底大段留白。
- **图表与公式**：图题置图下、表题置表上，标准三线表（顶线/表头线/底线、重复表头、禁止跨行断行），Word 原生公式与右侧编号。
- **参考文献**：默认顺序编码制与悬挂缩进样式，强调真实可核验、不虚构文献。
- **自动审查脚本**：`scripts/audit_report.py` 基于 `python-docx` 检查样式、页面设置、标题层级、图题表题位置、三线表、公式编号、目录、参考文献及模板占位符残留，支持 `--final` 终稿模式。

## 目录结构

```text
scientific-report-word/
├── SKILL.md                            # 技能说明与工作流程（Agent 入口）
├── README.md                           # 仓库说明
├── LICENSE                             # MIT License
├── assets/
│   ├── report-style.json               # 机器可读样式配置
│   └── 科研报告标准模板.docx           # 可编辑 Word 标准模板
├── references/
│   └── style-spec.md                   # 详细样式规范与最终检查清单
└── scripts/
    ├── create_template.py              # 由配置生成 Word 模板
    └── audit_report.py                 # 样式与结构自动审查脚本
```

## 安装使用

将整个目录复制到 Agent 的技能目录中，例如 Kimi Code：

```bash
# 用户级技能目录（Windows 示例）
cp -r scientific-report-word "$APPDATA/kimi-desktop/daimon-share/daimon/skills/scientific-report-word"

# 或项目级技能目录
cp -r scientific-report-word <你的项目>/.kimi/skills/scientific-report-word
```

在对话中提出“按科研报告标准排版”“审查这份技术报告的格式”等需求时，技能会被触发。

## 脚本直接调用

依赖：Python 3.10+、`python-docx`。

生成标准模板：

```bash
python scripts/create_template.py \
  --output ./科研报告标准模板.docx \
  --config assets/report-style.json
```

审查已有报告：

```bash
python scripts/audit_report.py ./report.docx \
  --config assets/report-style.json \
  --json ./report-audit.json
```

终稿审查（将模板占位符与示例内容视为错误）：

```bash
python scripts/audit_report.py ./report.docx \
  --config assets/report-style.json \
  --final \
  --json ./report-audit.json
```

退出码：`0` 无错误（可能有警告）；`1` 存在错误；`2` 输入或运行环境错误。

## 适用边界

- 本规范是无单位/期刊模板时的通用默认值，不代表特定机构的强制标准。用户明确要求或单位、期刊模板优先。
- 自动审查不能判断科学内容真伪、图像实际清晰度或文献真实性，最终仍需人工核查与逐页视觉检查。

## License

MIT
