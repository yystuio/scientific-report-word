---
name: scientific-report-word
description: 创建、规范化、审查科研报告、研究报告、技术报告、课题报告和项目总结等 Word（.docx）文档，统一封面、摘要、目录、三级标题、正文、图件、表格、公式、参考文献、页眉页脚和页面设置。用户提到科研报告格式、技术报告排版、研究报告模板、三线表、图题表题、报告样式审查或批量规范 Word 报告时使用；学术论文按期刊模板排版时也可使用，但期刊要求优先。
---

# 科研报告 Word 标准化

## 核心原则

- 处理 `.docx` 时先调用 `kimi-word:kimi-word`，遵循其创建、编辑、验证和视觉检查流程；本技能补充科研报告专用样式与审查规则。
- 按“用户明确要求 → 单位/期刊/项目模板 → 本技能默认规范”的优先顺序执行。不得把通用默认值宣称为某单位或国家标准的强制要求。
- 保留原有事实、数据、结论、引文和文件部件；不得为填满模板而编造研究方法、结果或参考文献。
- 默认规范详见 [references/style-spec.md](references/style-spec.md)，机器可读配置见 [assets/report-style.json](assets/report-style.json)。

## 工作流程

1. **确定约束**：识别报告类型、语言、单位模板、篇幅、编号方式及提交要求。已有模板或文档时在其副本上编辑，不从头重建。
2. **建立结构**：按需要设置封面、摘要与关键词、目录、正文、结论、参考文献和附录。多级标题必须使用 Word 的 Heading 1—3 样式，不用手工加粗代替。
3. **套用格式**：读取样式规范和配置。新建报告可复制 `assets/科研报告标准模板.docx`，也可用生成脚本重建模板；已有文档仅修改目标样式和需要调整的局部内容。
4. **规范图表与公式**：图题置图下，表题置表上；默认连续编号。表格优先三线表，公式使用 Word 原生公式并右侧编号。图、表、公式均须在正文中被引用，先文后图表。
5. **核对引文**：默认采用顺序编码制；文内序号与文后条目对应。不得虚构作者、题名、DOI、标准号或数据来源。
6. **自动审查**：运行 `scripts/audit_report.py`，修复全部错误；逐项判断警告是否适用。
7. **最终验证**：通过 Kimi Word 验证门，使用 doc-k 渲染并阅读联系表；检查目录、分页、图表清晰度、跨页表头、孤行和裁切。正文不得设置“段中不分页”（`keepLines`/`keep_together`），只保留孤行控制，以免页底出现大段空白；图与图题、表题与表格首行保持同页。不得用结构校验替代视觉检查。
8. **交付**：提供完整 `.docx`。模板中的 `【……】`、示例图和示例表必须替换或删除；不得把示例内容作为真实研究结果交付。

## 模板生成

```bash
python scripts/create_template.py --output /absolute/path/科研报告标准模板.docx --config assets/report-style.json
```

脚本生成可编辑的 Word 模板和样式定义。生成后仍须运行 Kimi Word 验证门及 doc-k 视觉检查。

## 报告审查

```bash
python scripts/audit_report.py /absolute/path/report.docx --config assets/report-style.json --json /absolute/path/report-audit.json
```

最终提交前增加 `--final`，将占位符和示例内容作为错误处理：

```bash
python scripts/audit_report.py /absolute/path/report.docx --config assets/report-style.json --final --json /absolute/path/report-audit.json
```

- 退出码 `0`：无错误，可能仍有需要人工判断的警告。
- 退出码 `1`：存在错误，修复后重跑。
- 退出码 `2`：输入、配置或运行环境错误。

自动审查不能判断科学内容真伪、图像实际清晰度、引文真实性和所有分页问题，必须结合内容核查与视觉检查。

## 样式资源

- `assets/report-style.json`：页面、字体、字号、段落、图表和参考文献配置；定制时复制后修改，不覆盖用户原模板。
- `assets/科研报告标准模板.docx`：含封面、摘要、目录域、三级标题、正文、图题、三线表、公式段落和参考文献样式。
- `references/style-spec.md`：详细默认值、图表制作规则和最终检查清单；开始排版或审查前阅读。
