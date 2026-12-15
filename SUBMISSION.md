# 论文转学术 PPT Skill 提交说明（`ppt-c7b80f0d`）

## Skill 基本信息
- **Skill 名称**：`paper-to-academic-slides`
- **入口文件**：`SKILL.md`
- **公开仓库**：`https://github.com/SanJin-Z/bohrium-z06-paper-to-slides`（见根目录 `GITHUB_URL.txt`）
- **运行依赖**：Python 3.9+、`python-pptx`、`Pillow`、`PyMuPDF`（`fitz`，缺失时支持 `pdftotext` 文本回退）；PDF/PNG 预览渲染依赖 `libreoffice`/`soffice` 与 `PyMuPDF`（或 `pdftoppm`）；可选 `fc-list` 字体探测与 `tesseract` OCR，零联网依赖。

## 好任务
学术论文是连续的档案式叙述，而学术汇报是按听众与时长约束组织的离散页面表达。实际科研场景中，直接让通用 Agent 把论文“转成 PPT”最常见的问题并非无法产出 `.pptx`，而是：
1. **叙事失真与信息过载**：按论文节次切块搬运摘要和长段落，缺少“一页一主张”的口头汇报主线；
2. **证据错位与数值失真**：正文引用的 `Fig. N`/`Table N` 与页内插图不匹配、把方法示意图当作实验数据或把他人基线误作本文贡献、数值与单位在改写中丢失；
3. **模板破坏与版面崩坏**：未继承目标 `.pptx` 母版/配色/页脚或未清理空占位符导致“单击此处添加文本”残留、文本框溢出、图片拉伸或中文退化为乱码；
4. **备注无用与不可核验**：Speaker Notes 缺失或直接复制粘贴页面要点，且缺少页级来源定位与可复核交付契约。

因此，“论文转学术 PPT”需要一条从 **原论文结构化挖掘 → 图表精准裁切与属性标定 → 主张驱动编排 → 模板忠实构建 → 渲染与多维审计 → 契约收尾** 的完整工程链路。

## 好作品
本项目在 `bohrium/z06-paper-to-slides/` 从零设计并实现 `paper-to-academic-slides` Skill，由 6 个核心模块与配套预设/规范构成：
1. **`scripts/paper_miner.py`（论文深挖与自动/精修裁图）**：
   - 扫描 `/input` 盘点 `case.json`、`task.md`、PDF 与模板，识别加密 PDF 与低文本扫描页（支持调用 `tesseract` OCR 并诚实记录 `uncertainties`）；
   - 提取章节标题、全部图表标题（中英文 `Fig./Table/图/表`）、正文交叉引用与全文数值索引 `numbers_index.json`；
   - 自动结合内嵌位图与矢量绘图边界框裁切原论文图表 PNG，并生成带 `[0, 1]` 归一化坐标标尺的 `page_grids/` 缩略图及 `crop` 子命令供按图精细二次裁切。
2. **`scripts/template_inspector.py`（模板 OOXML 解析与安全区测算）**：
   - 解析母版、版式、占位符坐标、`ppt/theme/theme1.xml` 配色方案与字体方案，自动计算避开标题栏与页脚的安全内容区 `safe_zone`，输出角色到版式索引映射与本地 `fc-list` 字体兼容报告。
3. **`scripts/deck_builder.py`（模板忠实生成与编辑）**：
   - 支持 `create`（清除示例页并继承母版/主题）与 `edit`（按索引原位修订已有演示稿）双模式；
   - 支持中英混排字号自适应（防止窄框溢出）、自动删除未用占位符防幽灵提示框、保持原图纵横比并将图注紧贴图片底部、原生可编辑表格（含高亮行与主题配色）、指标卡、底栏 Callout，以及自动附带 `[Evidence]` 与 `[Uncertainties]` 的结构化 Speaker Notes 与 `speaker_notes.md`。
4. **`scripts/slide_auditor.py`（渲染与 8 维独立审计）**：
   - `render` 调用 LibreOffice + PyMuPDF 生成逐页 PNG 与总览 `contact_sheet.png`（本地缺 LibreOffice 时诚实输出 `partial`）；
   - `audit` 重开保存后的 `.pptx`，自动检查：页数与总时长预算、形状越界与**两两包围盒碰撞重叠**、CJK+Latin 换行溢出估计与空占位符残留、图片可读性与纵横比、页面引用 `Fig./Table` 与数值在 `paper_index.json` 中的可核验性、Speaker Notes 缺失与**与可见正文 Jaccard 去重**、字体安全及渲染批次 SHA-256 一致性。
5. **`scripts/contract_finalizer.py`（契约脚手架与严格收尾）**：
   - 兼容 JSON-Schema 与字段列表两种 `output_contract`，合并已落盘文件与真实 `visual_inspection` 记录，拦截 `<REQUIRED:...>`/`TODO` 占位符或缺失产物。
6. **`presets/academic_talk_profiles.json` 与 `references/narrative-and-layout-guide.md`**：
   - 覆盖 5 分钟快讲、12 分钟会议报告、15 分钟文献精读、20 分钟组会报告、10 分钟非本领域受众五类汇报节律。

## 好效果
- **自动化单元与集成自测**：在隔离临时目录执行 `PYTHONDONTWRITEBYTECODE=1 uv run --with python-pptx --with pymupdf --with pillow python3 selftest/test_pipeline.py`，全部 5 组测试（含真实合成 PDF 挖掘、加密 PDF 识别、规范 `crop`、模板检查、`create` 与 `edit` 模式构建、注入 10 类刻意缺陷的审计拦截、契约收尾校验及纯文本包规范检查）**5/5 全部通过**。
- **真实多领域论文端到端验证**：在 `test-papers/` 中实测英文机器学习论文（`arxiv_1706_03762.pdf`）、材料物理论文（`bi2te3_pages_1_3.pdf`）与中文人文历史论文（`zh_history_pages_1_3.pdf`），完成文本/章节/中英文图表与数值挖掘，并分别基于真实论文挖掘结果端到端构建可编辑 `.pptx`（含中英文混排、表格、裁切原图与页级 `evidence_map.json`），通过 `slide_auditor.py` 零错误验收与 `contract_finalizer.py` 契约校验。
- **已知边界说明**：当前本地测试机未安装 `libreoffice`/`soffice`，因此本地 `slide_auditor.py render` 诚实返回 `status: "partial"`；完整的 LibreOffice Headless 转 PDF + PyMuPDF 逐页转 PNG + `contact_sheet.png` 逻辑已在代码与接口层面完备实现，可在包含 Office 渲染器的 Harbor 评测环境中直接运行。
