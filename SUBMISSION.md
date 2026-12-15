# 学术 PPT 模板与格式适配 Skill 提交说明（`ppt-710fbc72`）

- **Skill 名称**：`academic-ppt-template-adapter`
- **入口文件**：`SKILL.md`
- **统一脚本入口**：`scripts/ppt_adapter.py`
- **公开 GitHub 仓库**：`https://github.com/SanJin-Z/bohrium-z09-ppt-template-adapter`（见根目录 `GITHUB_URL.txt`）

---

## 一、好任务：解决什么真实问题，为什么值得做

科研人员在将论文、实验结果或既有汇报稿迁入学校、课题组、期刊会议指定 PPT 模板时，常见五类结构性痛点：

1. **假套模板**：把全文粘贴到默认空白母版或仅修改前 2 页，母版、版式与占位符继承关系丢失，甚至将页面栅格化为图片导致无法继续编辑；
2. **版心与装饰碰撞**：多母版模板（Cover / Section / Content / Dark Closing）和页眉 Logo、底部装饰条边界不明，导致标题或图注遮挡模板固定要素；
3. **字体与导出失真**：中文与英文混排只设置 `a:latin` 而忽略 `a:ea`，导致 LibreOffice/PDF 导出后中文字体回退错行或方框乱码；
4. **图表变形与密度失控**：4:3 迁 16:9 或塞入多图时强行拉伸图像比例、把字号压到不可读（`< 10pt`）、或者直接泄露原始 Markdown 符号（`**`、`###`）；
5. **证据断裂与返工成本高**：逐页手工对齐页码/页脚/字号繁琐，且缺少逐页对应原论文图表的 `evidence-map.json` 与独立复核机制。

因此，学术 PPT 模板与格式适配需要把**多母版 OOXML 解析、安全区与排版阶梯求解、中英双字体保真、图表比例锁、批量一致性修复、以及渲染与契约闭环校验**工程化为确定性工具链。

---

## 二、好作品：核心架构、使用方式与适用条件

### 1. 模块化纯文本工具链（零私有外部依赖）

| 模块 | 核心职责 |
|---|---|
| `scripts/ooxml_utils.py` | 跨全部 `slide_masters` 枚举版式；解析主题色 `clrScheme`、字体 `fontScheme` 与主题 XML SHA-256 指纹；计算背景色与 WCAG 2.1 对比度；识别固定装饰/Logo 边界并计算 `safe_zone`；操纵 `<a:rPr>` 双字体（`a:latin` + `a:ea` + `a:cs`）与行内 `**bold**`/`*italic*` 原生 Run 解析；`fc-list` 系统字体探测与路径安全守卫。 |
| `scripts/source_inspector.py` | 深度盘点模板多母版/版式/占位符与推荐角色映射（`recommended_role_map`）；抽取已有 PPTX 文本、层级、原生表格、图片与备注；使用 PyMuPDF（`pypdf` 兜底）抽提论文逐页文本、页面预览图及矢量/栅格图裁切（`crop-pdf-figure`）。 |
| `scripts/layout_engine.py` | 支持 `{"master": m, "layout": l}` / `"m:l"` / 名称 / 角色跨母版解析；基于 CJK/Latin 字符宽度模型运行确定性排版阶梯（优先收紧行距与段距，再逐级降字号至硬性可读下限 `13pt/12pt`）；1–4 图自适应网格、SVG 栅格化与非 RGB 归一化、严格等比 `contain` 与显式授权 `cover` 裁切。 |
| `scripts/deck_adapter.py` | 统一支持 `create`（论文+模板新建）、`migrate`（既有稿件跨比例/跨母版迁移 + `scaffold-plan`）、`edit`（原位精修 + `batch_rules` 批量修复越界图形、拉伸图片、统一页脚页码与双字体）；生成可编辑 `deck.pptx`、主题色斑马纹原生表格、结构化演讲备注及 `evidence-map.json`、`template-mapping.json`、`change-log.json`、`reproduce_deck.py`。 |
| `scripts/render_and_audit.py` | 沙盒隔离 Profile 调用 LibreOffice 导出 `deck.pdf` 并渲染 `slide-XX.png` 与 `review_contact_sheet.png`；独立重开模板、成品与 PDF 执行 6 门禁校验（母版继承与主题指纹、几何防重叠与可读字号/对比度/Markdown 泄露、跨页批量一致性、证据与备注、PDF 页数与字体嵌入对齐、六要素覆盖度）。 |
| `scripts/contract_manager.py` | Harbor `/input/case.json` 契约全流程管理：`init`（早期生成清单与诚实 `partial` 占位）、`finalize`（按报告诚实定态与填充契约字段）、`audit_contract`（防占位符残留与声明文件非空核验）、`fail`（阻断时诚实报告）。 |
| `scripts/ppt_adapter.py` | 统一 CLI 入口，串联 `init → inventory → inspect-template / scaffold-plan / crop-pdf-figure → build → render → audit → finalize`。 |

### 2. 适用条件与运行依赖

- **输入**：`/input/case.json`、`/input/task.md`、目标 `.pptx` 模板，以及论文 PDF / 图片 / 表格或待迁移起始 `.pptx`。
- **Python 依赖**：`python-pptx`、`Pillow`、`PyMuPDF`、`lxml`（`pypdf` 为文本兜底）。
- **系统工具（可选增强）**：`libreoffice` / `soffice`（用于真实 PPTX→PDF 导出渲染；缺失时脚本诚实标记 `render-report.json` 为 `partial` 并完整保留可编辑 `deck.pptx`）、`fc-list`（本机字体检测）。

---

## 三、好效果：可验证增强与本地测试结果

相比仅依赖基础 Agent 直接手写 `python-pptx` 脚本的常见方案，本 Skill 在结构与工程上形成明确增益：

1. **突破单母版盲区**：修复 `python-pptx` 默认 `prs.slide_layouts` 仅见 Master 0 的问题，完整保留并寻址多母版（如浅色正文母版 + 深色致谢母版）的主题色、Logo 与占位符继承。
2. **杜绝静默破坏版面**：内置装饰区防碰撞、`safe_zone` 钳制、文字可读字号下限保护、图片 `2.5%` 纵横比守卫与原位拉伸修复，以及 `**` / `TODO` 泄露拦截。
3. **本地自动化回归与真实 PDF 端到端验证**：
   - 在隔离 `uv` 环境中运行 `tests/test_suite.py`（覆盖多母版寻址、主题指纹校验、CJK `a:ea` XML 验证、`create`/`migrate`（4:3→16:9）/`edit` 三模式、主题原生表格、多图网格、拉伸修复、Logo 碰撞与重叠检测、Markdown 清洗拦截、跨页一致性校验、真实 PDF 裁图与页数/字体对齐审计、Harbor 契约校验及纯文本包规范检查），全部测试在本地真实运行并通过；
   - 使用本地公开论文 PDF（含中英文双语材料）执行完整端到端流程验证，确认 PDF 分页文本抽取、区域高精度裁图、双母版双语 PPTX 构建、6 门禁审计及 `result.json` 装配均可完整跑通。
   - 平台官方 3 个固定评测案例与白板对照仅在平台评测阶段运行，本地不臆测或伪造任何官方评分结果。
