# SUBMISSION — 学术 PPT 模板与格式适配（`ppt-710fbc72`）

## 1. 好任务（解决什么科研问题、为什么值得做）

在学术会议报告、学位论文答辩与课题组汇报中，科研人员普遍面临一个高频却极易出错的工程难题：**如何将论文内容、实验图表或已有演示初稿，严格适配到会议/院校提供的真实 PPTX 模板中，同时不破坏科学事实与整册排版质量。**

现有通用大模型或基础 Agent 在执行该任务时，反复出现以下典型失效：
1. **伪模板套用**：新建默认空白演示文稿、仅模仿主题色或粘贴模板截图作为背景，完全丢失 `slide -> slideLayout -> slideMaster -> theme` 的真实 OOXML 继承链，导致后续人工编辑与切换母版全部失效。
2. **局部修补、整册失控**：只美化封面与前 2–3 页，后续内容页出现标题位置漂移、页码缺失或手绘重复、字号被压缩到 8–10 pt 硬塞文本、形状互相遮挡或超出安全版心。
3. **图表失真与证据断裂**：为了填满占位符而独立拉伸图表宽高（扭曲坐标轴与趋势斜率）、裁切掉图例/标尺/误差棒，或丢失原论文图号、章节定位与讲稿备注。
4. **导出黑盒**：未检查运行环境中的中英文/数学字体缺失与回退，也未核对最终 PPTX 与导出 PDF/PNG 的逐页一致性。

解决这一问题不仅能显著减少科研人员反复调格式的时间成本，更重要的是**确保学术演示稿在“可编辑性、模板合规性、视觉可读性、科学证据可溯源性”四个层面同时可核验**。

---

## 2. 好作品（Skill 设计、关键流程、创新点与适用条件）

本作品交付一个完整、自包含、纯 UTF-8 文本的 Skill（`academic-ppt-template-adapter`），包含 4 个可独立运行与复用的 Python CLI 工具、3 份工程规范参考文档、1 份合成最小示例和 1 套自动化单元测试。所有运行命令在 `SKILL.md` 与示例中均采用 `/skills/weekly-skill/scripts/...` 绝对路径，适配 Harbor「Skill 装在 `/skills/weekly-skill`、工作目录 `/app/work`」的运行约定。

### 核心流程（五步闭环）

1. **输入冻结与深度模板指纹（`scripts/inspect_template.py`，纯标准库零外部依赖）**
   - `init-result`：从 `/input/case.json` 的 `output_contract` 无损初始化 `/app/output/result.json`，严格保留 `case_id` 与字段原始类型。
   - `template`：直接解析模板 PPTX 的 OPC/OOXML 压缩包，沿 `slide -> slideLayout -> slideMaster -> txStyles (titleStyle/bodyStyle/otherStyle) -> theme (fontScheme/clrScheme/clrMap)` 链条**真正解析继承占位符几何、继承字号、主题颜色与安全版心 `safe_content_bounds`**；同时探测环境工具（LibreOffice、Poppler、Python 库）与系统已安装字体（`fc-list`/Windows Fonts），在生成前即预警缺失的模板主题字体（含 CJK 东亚字体）。
   - `deck`：对起始稿或最终稿执行全量结构体检（唯一形状 ID、占位符匹配、图片原始分辨率与有效 DPI、`srcRect` 裁切、宽高比畸变、原生表格/图表、备注反向关系、WCAG 2.1 对比度采样）。
   - `inventory`：扫描 `/input` 全部文件，自动推断角色（case 定义、任务说明、模板、起始稿、论文 PDF、图、表格数据等），记录相对路径、SHA-256、大小与解析提示，输出 `/app/output/source_inventory.json`，支撑他人按同批材料独立复跑。

2. **单源契约规划（`deck_plan.json`）**
   - 一页一行映射精确的布局部件路径（如 `ppt/slideLayouts/slideLayout2.xml`，杜绝同名版式歧义），显式锁定固定页数、固定总时长、主张句（claim）、证据定位（`source_locators`）、不确定性声明与非重复式演讲备注。

3. **真实模板适配与防压缩排版引擎（`scripts/adapt_deck.py`）**
   - 严格通过真实模板的 `slideLayout` 对象创建每一页，语义绑定标题、副标题、正文、图片、页脚与动态 `a:fld type="slidenum"` 页码字段。
   - 同时支持**从零构建**与**起始稿迁移（`--starting-deck`）**：迁移时保留原生可编辑形状、表格、图表、嵌入部件、超链接与原始备注，重新分配唯一 `p:cNvPr/@id` 并重映射连接器 `stCxn`/`endCxn` 与内部幻灯片超链接。
   - **CJK + Latin 宽字符感知防压缩引擎（优先保留模板字号继承）**：按中英文字符宽度、**继承项目符号缩进槽位（约 27 pt）** 与**中文字体行距（约 1.30 em，而非乐观的 1.20 em）**计算折行与块高，并保留 4 % 安全余量；当模板自身继承字号已满足下限且无溢出时，不写入显式 `rPr/@sz` 覆盖，完整保留模板的字体族、颜色与字号继承；仅在溢出或低于下限时受控调节并记录 `font_size_mode` 与 `fit_diagnostics`。这一修正直接消除了「最后一条要点压到页脚」的漏判——旧模型按 1.20 em 估算时报告“放得下”，真实 Office 渲染却越过版心底线。
   - **整册排版统一（而非逐页各自为政）**：全部页面构建完成后，对实质页标题字号与正文字号做**跨页收敛**——分散度 ≤ 6 pt 视为拟合噪声，全册统一到最小可行字号并记录 `explicit_deck_unified` / `title_size_unified_from_pt` / `body_size_unified_from_pt`；分散度 > 6 pt 视为真实密度差异，保持逐页并给出告警，避免把一页密集内容拖累整册。修复前同一册曾同时出现 29/34/38/44 pt 标题。
   - **等比 Contain-Fit 图表容器适配**：统一缩放居中，零纵横比畸变，自动在图下方无重叠排布图注与论文来源定位；表格与图注作为整体在容器内**垂直居中**，避免窄表格被顶在空旷区域上缘。
   - 自动产出 `presentation.pptx`、`evidence_map.json`、`speaker_notes.md`、`adaptation_report.json` 并追加版本日志 `versions/change_log.jsonl`。

4. **真实导出、拼图总览与像素级视觉诊断（`scripts/render_preview.py`）**
   - 对**最终版 PPTX** 调用 LibreOffice 无头导出真实 PDF，并转为逐页 `previews/slide-001.png ... slide-NNN.png` 与整册缩略图拼图 `previews/contact_sheet.png`（若环境无 LibreOffice，仅在显式声明有限保真度的前提下回退至 Python 直接渲染，绝不冒充 Office 保真）。
   - 对每页 PNG 执行客观像素诊断：检测**外边距溢出（edge bleed）**、**空白页**与**高密度低留白**；在未提供人工/Agent 逐页复核 `page_review.json` 前保持视觉检查项为 `unknown`，绝不伪造通过。
   - `--write-review-template` 一键生成与 schema 完全一致的 `page_review.json` 骨架，Agent 只需按实际看到的 PNG 逐页判定 `pass/fail/unknown`，消除手写 8 项检查键的出错风险。

5. **整册六维一致性终审（`scripts/audit_delivery.py`，纯标准库）**
   - 覆盖全部页面（而非仅前几页）核查 6 大维度：模板与 OOXML 继承链、版心/外边距/两两形状重叠矩阵与跨页标题漂移、解析字号下限与 WCAG 2.1 对比度、图表畸变/有效 DPI 与起始稿媒体留存、页数/时长/证据映射/备注防复读检测、以及最终 PPTX/PDF SHA-256 与 `result.json` 契约一致性。
   - 字号下限采用**分级硬门限**：正文/表格 `--min-font-pt`（默认 12）、图注 `--min-caption-pt`（默认 11）、页脚/页码 `--min-footer-pt`（默认 9），与设计规范中的字号阶梯一致，避免把合法的 11 pt 图注误判为违规。

### 适用条件与已知局限
- 依赖环境：核心检查与终审脚本仅需 Python 3.10+ 标准库；模板适配需 `python-pptx` 与 `Pillow`；高保真 PDF/PNG 导出需 LibreOffice（`soffice`）及 `pdftoppm` 或 `PyMuPDF`。
- 边界声明：OOXML 静态解析与像素诊断可捕获结构、重叠、字号、对比度与边距问题，但不能替代对科学结论准确性、复杂 SmartArt/OLE/动画及缺失字体渲染效果的人工/视觉核查。

---

## 3. 好效果（已有验证证据与诚实边界）

### 本地端到端自动化验证（合成夹具，非正式赛题案例）

本提交附带完整 `unittest` 自动化测试套件（`tests/test_suite.py`，**15 个用例全部通过**），在临时目录中动态构造包含真实母版/多版式/主题色/主题字体的合成模板、含原生表格/图片/超链接/备注的起始稿，以及损坏包与畸变图等异常输入，验证了以下能力：
- `init-result` 对多种 `output_contract` 结构与原始类型保留的正确性；
- OOXML 继承链（`slide -> layout -> master -> txStyles -> theme`）几何与字号解析、环境字体探测；
- 从零适配与起始稿迁移（含跨页比例缩放、唯一形状 ID 重分配、动态 `slidenum` 字段、备注合并、图片零畸变 contain-fit）；
- 形状两两重叠检测、字号越界拦截、图片拉伸畸变拦截、过时渲染哈希拦截与损坏 ZIP 安全报错；
- 整册标题/正文字号收敛（`test_14`）与 CJK 正文块高不再越界（`test_15`）两条新回归；
- 完整闭环（`inspect_template.py -> adapt_deck.py -> render_preview.py -> audit_delivery.py`）生成真实 PPTX/PDF/PNG/拼图并通过全部六维终审。

### 一次真实的「发现缺陷—修复—复验」闭环（本机 Office 渲染，非官方案例）

在提交前，用一份 8 页中文合成夹具（16:9 模板 + 两张图 + 一张原生表格 + 起始稿）跑通全链路，并调用本机 PowerPoint 导出真实 PDF/PNG 逐页目视复核，暴露出三个旧版本未检出的真实缺陷：

| 缺陷 | 现象 | 根因 | 修复与复验 |
| --- | --- | --- | --- |
| 正文越过版心底线 | 第 4 页最后一条要点压到页脚文字上 | 折行估算未扣项目符号缩进槽、且按 1.20 em 低估中文行距 | 扣除 27 pt 缩进槽 + 1.30 em 中文行距 + 4 % 余量；修复后该页正文止于页脚上方约 0.2 in |
| 标题字号跨页漂移 | 同册标题出现 29/34/38/44 pt 四种字号 | 每页独立拟合，未做跨页收敛 | 实质页标题统一到 29 pt，报告记录 `explicit_deck_unified` |
| 窄表格贴顶、留白失衡 | 第 6 页表格被顶在空旷区域上缘 | 表格块按容器顶部对齐 | 表格+图注作为一个整体垂直居中 |

上述三项修复后，同一夹具的 `render_report.json` 状态为 `pass`（8/8 页逐页复核通过），`audit_delivery.py` 在 `--require-reviewed --require-office-render` 下给出 **0 error / 0 warning**。该闭环是**本机合成夹具上的工程验证**，用于证明工具链能捕获并修复此类缺陷；它**不是平台 3 个固定正式案例的运行结果**，也不冒充基础 Agent 对照成绩。

> **诚实声明**：上述自动化测试与演练均基于本机合成接口与反例回归夹具（其中单测里的 `page_review.json` 仅作为 schema 校验夹具，不替代人工视觉评审），仅证明 Skill 工具链在合成场景下的接口行为与回归防线。正式的 3 案例 × 3 次重复对照评测由平台 Harbor 环境独立执行并记录真实轨迹与得分；未获得正式测评结果前，本文不给出任何预测分数。
