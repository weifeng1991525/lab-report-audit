# Lab Report Audit（实验报告审核）

**医学检测实验室第三方「原始记录审核」Agent 技能包** —— 对湿实验报告包（Word 报告 + Excel 原始/分析数据 + 结果图 + 原始仪器文件）执行系统化、可复现的自动化审核，按 **严重 / 中等 / 轻微** 三级输出可跟踪整改的问题台账（Excel）与审核摘要（Markdown）。

> 本仓库由医学检测专家（医学科研韦峰）维护，基于真实委托审核实践沉淀（v12.5+）。审核范围与判定规则见 [`SKILL.md`](./SKILL.md)。

---

## 项目介绍

### 解决什么问题

委托方交付的实验检测报告包在出具前需要「原始记录审核」：报告文字与数据是否矛盾、命名是否张冠李戴、ΔΔCt/灰度比值等衍生指标算得对不对、对照与重复设计是否成立、图表与正文是否一致……纯人工逐项核对既慢又依赖个人经验。本技能把资深实验室主任的审核规程固化为 **16 个审核维度 + 专项清单 + 可执行脚本**，由 Agent（AI）驱动完成大部分机械核对，人工只需复核语义类判断，显著缩短审核周期并保持判定一致性。

### 核心能力

| 能力 | 说明 |
|------|------|
| **16 维度通用审核（A–P）** | 命名一致性、数据-文字矛盾、术语正确性、参数合理性、统计学规范、重复性设计、衍生指标计算、分组对照、样本量、原始数据溯源、图表-正文一致、单位换算、引物/抗体信息、文件命名、结论过度推断、结果生物学逻辑合理性 |
| **流式细胞术专项 8 项核查** | FCS↔CSV↔WSP 数值对账、补偿/FMO 缺失、幽灵图件、分母口径、编码伪乱码等高频问题模式 |
| **增强数据侧审计 E1–E8** | docx 占位符残留、xlsx 垃圾值（NaN/#REF!）、qPCR 复孔数、n 一致性、FCS 事件数、Prism 文件（pzfx）完整性、图清单对账、图像预筛 |
| **结果图视觉抽查协议** | 按「图类 × 风险」采样，查遮挡/豆腐块/缺轴标题等不专业问题，区分系统性缺陷与个案 |
| **三级问题台账** | 严重/中等/轻微分级 + 证据依据 + 修改建议 + 整改状态列，Excel 直接用于实验室跟踪 |
| **防误报设计** | 生物学逻辑启发式候选发现须按「防误报三原则」人工复核后才入台账；反向结果保留「确认设计意图」出口 |

覆盖实验类型：WB、qPCR/SUnSET、多聚体图谱、流式细胞术、IHC/IF、ELISA、CCK-8、克隆形成、迁移侵袭、动物实验、双荧光素酶、免疫沉淀等。

### 目录结构

```
lab-report-audit/
├── SKILL.md                     # 技能主文档：适用范围、工作流、16 维度、判定规则、严格度档位
├── scripts/                     # 自动化脚本（Python）
│   ├── audit_unpack.py          # Step 1 解压与编码（GBK/UTF-8 自动检测，目录树识别）
│   ├── audit_parse.py           # Step 2 解析 docx/xlsx/xls/doc + 图像元数据 → JSON
│   ├── audit_crosscheck.py      # Step 4 交叉核对（命名/数据-文字/衍生指标/流式专项/生物学逻辑启发式）
│   ├── audit_enhanced.py        # Step 4.6 增强数据侧审计 E1–E8（退出码 0 = 无严重发现）
│   ├── preflight_p_label_scan.py# P 标签裁定全量覆盖预检（非常规原始层清单 + 列错位残留检测）
│   ├── flow_checklist_45.py     # 流式专项辅助核查
│   ├── audit_report.py          # Step 6 生成 Excel 问题台账 + Markdown 摘要
│   └── enhanced_audit.json      # 增强审计示例输出
├── references/                  # 判定规则与专家清单（Agent 审核时逐项引用）
│   ├── dimension_checklist.md           # A–P 维度详细判定规则
│   ├── biological_plausibility_checklist.md  # 维度 P：方向一致性/内参/对照/指标交叉印证 + 防误报三原则
│   ├── flow_cytometry_expert_checklist.md    # 流式专项 8 项核查 + 高频问题模式 + 编码复核
│   ├── visual_qa_protocol.md            # 结果图视觉抽查协议（采样策略/分级裁定/系统性判定）
│   ├── parameter_ranges.md              # 实验参数合理范围（浓度/时间/稀释度/离心力）
│   └── terminology_glossary.md          # 术语正误对照
└── examples/
    └── example_findings.xlsx    # 示例问题台账（基于匿名样例报告，已知 14 处问题）
```

---

## 使用方法

### 1. 环境准备

- Python 3.9+，安装依赖：

```bash
pip install python-docx openpyxl xlrd olefile Pillow
```

- 本技能为「指引 + 脚本」型：**Agent 负责调度与语义判断，脚本负责解析与自动核对**。
  在支持 Skill 的 Agent 平台（如 DeepSeek Harness）中，将本仓库整个目录放入技能目录（如 `skills/lab-report-audit/`），
  Agent 即会按 `SKILL.md` 工作流自动执行。

### 2. 输入

上传**实验报告压缩包**（.zip/.rar，须包含 Word 报告 + Excel 数据 + 结果图，建议附原始仪器文件 .eds/.fcs/.lif/.wsp 等）
或已解压目录；可选指定审核严格度（**严格**（默认，可发表/可存档标准）/ **标准**（只抓结论性错误））。

### 3. 标准工作流（Agent 自动执行）

1. **解压与编码**：`python scripts/audit_unpack.py <包>`（GBK/UTF-8 自动检测，输出目录树，识别噪声文件）
2. **解析**：`python scripts/audit_parse.py <根目录>`（docx/xlsx/xls/doc + 图像元数据 → 结构化 JSON）
3. **建立审核对象清单**：识别实验类型、分组、目标基因/蛋白、重复数，建立跨文件实体映射
4. **逐维度审核**：`python scripts/audit_crosscheck.py ...` 自动核对；流式报告追加执行
   `references/flow_cytometry_expert_checklist.md` 专项 8 项
5. **增强审计**：`python scripts/audit_enhanced.py <根目录> --json enhanced.json`（E1–E8，退出码 0 = 无严重发现）
6. **生成台账**：`python scripts/audit_report.py ...`
   - `audit_findings_<任务名>.xlsx`：编号/等级/维度/文件位置/问题描述/证据依据/修改建议/整改状态
   - `audit_summary_<任务名>.md`：报告概况、维度覆盖表、问题统计、总体判断

### 4. 输出

- 对话内：按 **严重/中等/轻微** 分级的完整问题清单（每条含位置/依据/建议）
- 文件：Excel 问题台账（可交给实验室逐项整改跟踪）+ Markdown 审核摘要
- 审核**只读不改**，不修改原报告

### 5. 单独跑脚本（不接 Agent 平台时）

各脚本均可独立运行，典型命令（路径替换为你的报告包）：

```bash
python scripts/audit_unpack.py  report_package.zip
python scripts/audit_parse.py   report_package/
python scripts/audit_crosscheck.py report_package/ parse.json
python scripts/audit_enhanced.py report_package/ --json enhanced.json
python scripts/preflight_p_label_scan.py report_package/   # P 标签裁定预检，退出码 0 = 无异常
python scripts/audit_report.py  parse.json findings.json
```

脚本判定结果需结合 `references/` 判定规则人工复核（尤其生物学逻辑候选发现，须按
`biological_plausibility_checklist.md` §〇 防误报三原则裁定后入台账）。

### 6. 测试用例

- `examples/example_findings.xlsx`：基于匿名样例报告（已知 14 处问题）的问题台账，覆盖
  HDAC9/HIF1A 张冠李戴、RBM8A/RBM38 命名不一致、qPCR「多比单」标注错误、WB「未检测到」矛盾等
- 建议自测三类：含已知错误的样例包（复现 14 处问题）/ 干净包（不误报）/ 流式 + WB 混合包（多类型覆盖）

---

## 作者与联系

- **作者**：医学科研韦峰
- **微信**：29152039
- **仓库**：`lab-report-audit`（GitHub）

## 许可

MIT License（见 [LICENSE](./LICENSE)）。示例台账基于脱敏后的匿名样例数据，不含任何真实客户委托信息。
