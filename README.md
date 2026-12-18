# project-requirement-checklist

一个用于 **DSH（DeepSeek Harness）** 的项目需求清单梳理 skill。它把「读交底/调研/评审材料 → 定范围与职责 → 提取可追溯需求 → 查漏评审 → 按模板生成工作簿 → 回读校验」固化成可复用流程，目标不是把 Excel 填满，而是得到一份**来源可核验、范围说得清、验收可执行、后续能安全修订**的需求基线。

> **公开脱敏版说明**：本仓库内容由真实项目实践复盘后用通用方法重写。已移除具体客户/项目名称、日期、会话标识、设备/产品型号、内部模板编号、具体条数以及组织特定枚举。字段示例与校验器是通用起点，请以你所在团队的实际模板和规范为准。内部完整版不在此仓库。

## 适用场景

在 DSH 中自然语言提到以下任务时，skill 应主动触发：

- 从交底报告、调研报告、技术讨论项、评审报告或已有分析表梳理**项目需求清单**；
- 按真实模板生成或评审**功能需求条目表 / 需求条目表**；
- 对已有需求草案做**最终 review、查漏、合理性评审**；
- 把功能需求与**网络安全/合规需求**分表整理；
- 修订他人手改过的需求工作簿，处理删并拆、重编号、关联引用和版本追溯。

不适用于测试用例清单、采购比价清单、纯项目日程或总体设计文档。

## 核心方法

1. **来源可证**：正式需求要能定位到用户认可来源的章节/条款/原文；旧项目、行业常识、模板示例只作线索，不能充当当前项目证据。
2. **职责与范围先行**：明确本产品负责实现、配合实现和明确不做的边界；维护范围外归属、待确认和裁决记录。
3. **两种节奏**：边界不清或用户要求讨论时，先出范围裁决/候选清单；来源范围清楚或用户要求先做时，直接成稿但显式保留待确认口径，不静默猜业务。
4. **一条一事、忠实原文**：每条聚焦可独立验收的主题；保留范围、数字、型号、模式、标准、强度；备注保留原文摘录，不编造阈值、不擅自加严验收。
5. **双向覆盖评审**：从需求回原文正查；从来源条款逐项反查覆盖去向——已覆盖、部分覆盖、明确缺失、需裁决、范围外、非功能/商务等。汇报必须有分母。
6. **机械校验 + 渲染验收 + 人的判断**：工具查编号、字段、引用、重复、结构、元数据；实际渲染查裁切换行；语义覆盖、职责和验收是否过严仍由人工/独立评审判断。
7. **用户编辑优先**：以最新磁盘文件为基线，不拿旧脚本覆盖人工修改；增删改后同步重编号、关联、统计并回读。

## 目录结构

```text
.
├── SKILL.md                           # 主流程、五条内核、完成门槛
├── README.md
├── LICENSE
├── references/
│   ├── template-contract.md           # 通用 11 字段契约、版式与生成注意事项
│   ├── evidence-and-review.md         # 来源、范围、覆盖评审、变更闭环
│   └── case-notes.md                  # 脱敏方法案例与补强门禁说明
├── assets/
│   ├── scope-decision-log.md          # 范围/裁决/待确认/版本底稿模板
│   └── source-coverage-audit.csv      # 条款级覆盖台账模板
└── scripts/
    └── validate_requirement_workbook.py  # 只读校验器（openpyxl）
```

## 安装

确保仓库里的 `SKILL.md` 位于 DSH 本地 skill 目录下名为 `project-requirement-checklist` 的文件夹中：

```bash
# Linux / macOS
git clone https://github.com/guohengkai687/dsh-skill-project-requirement-checklist.git
mkdir -p "$HOME/.dsh/skills"
cp -R dsh-skill-project-requirement-checklist "$HOME/.dsh/skills/project-requirement-checklist"
```

```powershell
# Windows PowerShell
git clone https://github.com/guohengkai687/dsh-skill-project-requirement-checklist.git
New-Item -ItemType Directory -Force "$HOME\.dsh\skills" | Out-Null
Copy-Item -Recurse -Force ".\dsh-skill-project-requirement-checklist" "$HOME\.dsh\skills\project-requirement-checklist"
```

若你的 `DSH_HOME` 不在默认位置，请放到 `$DSH_HOME/skills/project-requirement-checklist/`。目录名建议与 frontmatter 的 `name` 一致。安装后在对话中可直接说「使用 project-requirement-checklist」或描述需求梳理任务。

## 使用示例

```text
按项目的功能需求模板，从这份交底报告梳理软件功能需求清单，生成 Excel。
```

```text
这是我根据交底做的一版需求草案。做最后的 review，检查有没有漏项和现有条目的问题，先出评审报告，与我沟通后再改表。
```

```text
已有需求分析表，对照原始报告检查遗漏并优化表格设计，原件保持不动。
```

实际使用时，skill 强调先读**真实来源、真实模板与当前磁盘工作簿**；本仓库没有绑定任何组织特定模板或需求内容。

## 校验器

`scripts/validate_requirement_workbook.py` 是只读的辅助门禁，需要 Python 3.10+ 与 `openpyxl`（建议用已装该库的项目/运行时 Python）。它不修改工作簿。

```bash
python scripts/validate_requirement_workbook.py \
  成品.xlsx \
  --template 原始模板.xlsx \
  --output _work/validation.json
```

常用选项：

- `--template PATH`：比较每个需求表的表头与模板，并检查模板结构约定；
- `--strict`：有 warning 也以非零退出；默认只有 error 非零；
- `--json` / `--output PATH`：机器可读报告 / 另存 JSON；
- `--no-format-check`：跳过标题合并/冻结/筛选/表格格式提示。

检查内容：11 个默认字段的表头与必填、优先级枚举、编号格式/唯一/连续性、关联引用悬空/自引、名称/描述重复或近似、提案来源不稳定行号、待确认措辞、冻结窗格/筛选/合并、文档属性条数滞后、分系统/优先级/状态分布。退出码：`0` 无 error；`1` 有 error 或 strict 下有 warning；`2` 参数/读取/运行失败。

**边界**：字段/编号/分系统等是通用默认值。若你的模板不同，请以实际模板为准并适配脚本字段映射；脚本通过也不代表语义完整、职责判断正确或验收合理。

## 设计边界与声明

- 公开版方法是基于多个匿名化真实工作场景总结的启发式流程，不是认证咨询或法律/合规意见；涉及合规边界时保留原文并请有资质责任人确认。
- 文件不改写原始来源；在未获授权时只写工作底稿/新文件。进行 Git/发布等操作时遵守自己的权限与数据安全要求。
- 本仓库不包含任何访问令牌、私有凭据或真实项目文档。

## License

[MIT](LICENSE)
