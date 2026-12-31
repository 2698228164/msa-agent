# msa-analysis — MSA 测量系统分析技能包

给 AI Agent 用的可复用技能：装好后把测量数据文件丢给 Agent，说「帮我做 GR&R」，
Agent 会自己判断交叉/嵌套、检查数据、调用计算脚本、解读结果并给改进建议。

覆盖分析（AIAG《测量系统分析》参考手册第四版口径，与 Minitab 对标一致）：

- GR&R 交叉型（ANOVA 法 + 均值-极差法）
- GR&R 嵌套型（破坏性测量）
- 偏倚、线性、稳定性（Xbar-R）、属性一致性（有效性/漏判/误判/Kappa）

未包含：Type 1、扩展 GR&R、信号探测法等（见 `references/methods.md` 未实现清单）。

## 结构

```
msa-analysis/
├── SKILL.md                        # 技能说明书（Agent 读这个）
├── scripts/msa.py                  # 计算引擎 CLI（纯标准库，读 xlsx 需 openpyxl）
├── references/methods.md           # 公式口径、判定阈值、与 Minitab 差异
├── references/report-format.md     # 报告模板
├── assets/MSA数据模板.xlsx          # 数据模板（带示例数据）
└── tests/test_msa.py               # 自测（Minitab 基准断言）
```

## 安装

把整个 `msa-analysis/` 目录复制到对应平台的技能目录：

| 平台 | 技能目录 | 说明 |
|---|---|---|
| Claude Code | `~/.claude/skills/`（个人）或项目内 `.claude/skills/` | 复制后重启会话，`/msa-analysis` 或自然语言触发 |
| Codex | `~/.codex/skills/` | 按 Agent Skills 规范加载 SKILL.md；若版本不支持技能目录，可在 `AGENTS.md` 里引用本目录的 SKILL.md 路径 |
| Antigravity / Gemini | `~/.gemini/skills/` | 以官方文档为准，不同版本目录可能不同 |

> 各平台技能目录与触发方式以其官方文档为准；核心都是让 Agent 读到 `SKILL.md`
> 并能执行 `scripts/msa.py`。不支持技能机制的 Agent，可把 SKILL.md 内容
> 贴进系统提示/项目规则文件，效果相同。

依赖：Python 3.8+。读 `.xlsx` 需要 openpyxl（`pip install openpyxl`）；
CSV 长表无任何第三方依赖。

## 用法

装好后直接对 Agent 说，例如：

- 「帮我做 GR&R」+ 附数据文件
- 「这份数据做 MSA，公差 10.1/9.9」
- 「检验员判定数据在 attribute.csv，看看一致性」

也可以脱离 Agent 直接跑脚本：

```bash
python3 scripts/msa.py auto assets/MSA数据模板.xlsx          # 模板全部分析
python3 scripts/msa.py auto 数据.csv --usl 10.1 --lsl 9.9     # 长表自动识别
python3 scripts/msa.py grr-crossed 数据.csv --usl 10.1 --lsl 9.9
python3 scripts/msa.py grr-nested 数据.xlsx
python3 scripts/msa.py bias 数据.csv --reference 10.0
python3 scripts/msa.py linearity 数据.csv
python3 scripts/msa.py stability 数据.csv
python3 scripts/msa.py attribute 数据.csv
python3 scripts/msa.py auto 数据.xlsx --json                  # 结构化输出
```

数据格式二选一：

1. **模板 Excel**：填 `assets/MSA数据模板.xlsx` 的对应工作表（可只填一部分），
   黄色单元格为参数（USL/LSL/参考值）。
2. **CSV/Excel 长表**：每行一次测量，表头中英文均可，例如
   `操作员,零件,测量值` / `operator,part,measurement`；
   属性用 `检验员,零件,判定,标准判定`；线性用 `参考值,测量值`；
   稳定性用 `子组,测量值`；偏倚用 `测量值` + `--reference`。

GR&R 交叉/嵌套由零件编号自动区分：编号跨操作员重复为交叉，
每位操作员编号互不重叠为嵌套（`auto` 模式）；也可显式选子命令。

## 自测

```bash
python3 tests/test_msa.py
```

含 Minitab 官方 GageData 基准断言（ANOVA %StudyVar=27.86、ndc=4、
方差分量逐项）、嵌套与属性示例、CLI 冒烟测试。

## 已知限制

- 嵌套型与交叉 ANOVA 要求平衡数据；交叉不平衡时降级为均值-极差法，嵌套不平衡拒绝计算。
- 偏倚口径与 Minitab 不同（样本标准差法、%偏倚以公差为分母），报告中注明。
- 交互去除 α=0.05 对齐现行 Minitab（手册为 0.25，可用 `--alpha-remove` 切换）。
- 无置信区间、Type 1、扩展 GR&R、信号探测法；稳定性仅判点出界。
- 结论为自动判定，正式审核提交前请由质量工程师复核数据采集方式。
