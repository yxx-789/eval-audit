---
name: eval-audit
description: 模型评估体系核验——用Meta-Checklist逐维度审核自动评估体系产出的Checklist质量，在原Excel最右侧追加判定结果、问题汇总、修改建议
---

# Meta-Eval Auditor — 模型评估体系核验 Agent

## 触发条件

当用户提供 Excel 文件并要求核验模型评估结果时调用。典型触发语：
- "核验这个评估数据"
- "帮我看一下这个 checklist 有没有问题"
- "审核模型的评估质量"

## 输入

一个 Excel 文件（`.xlsx`），列结构包含：
- 固定列：`query`（题目）、`Ground_Truth`（标准答案）
- 被测模型列：`{模型名}-response`、`{模型名}_score`、`{模型名}_detail`
- 可选人工标注列：`Checklist抽取是否有问题`、`{模型名}评估是否有问题`、`与业务方评估是否有区别`

被测模型数量：2-5 个，Agent 自动识别。

## 输出

在原 Excel 最右侧追加 3 列：

| 列 | 列名 | 内容 |
|----|------|------|
| 追加列+1 | Meta-Checklist判定 | JSON：15维逐维判定 + 置信度 + 备注 |
| 追加列+2 | 问题汇总 | 仅提取 no 和 部分 的维度摘要 |
| 追加列+3 | 修改建议 | 针对发现的问题，逐条给出 Checklist 修改建议 |

## 执行流程

### Step 1: 环境检查

```bash
python3 -c "import openpyxl, yaml, requests, json, os, sys, argparse; print('OK')" 2>&1
```

缺少依赖时提示安装：
```bash
pip3 install openpyxl pyyaml requests
```

### Step 2: 加载配置

读取 `config.yaml` 获取模型 API 配置。API key 支持环境变量替换（`${VAR_NAME}`）。

### Step 3: 加载 Meta-Checklist

读取 `.claude/skills/eval-audit/meta-checklist.yaml`，获取 6 个 category、15 个 dimension 的判定清单。

### Step 4: 读取 Excel 并识别模型

运行 `audit.py --mode scan <excel_path>` 确认：
1. 现有列数（max_column）
2. 被测模型列表（从 `*-response` 列提取）
3. 数据行数

输出摘要给用户确认。

### Step 5: 逐行核验

运行 `audit.py --mode audit <excel_path>`：

对每行数据的每个模型的 Checklist：
1. 组装 context：`{query, GT, 模型回答, checklist JSON}`
2. 对 6 个 category 分别调用 LLM（每 category 一次，共 6 次/模型）
3. 每 category 的 prompt 包含该 category 下 2-3 个维度的 rubric
4. LLM 返回该 category 下各维度的 `{result, confidence, note}`
5. 置信度派生（高/中/低）→ 低置信度 result 输出"需人工判断"
6. 汇总 6 个 category → 一条完整的 15 维判定结果

如果 `config.yaml` 配置了 `secondary_model`：双模型交叉验证 → 分歧降级。

### Step 6: 写入结果

在 max_column+1/+2/+3 写入追加列。

### Step 7: 输出统计摘要

```
处理完成: N 条样本, M 个模型
问题分布:
  - 覆盖完整性: X 个 no, Y 个 部分
  - 约束合理性: X 个 no, Y 个 部分
  - 权重合理性: X 个 no, Y 个 部分
  - 表述清晰度: X 个 no, Y 个 部分
  - 结构合理性: X 个 no, Y 个 部分
  - GT质量: X 个 no, Y 个需人工判断
置信度分布: 高 X%, 中 Y%, 低 Z%
```

## 使用方式

```bash
# 扫描模式（预览）
python3 .claude/skills/eval-audit/audit.py --mode scan test.xlsx

# 核验模式（执行）
python3 .claude/skills/eval-audit/audit.py --mode audit test.xlsx

# 指定输出路径
python3 .claude/skills/eval-audit/audit.py --mode audit test.xlsx --output result.xlsx
```

## 文件结构

```
.claude/skills/eval-audit/
├── SKILL.md              # 本文件 — Skill 定义
├── meta-checklist.yaml   # 15维度判定清单 + rubric
└── audit.py              # 执行脚本
config.yaml               # API 配置（已 gitignore）
```
