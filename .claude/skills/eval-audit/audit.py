#!/usr/bin/env python3
"""
Meta-Eval Auditor — 模型评估体系核验 Agent
============================================
用 Meta-Checklist 逐维度审核自动评估体系的 Checklist 质量，
在原 Excel 最右侧追加判定结果、问题汇总、修改建议。

用法:
  python3 audit.py --mode scan test.xlsx
  python3 audit.py --mode audit test.xlsx
  python3 audit.py --mode audit test.xlsx --output result.xlsx
"""

import argparse
import json
import os
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

import openpyxl
import requests
import yaml


# ============================================================
# 配置加载
# ============================================================

def resolve_env(value: str) -> str:
    """解析 ${VAR_NAME} 环境变量引用"""
    pattern = re.compile(r"\$\{(\w+)\}")
    matches = pattern.findall(value)
    for var in matches:
        env_val = os.environ.get(var, "")
        if not env_val:
            print(f"⚠ 警告: 环境变量 {var} 未设置，使用空字符串")
        value = value.replace(f"${{{var}}}", env_val)
    return value


def load_config(config_path: str = "config.yaml") -> dict:
    """加载 config.yaml，解析环境变量"""
    search_paths = [
        Path(config_path),
        Path.cwd() / config_path,
        Path(__file__).resolve().parent.parent.parent.parent / config_path,
    ]
    for p in search_paths:
        if p.exists():
            with open(p) as f:
                raw = f.read()
            # 解析环境变量
            for var in re.findall(r"\$\{(\w+)\}", raw):
                raw = raw.replace(f"${{{var}}}", os.environ.get(var, ""))
            return yaml.safe_load(raw)
    raise FileNotFoundError(f"找不到 config.yaml，搜索路径: {search_paths}")


def load_meta_checklist(skill_dir: str = None) -> dict:
    """加载 meta-checklist.yaml"""
    if skill_dir:
        p = Path(skill_dir) / "meta-checklist.yaml"
    else:
        p = Path(__file__).resolve().parent / "meta-checklist.yaml"
    with open(p) as f:
        return yaml.safe_load(f)


# ============================================================
# Excel 读写
# ============================================================

def scan_excel(path: str) -> dict:
    """扫描 Excel，返回结构信息"""
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    headers = [cell.value for cell in ws[1]]

    # 识别被测模型
    models = []
    for h in headers:
        if h and str(h).endswith("-response"):
            model_name = str(h)[:-len("-response")]
            models.append(model_name)

    # 验证每个模型的完整列
    model_info = []
    for m in models:
        score_col = f"{m}_score"
        detail_col = f"{m}_detail"
        model_info.append({
            "name": m,
            "response_col": headers.index(f"{m}-response") + 1,  # 1-based
            "score_col": headers.index(score_col) + 1 if score_col in headers else None,
            "detail_col": headers.index(detail_col) + 1 if detail_col in headers else None,
            "detail_col_name": detail_col,
        })

    result = {
        "path": path,
        "sheet": ws.title,
        "rows": ws.max_row - 1,  # 不含表头
        "max_column": ws.max_column,
        "headers": headers,
        "models": model_info,
    }
    wb.close()
    return result


def read_rows(path: str, model_info: list, limit: int = None) -> list:
    """逐行读取数据，组装为 LLM 可用的 context 列表"""
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    headers = [cell.value for cell in ws[1]]
    query_col = headers.index("query") + 1 if "query" in headers else None
    gt_col = headers.index("Ground_Truth") + 1 if "Ground_Truth" in headers else None
    # 业务评估详情列（可能为 eb5.1业务评估详情 或 业务评估详情）
    biz_col = None
    for h in headers:
        if h and "业务评估详情" in str(h):
            biz_col = headers.index(h) + 1
            break

    rows = []
    for row_idx in range(2, ws.max_row + 1):
        if limit and len(rows) >= limit:
            break
        uid = ws.cell(row=row_idx, column=headers.index("uid") + 1).value if "uid" in headers else row_idx
        query = ws.cell(row=row_idx, column=query_col).value if query_col else ""
        gt = ws.cell(row=row_idx, column=gt_col).value if gt_col else ""

        biz_eval = ws.cell(row=row_idx, column=biz_col).value if biz_col else ""
        row_data = {
            "row": row_idx,
            "uid": uid,
            "query": str(query) if query else "",
            "gt": str(gt) if gt else "",
            "biz_eval": str(biz_eval) if biz_eval else "",
            "models": [],
        }

        for m in model_info:
            response = ws.cell(row=row_idx, column=m["response_col"]).value
            detail_str = ws.cell(row=row_idx, column=m["detail_col"]).value if m["detail_col"] else None

            # 解析 checklist JSON
            checklist = None
            if detail_str:
                try:
                    checklist = json.loads(str(detail_str), strict=False)
                except json.JSONDecodeError:
                    checklist = {"parse_error": True, "raw": str(detail_str)[:500]}

            row_data["models"].append({
                "name": m["name"],
                "response": str(response) if response else "",
                "score_col": m["score_col"],
                "detail_col": m["detail_col"],
                "checklist": checklist,
            })

        rows.append(row_data)

    wb.close()
    return rows


def write_results(path: str, output_path: str, rows_data: list, model_info: list):
    """将判定结果写入 Excel 最右侧"""
    wb = openpyxl.load_workbook(path)
    ws = wb.active

    # 追加 3 列表头
    start_col = ws.max_column + 1
    ws.cell(row=1, column=start_col, value="Meta-Checklist判定")
    ws.cell(row=1, column=start_col + 1, value="问题汇总")
    ws.cell(row=1, column=start_col + 2, value="修改建议")

    for rd in rows_data:
        row_idx = rd["row"]
        ws.cell(row=row_idx, column=start_col, value=rd.get("meta_json", ""))
        ws.cell(row=row_idx, column=start_col + 1, value=rd.get("issues_summary", ""))
        ws.cell(row=row_idx, column=start_col + 2, value=rd.get("suggestions", ""))

    wb.save(output_path)
    wb.close()
    print(f"✓ 结果已写入: {output_path}")
    print(f"  追加列: col {start_col} (Meta-Checklist判定), "
          f"col {start_col+1} (问题汇总), col {start_col+2} (修改建议)")


# ============================================================
# LLM 调用
# ============================================================

def build_category_prompt(category: dict, query: str, gt: str,
                          model_response: str, checklist: dict) -> str:
    """为单个 category 构建判定 prompt"""
    dims_text = ""
    for d in category["dimensions"]:
        dims_text += f"""
### 维度 {d['id']}: {d['description']}
{d['rubric']}
"""

    checklist_text = json.dumps(checklist, ensure_ascii=False, indent=2)
    # 截断过长的 checklist 和回答
    if len(checklist_text) > 8000:
        checklist_text = checklist_text[:8000] + "\n... (truncated)"
    response_text = model_response[:6000]
    if len(model_response) > 6000:
        response_text += "\n... (truncated)"

    return f"""你是一个模型评估体系的质检员。请对以下评估 Checklist 按 {category['name']} 的维度逐条判定。

## 题目
{query}

## 标准答案 (Ground Truth)
{gt}

## 被测模型回答
{response_text}

## 需要被审核的 Checklist
```json
{checklist_text}
```

## 判定维度

{dims_text}

## 输出格式

对每个维度，输出一行 JSON（不要输出其他内容）：

{{"dimension_id": "X.X", "result": "yes|no|部分|n/a|需人工判断", "confidence": "高|中|低", "note": "具体判定依据，说明为什么给出这个结果"}}

注意：
- result 只能是 "yes", "no", "部分", "n/a", "需人工判断" 之一
- confidence 只能是 "高", "中", "低" 之一
- "高" 置信度：可以通过结构化比对确定（数条目、读字段值、搜索关键词等）
- "中" 置信度：需要语义理解但不依赖特定学科知识
- "低" 置信度：需要特定领域的深度知识才能判断（此时 result 应为"需人工判断"）
- note 必须具体，不能只写"符合要求"，要说明判断依据
- 维度 6.1 需要读取所有被测模型的回答来判断，此处你可能只有一个模型的回答，请仅基于该模型与GT的对比进行判断，标注"单模型结果，待Agent汇总后做多数票判定"

现在请逐维度输出判定结果（每行一个 JSON）："""


def call_llm(prompt: str, config: dict) -> dict:
    """调用配置的 LLM API"""
    # 调用间隔，避免触发 API 限流
    call_delay = config.get("batch", {}).get("call_delay_seconds", 0.3)
    if call_delay > 0:
        time.sleep(call_delay)

    model_cfg = config["primary_model"]
    headers = {
        "Authorization": f"Bearer {model_cfg['api_key']}",
        "Content-Type": "application/json",
    }

    payload = {
        "model": model_cfg["model"],
        "messages": [{"role": "user", "content": prompt}],
        "max_tokens": model_cfg.get("max_tokens", 4096),
        "temperature": model_cfg.get("temperature", 0.0),
    }

    api_base = model_cfg.get("api_base", "https://api.openai.com/v1")
    url = f"{api_base.rstrip('/')}/chat/completions"

    for attempt in range(config.get("batch", {}).get("retry_count", 2) + 1):
        try:
            resp = requests.post(url, headers=headers, json=payload, timeout=120)
            resp.raise_for_status()
            data = resp.json()
            content = data["choices"][0]["message"]["content"]
            return {"success": True, "content": content}
        except Exception as e:
            if attempt < config.get("batch", {}).get("retry_count", 2):
                delay = config.get("batch", {}).get("retry_delay_seconds", 1) * (2 ** attempt)
                time.sleep(delay)
            else:
                return {"success": False, "error": str(e)}
    return {"success": False, "error": "max retries exceeded"}


def parse_llm_response(content: str, expected_dims: list) -> list:
    """解析 LLM 返回的逐行 JSON"""
    results = []
    for line in content.strip().split("\n"):
        line = line.strip()
        if not line:
            continue
        # 尝试提取 JSON 对象
        try:
            # 找到 { 开始到 } 结束的 JSON
            start = line.find("{")
            end = line.rfind("}")
            if start >= 0 and end > start:
                obj = json.loads(line[start:end+1])
                if "dimension_id" in obj:
                    results.append(obj)
        except json.JSONDecodeError:
            continue
    return results


def derive_confidence(result: dict, dim_id: str) -> dict:
    """从判定来源派生最终置信度。LLM 自评的置信度作为参考，Agent 做最终裁定"""
    # 覆盖 LLM 的自评，基于维度特征和判断类型做派生
    llm_conf = result.get("confidence", "中")

    # 可确定性验证的维度 → 高置信度
    deterministic_dims = {
        "1.2",  # 数选项数 vs checklist条目数
        "3.2",  # 读 type 字段
        "4.2",  # 搜索模糊关键词
        "4.3",  # 语义相似度检测
        "5.2",  # 检查点语义去重
    }

    # 需要领域知识的维度 → 降级
    domain_dims = {"2.3"}  # 拔高/降低标准判断需要领域知识

    if dim_id in deterministic_dims:
        # 可确定性验证
        return {"confidence": "高", "source": "structural"}
    elif dim_id in domain_dims and llm_conf == "低":
        result["result"] = "需人工判断"
        result["note"] = (result.get("note", "") +
                          " [自动降级: 此维度需要深度领域知识，已标记为需人工判断]")
        return {"confidence": "低", "source": "domain_downgrade"}
    else:
        # 保持 LLM 自评，但限制"高"的使用
        if llm_conf == "高":
            return {"confidence": "中", "source": "llm_downgraded"}
        return {"confidence": llm_conf, "source": "llm_self"}


# ============================================================
# 结果聚合
# ============================================================

def aggregate_results(all_results: list, model_info: list) -> dict:
    """将各 category 的结果聚合为一条完整的 15 维判定"""
    meta = {}
    for cat_results in all_results:
        for r in cat_results:
            dim_id = r.get("dimension_id", "")
            if dim_id:
                conf_info = derive_confidence(r, dim_id)
                meta[dim_id] = {
                    "result": r.get("result", "需人工判断"),
                    "confidence": conf_info["confidence"],
                    "note": r.get("note", ""),
                }

    # 生成问题汇总
    issues = []
    for dim_id, v in sorted(meta.items()):
        if v["result"] in ("no", "部分", "需人工判断"):
            issues.append(f"{dim_id}({v['result']}): {v['note'][:80]}")

    issues_summary = ";\n".join(issues) if issues else "无"

    # 生成修改建议
    suggestions = _generate_suggestions(meta)

    return {
        "meta_json": json.dumps(meta, ensure_ascii=False),
        "issues_summary": issues_summary,
        "suggestions": suggestions,
    }


def _generate_suggestions(meta: dict) -> str:
    """基于 no/部分 维度生成修改建议"""
    suggestions = []
    counter = 0

    # 覆盖完整性
    if meta.get("1.1", {}).get("result") in ("no", "部分"):
        counter += 1
        suggestions.append(
            f"建议{counter}(覆盖完整性-1.1): 补充遗漏的检查点。"
            f"对照GT逐条检查核心结论是否都转化为了checklist条目。{meta['1.1'].get('note', '')}"
        )

    if meta.get("1.2", {}).get("result") in ("no", "部分"):
        counter += 1
        suggestions.append(
            f"建议{counter}(覆盖完整性-1.2): 为每个选项/要素添加独立检查点，确保不遗漏任何选项。"
        )

    if meta.get("1.3", {}).get("result") in ("no", "部分"):
        counter += 1
        suggestions.append(
            f"建议{counter}(覆盖完整性-1.3): 新增一票否决类型检查点(type: 必须检查点)，"
            f"覆盖所有必须满足的硬性要求。具体遗漏见备注: {meta['1.3'].get('note', '')}"
        )

    # 约束合理性
    if meta.get("2.1", {}).get("result") in ("no", "部分"):
        counter += 1
        suggestions.append(
            f"建议{counter}(约束合理性-2.1): 修改或删除绑定特定推理路径的检查点。"
            f"将 description 改为只检查结论正确性，不限制推理方法。"
        )

    if meta.get("2.2", {}).get("result") in ("no", "部分"):
        counter += 1
        suggestions.append(
            f"建议{counter}(约束合理性-2.2): 删除GT未要求的额外约束检查点。"
            f"每个检查点应能在GT中找到对应依据。"
        )

    if meta.get("2.3", {}).get("result") in ("no", "部分"):
        counter += 1
        suggestions.append(
            f"建议{counter}(约束合理性-2.3): 调整检查点标准至与GT一致，避免拔高或降低要求。"
        )

    # 权重合理性
    if meta.get("3.1", {}).get("result") in ("no", "部分"):
        counter += 1
        suggestions.append(
            f"建议{counter}(权重合理性-3.1): 提高核心检查点权重，降低次要检查点(格式类、表达类)权重。"
        )

    if meta.get("3.2", {}).get("result") in ("no", "部分"):
        counter += 1
        suggestions.append(
            f"建议{counter}(权重合理性-3.2): 将一票否决类检查点的 type 改为'必须检查点'，"
            f"或将不应一票否决的检查点改为'非必须检查点'。"
        )

    if meta.get("3.3", {}).get("result") in ("no", "部分"):
        counter += 1
        suggestions.append(
            f"建议{counter}(权重合理性-3.3): 调整权重分配，确保核心维度全错时总分不会偏高。"
            f"建议核心正确性检查点总权重 ≥60%。"
        )

    # 表述清晰度
    if meta.get("4.1", {}).get("result") in ("no", "部分"):
        counter += 1
        suggestions.append(
            f"建议{counter}(表述清晰度-4.1): 将模糊的 description 改为具体、可测量的判定标准。"
        )

    if meta.get("4.2", {}).get("result") == "no":
        counter += 1
        suggestions.append(
            f"建议{counter}(表述清晰度-4.2): 替换description中的模糊词(如'合理''适当')，"
            f"改为具体的数值、范围或明确的yes/no条件。"
        )

    if meta.get("4.3", {}).get("result") in ("no", "部分"):
        counter += 1
        suggestions.append(
            f"建议{counter}(表述清晰度-4.3): 合并语义重复的检查点，消除冗余。"
        )

    # 结构合理性
    if meta.get("5.1", {}).get("result") in ("no", "部分"):
        counter += 1
        suggestions.append(
            f"建议{counter}(结构合理性-5.1): 重新排列检查点顺序，建议: 核心结论→推理过程→表达形式。"
        )

    if meta.get("5.2", {}).get("result") in ("no", "部分"):
        counter += 1
        suggestions.append(
            f"建议{counter}(结构合理性-5.2): 合并语义高度相似的重复检查点。"
        )

    # GT质量
    if meta.get("6.1", {}).get("result") == "no":
        counter += 1
        suggestions.append(
            f"建议{counter}(GT质量-6.1): GT与多模型独立判断存在冲突，"
            f"建议业务方复核GT准确性。{meta['6.1'].get('note', '')}"
        )
    elif meta.get("6.1", {}).get("result") == "需人工判断":
        counter += 1
        suggestions.append(
            f"建议{counter}(GT质量-6.1): 无法自动判定GT是否一致（{meta['6.1'].get('note', '')[:80]}），"
            f"建议人工对比各模型结论与GT的一致性。"
        )

    # 业务评估一致性
    if meta.get("7.1", {}).get("result") in ("no", "部分"):
        counter += 1
        suggestions.append(
            f"建议{counter}(业务评估一致性-7.1): 自动评分与人工业务评估结论不一致。"
            f"自动打分逻辑: {meta['7.1'].get('note', '')[:100]}。建议复核自动评估体系的Checklist和打分逻辑。"
        )
    if meta.get("7.2", {}).get("result") not in ("n/a", "yes", "需人工判断"):
        counter += 1
        suggestions.append(
            f"建议{counter}(业务评估一致性-7.2): 根因分析: {meta['7.2'].get('note', '')[:150]}"
        )

    return "\n".join(suggestions) if suggestions else "无需修改"


# ============================================================
# 统计摘要
# ============================================================

def print_summary(rows_data: list, model_info: list):
    """输出统计摘要"""
    total = len(rows_data)
    dim_names = {
        "1.1": "GT覆盖完整性", "1.2": "多选覆盖", "1.3": "一票否决遗漏",
        "2.1": "推理路径绑定", "2.2": "额外约束", "2.3": "标准匹配",
        "3.1": "权重梯度", "3.2": "必须检查点设置", "3.3": "权重-虚高",
        "4.1": "描述可操作性", "4.2": "模糊描述", "4.3": "检查点重叠",
        "5.1": "逻辑分组", "5.2": "可合并项",
        "6.1": "GT冲突",
        "7.1": "业务评估一致性", "7.2": "不一致根因",
    }

    dim_counts = {k: {"no": 0, "部分": 0, "需人工判断": 0} for k in dim_names}
    conf_counts = {"高": 0, "中": 0, "低": 0}
    total_dims = 0

    for rd in rows_data:
        try:
            all_models = json.loads(rd.get("meta_json", "{}"))
        except json.JSONDecodeError:
            continue
        # 嵌套结构: {模型名: {dim_id: {result, confidence, note}}}
        for model_name, dims in all_models.items():
            if not isinstance(dims, dict):
                continue
            for dim_id, v in dims.items():
                total_dims += 1
                result = v.get("result", "")
                if result in ("no", "部分", "需人工判断"):
                    if dim_id in dim_counts:
                        dim_counts[dim_id][result] = dim_counts[dim_id].get(result, 0) + 1
                conf = v.get("confidence", "中")
                if conf in conf_counts:
                    conf_counts[conf] += 1

    print(f"\n{'='*60}")
    print(f"核验完成: {total} 条样本, {len(model_info)} 个模型 ({', '.join(m['name'] for m in model_info)})")
    print(f"总判定维度: {total_dims}")
    print(f"\n问题分布:")
    for dim_id, name in sorted(dim_names.items()):
        counts = dim_counts[dim_id]
        parts = []
        if counts["no"]:
            parts.append(f"no×{counts['no']}")
        if counts["部分"]:
            parts.append(f"部分×{counts['部分']}")
        if counts["需人工判断"]:
            parts.append(f"需人工判断×{counts['需人工判断']}")
        if parts:
            print(f"  {dim_id} {name}: {', '.join(parts)}")

    print(f"\n置信度分布:")
    for level in ("高", "中", "低"):
        count = conf_counts[level]
        pct = count / total_dims * 100 if total_dims > 0 else 0
        print(f"  {level}: {count} ({pct:.1f}%)")
    print(f"{'='*60}")


# ============================================================
# 主流程
# ============================================================

def process_row(categories: list, config: dict, row_data: dict,
                model_data: dict) -> list:
    """处理单行单模型的 category 判定（跳过 gt_quality，该维度由跨模型后处理统一判定）"""
    results = []
    query = row_data["query"]
    gt = row_data["gt"]
    response = model_data["response"]
    checklist = model_data["checklist"]

    if not checklist or "checklist" not in checklist:
        for cat in categories:
            results.append([{
                "dimension_id": d["id"],
                "result": "需人工判断",
                "confidence": "低",
                "note": f"Checklist JSON 不可解析: {checklist.get('parse_error', 'unknown') if checklist else 'null'}"
            } for d in cat["dimensions"]])
        return results

    for cat in categories:
        # 跳过 gt_quality 和 business_alignment — 由跨模型/跨评估后处理统一处理
        if cat.get("id") in ("gt_quality", "business_alignment"):
            continue

        prompt = build_category_prompt(cat, query, gt, response, checklist)
        llm_result = call_llm(prompt, config)

        if llm_result["success"]:
            parsed = parse_llm_response(llm_result["content"], cat["dimensions"])
            results.append(parsed)
        else:
            results.append([{
                "dimension_id": d["id"],
                "result": "需人工判断",
                "confidence": "低",
                "note": f"LLM调用失败: {llm_result.get('error', 'unknown')[:100]}"
            } for d in cat["dimensions"]])

    return results


def resolve_6_1_cross_model(config: dict, row_data: dict,
                            model_info: list, categories: list) -> dict:
    """
    跨模型判定 6.1: GT与多模型独立判断是否一致。
    一次 LLM 调用，传入所有模型的回答，由 LLM 做结论抽取+多数票。
    返回 {'result': ..., 'confidence': ..., 'note': ...}
    """
    # 找到 gt_quality category 的 rubric
    gt_cat = None
    for cat in categories:
        if cat.get("id") == "gt_quality":
            gt_cat = cat
            break
    if not gt_cat:
        return {"result": "需人工判断", "confidence": "低", "note": "未找到gt_quality维度定义"}

    dim = gt_cat["dimensions"][0]

    # 组装所有模型的回答摘要
    models_text = ""
    for i, m in enumerate(model_info):
        m_data = row_data.get("models", [])
        if i < len(m_data):
            response = m_data[i]["response"][:3000]
            models_text += f"\n### 被测模型 {i+1}: {m_data[i]['name']}\n{response}\n"

    if len(model_info) < 2:
        return {
            "result": "需人工判断",
            "confidence": "低",
            "note": f"仅{len(model_info)}个被测模型，无法形成多数票，需人工判断GT一致性"
        }

    prompt = f"""你是一个评估体系质检员。请判断 Ground Truth (GT) 与多个被测模型的独立判断是否一致。

## 题目
{row_data['query']}

## Ground Truth (GT)
{row_data['gt']}

## 所有被测模型的回答
{models_text}

## 判定任务

{dim['description']}

{dim['rubric']}

## 输出格式

输出一行 JSON（不要输出其他内容）：

{{"dimension_id": "6.1", "result": "yes|no|需人工判断", "confidence": "高|中|低", "note": "判定依据，列出每个模型与GT的对比结论"}}

注意：
- 有 ≥2 个模型且它们结论一致且均与GT不一致 → result = no (GT可疑)
- 仅1个模型与GT不一致 → result = yes (该模型自身错误)
- 所有模型都与GT一致 → result = yes
- 即使有2个以上模型，如果模型之间结论不一致，无法形成清晰多数→ result = 需人工判断"""

    llm_result = call_llm(prompt, config)
    if llm_result["success"]:
        parsed = parse_llm_response(llm_result["content"], [dim])
        if parsed:
            return parsed[0]

    return {"result": "需人工判断", "confidence": "低",
            "note": f"跨模型6.1判定失败: {llm_result.get('error', 'unknown')[:100]}"}


def resolve_7_business_alignment(config: dict, row_data: dict,
                                 model_info: list, categories: list) -> dict:
    """
    跨评估一致性判定 7.1+7.2:
    对比自动打分(checklist→score)与人工业务评估(eb5.1业务评估详情)的结论是否一致。
    返回 {'7.1': {...}, '7.2': {...}}
    """
    biz_cat = None
    for cat in categories:
        if cat.get("id") == "business_alignment":
            biz_cat = cat
            break
    if not biz_cat:
        return {"7.1": {"result": "n/a", "confidence": "低", "note": "未找到business_alignment维度"},
                "7.2": {"result": "n/a", "confidence": "低", "note": ""}}

    biz_eval = row_data.get("biz_eval", "")
    if not biz_eval or biz_eval.strip() == "":
        return {"7.1": {"result": "n/a", "confidence": "高", "note": "无人工业务评估数据"},
                "7.2": {"result": "n/a", "confidence": "高", "note": "无人工业务评估数据，7.2不适用"}}

    # 组装各模型的自动评分信息
    auto_scores_text = ""
    for m_data in row_data.get("models", []):
        score = None
        checklist = m_data.get("checklist", {})
        if checklist and isinstance(checklist, dict):
            score = checklist.get("final_score", "N/A")
        auto_scores_text += f"\n- {m_data['name']}: 自动评分={score}"

    prompt = f"""你是一个评估体系质检员。请对比自动评估结论与人工业务评估结论是否一致。

## 题目
{row_data['query']}

## 标准答案 (GT)
{row_data['gt']}

## 各模型自动评估结果
{auto_scores_text}

## 人工业务评估
{biz_eval}

## 判定任务

### 维度 7.1: 自动打分与人工业务评估结论是否一致？
{biz_cat['dimensions'][0]['rubric']}

### 维度 7.2: 若不一致，根因是什么？
{biz_cat['dimensions'][1]['rubric']}

## 输出格式

严格输出两行 JSON（不要输出其他内容）：

{{"dimension_id": "7.1", "result": "yes|no|部分|n/a", "confidence": "高|中|低", "note": "判定依据，说明两者的结论对比"}}
{{"dimension_id": "7.2", "result": "根因类别|n/a", "confidence": "高|中|低", "note": "若7.1非yes，说明根因分析；若7.1为yes，填n/a"}}"""

    llm_result = call_llm(prompt, config)
    if llm_result["success"]:
        parsed = parse_llm_response(llm_result["content"], biz_cat["dimensions"])
        result = {}
        for p in parsed:
            dim_id = p.get("dimension_id", "")
            if dim_id in ("7.1", "7.2"):
                result[dim_id] = p
        if "7.1" not in result:
            result["7.1"] = {"result": "需人工判断", "confidence": "低", "note": "解析失败"}
        if "7.2" not in result:
            result["7.2"] = {"result": "需人工判断", "confidence": "低", "note": "解析失败"}
        return result

    return {"7.1": {"result": "需人工判断", "confidence": "低",
                    "note": f"LLM调用失败: {llm_result.get('error', 'unknown')[:100]}"},
            "7.2": {"result": "需人工判断", "confidence": "低",
                    "note": f"LLM调用失败: {llm_result.get('error', 'unknown')[:100]}"}}


def main():
    parser = argparse.ArgumentParser(description="Meta-Eval Auditor")
    parser.add_argument("--mode", choices=["scan", "audit"], required=True,
                        help="scan: 预览结构 | audit: 执行核验")
    parser.add_argument("input", help="输入 Excel 文件路径")
    parser.add_argument("--output", "-o", help="输出路径（默认覆盖原文件）")
    parser.add_argument("--config", default="config.yaml", help="配置文件路径")
    parser.add_argument("--limit", type=int, help="限制处理行数（调试用）")
    parser.add_argument("--skill-dir", help="skill 目录路径（含 meta-checklist.yaml）")
    args = parser.parse_args()

    # 扫描模式
    info = scan_excel(args.input)
    if args.mode == "scan":
        print(f"文件: {args.input}")
        print(f"Sheet: {info['sheet']}")
        print(f"数据行: {info['rows']}")
        print(f"现有列数: {info['max_column']}")
        print(f"被测模型 ({len(info['models'])} 个):")
        for m in info["models"]:
            print(f"  - {m['name']}")
            print(f"    response_col={m['response_col']}, "
                  f"score_col={m['score_col']}, detail_col={m['detail_col']}")
        print(f"\n输出将追加至列 {info['max_column']+1}~{info['max_column']+3}")
        return

    # 核验模式
    print(f"加载配置: {args.config}")
    config = load_config(args.config)

    print(f"加载 Meta-Checklist...")
    checklist_def = load_meta_checklist(args.skill_dir)
    categories = checklist_def["categories"]
    dim_count = sum(len(c["dimensions"]) for c in categories)
    print(f"  已加载 {len(categories)} 个 category, {dim_count} 个 dimension")

    print(f"读取数据...")
    rows = read_rows(args.input, info["models"], limit=args.limit)
    print(f"  共 {len(rows)} 条样本")

    output_path = args.output or args.input

    # 排除 gt_quality 和 business_alignment 后的 category 数量（这两个由跨模型/跨评估后处理）
    eval_categories = [c for c in categories if c.get("id") not in ("gt_quality", "business_alignment")]
    total = len(rows) * len(info["models"]) * len(eval_categories) + len(rows) * 2  # +2 per row: 6.1 cross-model + 7.x business alignment
    print(f"\n开始核验 ({len(rows)}条 × {len(info['models'])}模型 "
          f"× {len(eval_categories)}category + {len(rows)}×2跨检查 = {total} 次LLM调用)...\n")

    processed = 0
    for rd in rows:
        model_results = {}  # {model_name: [cat1_results, cat2_results, ...]}

        for m_data in rd["models"]:
            cat_results = process_row(categories, config, rd, m_data)
            model_results[m_data["name"]] = cat_results

        # 跨模型判定 6.1
        cross_6_1 = resolve_6_1_cross_model(config, rd, info["models"], categories)
        conf_6_1 = derive_confidence(cross_6_1, "6.1")

        # 跨评估一致性判定 7.1 + 7.2
        biz_check = resolve_7_business_alignment(config, rd, info["models"], categories)

        # 聚合
        all_models_meta = {}
        for model_name, cat_results in model_results.items():
            meta = {}
            for cr in cat_results:
                for r in cr:
                    dim_id = r.get("dimension_id", "")
                    if dim_id:
                        conf_info = derive_confidence(r, dim_id)
                        meta[dim_id] = {
                            "result": r.get("result", "需人工判断"),
                            "confidence": conf_info["confidence"],
                            "note": r.get("note", ""),
                        }

            # 注入跨模型 6.1（所有模型共享同一结果）
            meta["6.1"] = {
                "result": cross_6_1.get("result", "需人工判断"),
                "confidence": conf_6_1["confidence"],
                "note": cross_6_1.get("note", ""),
            }
            # 注入跨评估一致性 7.1 + 7.2（所有模型共享同一结果）
            for dim_7 in ("7.1", "7.2"):
                v7 = biz_check.get(dim_7, {})
                conf_7 = derive_confidence(v7, dim_7)
                meta[dim_7] = {
                    "result": v7.get("result", "需人工判断"),
                    "confidence": conf_7["confidence"],
                    "note": v7.get("note", ""),
                }

            # 问题汇总
            issues = []
            for dim_id, v in sorted(meta.items()):
                if v["result"] in ("no", "部分", "需人工判断"):
                    issues.append(f"{dim_id}({v['result']}): {v['note'][:80]}")
            issues_summary = ";\n".join(issues) if issues else "无"

            # 修改建议
            suggestions = _generate_suggestions(meta)

            # 存入 model_name 维度
            all_models_meta[model_name] = {
                "meta": meta,
                "issues": issues_summary,
                "suggestions": suggestions,
            }

        # 将多模型结果合并为一行
        combined_meta = {}
        combined_issues_parts = []
        combined_suggestions_parts = []
        for model_name, mdata in all_models_meta.items():
            combined_meta[model_name] = mdata["meta"]
            if mdata["issues"] != "无":
                combined_issues_parts.append(f"[{model_name}]\n{mdata['issues']}")
            if mdata["suggestions"] != "无需修改":
                combined_suggestions_parts.append(f"[{model_name}]\n{mdata['suggestions']}")

        rd["meta_json"] = json.dumps(combined_meta, ensure_ascii=False)
        rd["issues_summary"] = "\n---\n".join(combined_issues_parts) if combined_issues_parts else "无"
        rd["suggestions"] = "\n---\n".join(combined_suggestions_parts) if combined_suggestions_parts else "无需修改"

        processed += 1
        print(f"  [{processed}/{len(rows)}] uid={rd['uid']} — "
              f"{'发现问题' if rd['issues_summary'] != '无' else '无问题'}")

    # 写入结果
    print(f"\n写入结果...")
    write_results(args.input, output_path, rows, info["models"])

    # 统计摘要
    print_summary(rows, info["models"])


if __name__ == "__main__":
    main()
