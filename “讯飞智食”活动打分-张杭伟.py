#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
============================================================
讯飞智食—FoodSeek 体验官活动 · 双模型批量打分脚本 (v2)
============================================================
用法: python batch_score.py

v2 改动: 输入源改为 D:\foodawards\name (按人分类的文件夹)
         从文件夹名自动获取姓名，从内容自动判板块
流程:
  1. 遍历 D:\foodawards\name 下的人员文件夹
  2. 提取每个文件夹中的文件文本(docx/xlsx/txt/csv)
  3. 读取 评分标准_评委手册.md 作为 System Prompt
  4. 分别调用 Qwen API 和 DeepSeek API 打分
  5. 双模型汇聚：取平均分 + 分歧检测(>15分标记人工复核)
  6. 输出：batch_results.json + batch_rankings.csv + batch_report.md

要求: pip install openai openpyxl mammoth
"""
def main():
    # 先测试API
    print("测试API连接...")
    try:
        test_client = OpenAI(api_key=QWEN_API_KEY, base_url=QWEN_BASE_URL)
        test_resp = test_client.chat.completions.create(
            model=QWEN_MODEL,
            messages=[{"role": "user", "content": "test"}],
            max_tokens=5
        )
        print("✅ API连接成功")
    except Exception as e:
        print(f"❌ API连接失败: {e}")
        print("请检查 QWEN_BASE_URL 和 QWEN_MODEL 配置")
        return 1


import csv
import json
import os
import re
import sys
import time
import traceback
from datetime import datetime
from pathlib import Path

# 修复 Windows GBK 终端遇到 emoji/特殊字符时崩溃的问题
if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from openai import OpenAI

# ══════════════════════════════════════════════════════════════
# ① API 配置
# ══════════════════════════════════════════════════════════════
QWEN_API_KEY    = ""
QWEN_BASE_URL   = "https://dashscope.aliyuncs.com/compatible-mode/v1"
QWEN_MODEL      = "qwen3.5-27b"

DEEPSEEK_API_KEY = ""
DEEPSEEK_BASE_URL = "https://dashscope.aliyuncs.com/compatible-mode/v1"
DEEPSEEK_MODEL   = "deepseek-v3.1"

# ══════════════════════════════════════════════════════════════
# ② 路径配置
# ══════════════════════════════════════════════════════════════
BASE_DIR        = r"D:\1-Desktop\foodseek智食社\7.1\评分系统"
NAME_DIR        = os.path.join(BASE_DIR, "name")            # 人员文件夹
RUBRIC_PATH     = os.path.join(BASE_DIR, "评分标准_评委手册.md")
OUTPUT_DIR      = os.path.join(BASE_DIR, "output")
OUTPUT_JSON     = os.path.join(OUTPUT_DIR, "batch_results.json")
OUTPUT_CSV      = os.path.join(OUTPUT_DIR, "batch_rankings.csv")
OUTPUT_REPORT   = os.path.join(OUTPUT_DIR, "batch_report.md")

# ══════════════════════════════════════════════════════════════
# ③ 评分参数
# ══════════════════════════════════════════════════════════════
TEMPERATURE       = 0.1
MAX_TOKENS        = 25000
MAX_RETRIES       = 3
DIVERGENCE_THRESH = 15
REQUEST_INTERVAL  = 1.5
MAX_SUBMISSION_CHARS = 12000

DIM_MAX_MAP = {
    1: {"authenticity": 30, "completeness": 25, "innovation": 25, "professionalism": 20},
    2: {"authenticity": 30, "completeness": 30, "innovation": 20, "professionalism": 20},
    3: {"authenticity": 30, "completeness": 25, "innovation": 20, "professionalism": 25},
}

DIM_KEYS = ["authenticity", "completeness", "innovation", "professionalism"]
DIM_NAMES = {"authenticity": "真实性", "completeness": "完整性",
             "innovation": "创新性", "professionalism": "专业性"}

TRACK_NAMES = {1: "板块一·智食创例—优选案例",
               2: "板块二·智食评鉴—使用反馈",
               3: "板块三·智食竞优—模型对比"}

# ══════════════════════════════════════════════════════════════
# ④ 工具函数 — 文本提取
# ══════════════════════════════════════════════════════════════

def load_file(path):
    with open(path, "r", encoding="utf-8") as f:
        return f.read()

def extract_docx_text(filepath):
    try:
        import mammoth
        with open(filepath, "rb") as f:
            result = mammoth.extract_raw_text(f)
        return result.value.strip()
    except Exception as e:
        return f"[docx读取失败: {e}]"

def extract_xlsx_text(filepath):
    """xlsx提取——子进程+临时文件隔离，防崩溃且突破stdout缓冲区限制"""
    import tempfile
    try:
        import subprocess
        # 输出写到临时文件，避免stdout缓冲区溢出导致大文件截断
        tmpfd, tmppath = tempfile.mkstemp(suffix=".txt", prefix="foodaward_xlsx_")
        os.close(tmpfd)
        code = (
            "import sys, openpyxl, os, traceback\n"
            "fp = sys.argv[1]\n"
            "out = sys.argv[2]\n"
            "try:\n"
            " wb = openpyxl.load_workbook(fp, data_only=True)\n"
            " parts = []\n"
            " for sname in wb.sheetnames:\n"
            "  ws = wb[sname]\n"
            "  rows = list(ws.iter_rows(values_only=True))\n"
            "  if not rows: continue\n"
            "  parts.append(f'\\n--- Sheet: {sname} ---')\n"
            "  if len(rows) > 200:\n"
            "   for row in rows[:50]: parts.append('\\t'.join(str(c) if c is not None else '' for c in row))\n"
            "   parts.append(f'... (省略 {len(rows)-70} 行) ...')\n"
            "   for row in rows[-20:]: parts.append('\\t'.join(str(c) if c is not None else '' for c in row))\n"
            "  else:\n"
            "   for row in rows: parts.append('\\t'.join(str(c) if c is not None else '' for c in row))\n"
            " wb.close()\n"
            " text = '\\n'.join(parts).strip()\n"
            " with open(out, 'w', encoding='utf-8') as f:\n"
            "  f.write(text)\n"
            "except Exception as e:\n"
            " with open(out, 'w', encoding='utf-8') as f:\n"
            "  f.write(f'[xlsx读取失败: {e}]')\n"
            "  traceback.print_exc()\n"
        )
        result = subprocess.run(
            [sys.executable, "-c", code, filepath, tmppath],
            capture_output=True, text=True, timeout=90,
            encoding="utf-8", errors="replace",
        )
        if result.returncode != 0:
            stderr_info = result.stderr[:300] if result.stderr else ""
            try: os.unlink(tmppath)
            except Exception: pass
            return f"[xlsx读取失败: 进程异常 code={result.returncode} stderr={stderr_info}]"
        # 从临时文件读取结果
        try:
            with open(tmppath, "r", encoding="utf-8") as f:
                content = f.read().strip()
        except Exception as e:
            content = f"[xlsx读取失败: 无法读取临时文件 {e}]"
        try: os.unlink(tmppath)
        except Exception: pass
        return content or f"[xlsx文件为空]"
    except subprocess.TimeoutExpired:
        try: os.unlink(tmppath)
        except Exception: pass
        return f"[xlsx读取超时(>90s)]"
    except Exception as e:
        try: os.unlink(tmppath)
        except Exception: pass
        return f"[xlsx读取失败: {e}]"

def extract_txt_text(filepath):
    for enc in ["utf-8", "utf-8-sig", "gbk", "gb2312"]:
        try:
            return Path(filepath).read_text(encoding=enc).strip()
        except (UnicodeDecodeError, UnicodeError):
            continue
    return Path(filepath).read_text(encoding="utf-8", errors="replace").strip()

def extract_file_text(filepath):
    ext = os.path.splitext(filepath)[1].lower()
    if ext == ".docx":
        return extract_docx_text(filepath)
    elif ext == ".xlsx":
        return extract_xlsx_text(filepath)
    elif ext in (".txt", ".csv", ".md"):
        return extract_txt_text(filepath)
    elif ext in (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp"):
        fname = os.path.basename(filepath)
        return f"[图片文件: {fname} — 内容未自动提取，请人工审阅]"
    elif ext == ".pdf":
        fname = os.path.basename(filepath)
        return f"[PDF文件: {fname} — 内容未自动提取，请人工审阅]"
    else:
        return f"[不支持的文件格式: {os.path.basename(filepath)}]"

def smart_truncate(text, max_chars):
    if len(text) <= max_chars:
        return text
    truncated = text[:max_chars]
    last_break = max(truncated.rfind("\n\n"), truncated.rfind("\n"), truncated.rfind("。"))
    if last_break > max_chars * 0.7:
        truncated = text[:last_break + 1]
    else:
        truncated = truncated[:max_chars]
    return truncated + f"\n\n[提示：原文共{len(text)}字符，已截断至{len(truncated)}字符以适配API限制]"

# ══════════════════════════════════════════════════════════════
# ⑤ 板块自动判定（关键词启发式）
# ══════════════════════════════════════════════════════════════

def guess_track(content_text):
    """根据内容关键词预判板块，返回 (track_id, track_name)"""
    cl = content_text.lower()
    scores = {1: 0, 2: 0, 3: 0}

    kw3 = ["模型对比", "chatgpt", "豆包", "通义千问", "kimi", "文心一言", "对比测试",
           "同命题", "单一变量", "deepseek", "glm", "qwen", "claude", "对比评测",
           "跨模型", "minimax", "gpt", "doubao"]
    kw2 = ["使用反馈", "使用体验", "优化建议", "亮点反馈", "不足反馈", "问题复现",
           "智食评鉴", "操作截图", "输出偏差", "体验反馈", "功能模块"]
    kw1 = ["案例", "论文检索", "文献摘要", "配方", "营养计算", "食谱", "实验辅助",
           "智食创例", "心得", "问题描述", "模型输出", "总结延伸"]

    for kw in kw3:
        scores[3] += cl.count(kw.lower())
    for kw in kw2:
        scores[2] += cl.count(kw.lower())
    for kw in kw1:
        scores[1] += cl.count(kw.lower())

    best = max(scores, key=scores.get)
    if scores[best] == 0:
        return 2  # 默认板块二
    return best

# ══════════════════════════════════════════════════════════════
# ⑥ 加载提交
# ══════════════════════════════════════════════════════════════

def load_submissions_from_name_dir():
    """遍历 D:\foodawards\name\ 返回提交列表（读取文件夹内所有文件）"""
    entries = []

    folders = sorted([d for d in os.listdir(NAME_DIR)
                      if os.path.isdir(os.path.join(NAME_DIR, d))],
                     key=lambda x: x)

    for folder_name in folders:
        try:
            folder_path = os.path.join(NAME_DIR, folder_name)
            all_files = sorted([
                f for f in os.listdir(folder_path)
                if os.path.isfile(os.path.join(folder_path, f))
                and not f.startswith("~$")
            ])

            target_files = all_files

            if not target_files:
                print(f"  [WARN] {folder_name}: 无匹配文件，跳过")
                continue

            # 拼接所有文件内容
            parts = [f"[参赛者: {folder_name}]"]
            for fname in target_files:
                fpath = os.path.join(folder_path, fname)
                text = extract_file_text(fpath)
                parts.append(f"\n=== 附件: {fname} ===\n{text}")

            full_text = "\n".join(parts)
            char_count = len(full_text)

            # 预判板块
            track_id = guess_track(full_text)
            track_name = TRACK_NAMES.get(track_id, "未知")

            sub_id = f"T{track_id}-{folder_name}"

            entries.append({
                "id": sub_id,
                "folder_name": folder_name,
                "participant_name": folder_name,
                "track": track_id,
                "track_name": track_name,
                "label": f"{folder_name}的参赛作品",
                "text_chars": char_count,
                "content": full_text,
                "files": target_files,
            })

            print(f"  [OK] {folder_name}: {len(target_files)}个文件, {char_count}字符, 预判{track_name}")

        except Exception as e:
            print(f"  [ERROR] {folder_name}: 加载失败 — {e}")
            traceback.print_exc()

    print(f"\n  共加载 {len(entries)} 份提交")
    return entries

# ══════════════════════════════════════════════════════════════
# ⑦ JSON 提取
# ══════════════════════════════════════════════════════════════

def extract_json(text):
    text = text.strip()
    if text.startswith("```"):
        lines = text.split("\n")
        if lines[0].startswith("```"):
            lines = lines[1:]
        if lines and lines[-1].strip() == "```":
            lines = lines[:-1]
        text = "\n".join(lines)
    return text

def parse_score_json(raw_text):
    cleaned = extract_json(raw_text)
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        start = cleaned.find("{")
        end = cleaned.rfind("}")
        if start >= 0 and end > start:
            try:
                return json.loads(cleaned[start:end+1])
            except json.JSONDecodeError:
                pass
        raise

# ══════════════════════════════════════════════════════════════
# ⑧ API 打分
# ══════════════════════════════════════════════════════════════

SYSTEM_PROMPT = None

def get_system_prompt():
    global SYSTEM_PROMPT
    if SYSTEM_PROMPT is None:
        SYSTEM_PROMPT = load_file(RUBRIC_PATH)
    return SYSTEM_PROMPT

# ══════════════════════════════════════════════════════════════
# ⑧½ 已确认有效参赛名单（评委人工审核通过，API不得以"无关/无效"否决）
# ══════════════════════════════════════════════════════════════

CONFIRMED_VALID = {
    "蔡佳玉", "顾文杰", "郭缘洁", "何俊杰", "何鑫阳", "胡峻浩", "贾晨钰", "姜飞宇", "李代静", "刘科", "刘旭东", "隋馨墨", "田甜", "王丽雯", "王智萌", "王梓萌", "杨璐", "易锦浩", "张杭伟", "张慧婷", "张洛", "张名义", "赵慧敏", "左士琳",  
}

def build_user_prompt(submission_text, track_id, submission_id, participant_name=""):
    # 对已确认有效的参赛者，附加真实性免责声明
    validity_note = ""
    if participant_name in CONFIRMED_VALID:
        validity_note = f"""

【⚠️ 评委特别说明 — 必须遵守】
参赛者「{participant_name}」的作品已经过竞赛组委会人工审核，确认：
1. 该作品为有效参赛，不存在抄袭、造假、盗用等一票否决情形；
2. 作品内容与FoodSeek大模型使用体验相关，符合参赛要求；
3. 作品真实性已被确认，你不得以"与FoodSeek无关""附件不可读""缺少截图"等理由判为无效参赛或一票否决。
你必须以该作品真实有效为前提，严格按照评分标准进行打分。"""

    return f"""【评分任务】
你是本次竞赛的评委。请严格按照 System Prompt 中给定的评分标准，
对以下参赛作品进行独立评分。你的评分结果将直接影响参赛者的排名。
{validity_note}
【参赛作品编号】{submission_id}
【所属板块】{TRACK_NAMES.get(track_id, '未知')}（track_id={track_id}）

【参赛作品内容】
{smart_truncate(submission_text, MAX_SUBMISSION_CHARS)}

【评分要求】
1. 首先确认作品所属板块为 track_id={track_id}
2. 按对应板块的四个维度逐一评估并打分
3. 每个维度必须填写 sub_level 字段（档内细分级别：勉强A/普通A/良好A/优秀A/标杆A，B/C/D同理），且 sub_level 必须与 score 对应的档内锚点一致
4. 每个维度的 comment 必须具体——指出具体的加分点和扣分点，严禁空洞套话
5. 总分必须等于四个维度得分之和
6. 只有作品确实存在抄袭、造假、盗用他人成果等硬证据时，才在 disqualification_reason 中说明并总分判0。不得以"缺少截图""附件格式""内容风格"等理由否决
7. 严格按照 System Prompt 中的 JSON Schema 格式输出，不要输出任何 JSON 之外的内容
8. 【重要】dimensions 对象必须使用英文 key：authenticity、completeness、innovation、professionalism，禁止使用中文 key"""

def call_model(client, model_name, system_prompt, user_prompt):
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            resp = client.chat.completions.create(
                model=model_name,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt},
                ],
                temperature=TEMPERATURE,
                max_tokens=MAX_TOKENS,
            )
            raw = resp.choices[0].message.content.strip()
            result = parse_score_json(raw)
            return {"raw": raw, "result": result, "attempt": attempt, "error": None}
        except json.JSONDecodeError:
            if attempt >= MAX_RETRIES:
                return {"raw": raw if 'raw' in locals() else "", "result": None,
                        "attempt": attempt,
                        "error": f"JSON parse failed after {MAX_RETRIES} attempts"}
            time.sleep(0.5)
        except Exception as e:
            if attempt >= MAX_RETRIES:
                return {"raw": "", "result": None, "attempt": attempt,
                        "error": f"API call failed: {str(e)}"}
            time.sleep(2 * attempt)

def score_submission(submission_id, submission_text, track_id, participant_name=""):
    system_prompt = get_system_prompt()
    user_prompt = build_user_prompt(submission_text, track_id, submission_id, participant_name)

    print(f"  [{submission_id}] track={track_id}, chars={len(submission_text)}", end="")

    # Qwen
    print("  Qwen...", end="", flush=True)
    qwen_client = OpenAI(api_key=QWEN_API_KEY, base_url=QWEN_BASE_URL)
    qwen_resp = call_model(qwen_client, QWEN_MODEL, system_prompt, user_prompt)
    time.sleep(REQUEST_INTERVAL)

    # DeepSeek
    print("DeepSeek...", end="", flush=True)
    ds_client = OpenAI(api_key=DEEPSEEK_API_KEY, base_url=DEEPSEEK_BASE_URL)
    ds_resp = call_model(ds_client, DEEPSEEK_MODEL, system_prompt, user_prompt)
    time.sleep(REQUEST_INTERVAL)

    return qwen_resp, ds_resp

# ══════════════════════════════════════════════════════════════
# ⑨ 双模型汇聚
# ══════════════════════════════════════════════════════════════

def aggregate_scores(qwen_result, deepseek_result, track_id):
    dim_max = DIM_MAX_MAP.get(track_id, DIM_MAX_MAP[1])

    qw_dq = qwen_result.get("disqualification_reason")
    ds_dq = deepseek_result.get("disqualification_reason")
    if qw_dq:
        return _make_disqualified(qwen_result, deepseek_result, "qwen", qw_dq)
    if ds_dq:
        return _make_disqualified(qwen_result, deepseek_result, "deepseek", ds_dq)

    qw_dims = qwen_result.get("dimensions", {})
    ds_dims = deepseek_result.get("dimensions", {})
    merged_dims = {}
    total_score = 0
    dim_divs = []

    for key in DIM_KEYS:
        qs = int(qw_dims.get(key, {}).get("score", 0)) if key in qw_dims else 0
        ds = int(ds_dims.get(key, {}).get("score", 0)) if key in ds_dims else 0
        avg = round((qs + ds) / 2)
        dim_divs.append({"dim": key, "qwen": qs, "deepseek": ds, "diff": abs(qs - ds)})
        merged_dims[key] = {
            "score": avg, "max": dim_max.get(key, 0),
            "qwen_score": qs, "deepseek_score": ds,
            "qwen_sub_level": qw_dims.get(key, {}).get("sub_level", ""),
            "deepseek_sub_level": ds_dims.get(key, {}).get("sub_level", ""),
            "qwen_comment": qw_dims.get(key, {}).get("comment", ""),
            "deepseek_comment": ds_dims.get(key, {}).get("comment", ""),
            "divergence": abs(qs - ds),
        }
        total_score += avg

    qw_total = qwen_result.get("total_score", 0)
    ds_total = deepseek_result.get("total_score", 0)
    divergence = abs(qw_total - ds_total)
    need_review = divergence > DIVERGENCE_THRESH

    return {
        "total_score": total_score,
        "qwen_total": qw_total, "deepseek_total": ds_total,
        "divergence": divergence,
        "need_human_review": need_review,
        "review_reason": f"双模型总分差异 {divergence} 分 (>{DIVERGENCE_THRESH}分阈值)" if need_review else "",
        "dimensions": merged_dims,
        "dimension_divergences": dim_divs,
        "disqualification_reason": None,
        "scoring_method": "qwen_deepseek_average",
        "qwen_overall_comment": qwen_result.get("overall_comment", ""),
        "deepseek_overall_comment": deepseek_result.get("overall_comment", ""),
    }

def _make_disqualified(qwen_result, deepseek_result, source, reason):
    return {
        "total_score": 0,
        "qwen_total": qwen_result.get("total_score", 0),
        "deepseek_total": deepseek_result.get("total_score", 0),
        "divergence": 0,
        "need_human_review": True,
        "review_reason": f"{source.upper()} 判定一票否决: {reason}",
        "dimensions": {},
        "dimension_divergences": [],
        "disqualification_reason": reason,
        "disqualified_by": source,
        "scoring_method": f"{source}_only_disqualified",
    }

# ══════════════════════════════════════════════════════════════
# ⑨½ Z-Score 校准 — 消除双模型系统性评分偏差
# ══════════════════════════════════════════════════════════════

def calibrate_all_scores(all_results):
    """
    Z-Score归一化消除双模型系统性评分偏差。

    问题：DeepSeek倾向给所有人打相近分数（如一律82分），方差极低，
         简单算术平均会导致DeepSeek的惰性评分主导结果，丧失区分度。
    方案：对每个模型的每个维度分别Z-Score归一化 → 方差加权平均 →
         映射回共同量表 → 求和得总分。
    """
    import statistics

    # 收集双模型均有效的提交
    valid = []
    for r in all_results:
        agg = r.get("aggregated")
        if not agg or agg.get("disqualification_reason"):
            continue
        dims = agg.get("dimensions", {})
        if not dims:
            continue
        # 检查是否四个维度都有双模型分数
        has_both = all(
            dims.get(k, {}).get("qwen_score") is not None and
            dims.get(k, {}).get("deepseek_score") is not None
            for k in DIM_KEYS
        )
        if not has_both:
            continue
        valid.append(r)

    if len(valid) < 3:
        print("  [校准] 有效双模型样本不足(<3)，跳过Z-Score校准")
        return

    # ============================================================
    # 1. 计算各维度统计量 & 全局权重
    # ============================================================
    LOW_VAR_THRESHOLD = 8  # 标准差<8分 → 该模型在此维度缺乏区分度

    dim_stats = {}
    global_qw_var_sum = 0
    global_ds_var_sum = 0

    for dim_key in DIM_KEYS:
        qw_scores = []
        ds_scores = []
        for r in valid:
            d = r["aggregated"]["dimensions"].get(dim_key, {})
            qs = d.get("qwen_score")
            dss = d.get("deepseek_score")
            if qs is not None and dss is not None:
                qw_scores.append(qs)
                ds_scores.append(dss)

        qw_mean = statistics.mean(qw_scores) if qw_scores else 0
        qw_std = statistics.stdev(qw_scores) if len(qw_scores) > 1 else 1
        ds_mean = statistics.mean(ds_scores) if ds_scores else 0
        ds_std = statistics.stdev(ds_scores) if len(ds_scores) > 1 else 1

        dim_stats[dim_key] = {
            "qw_mean": qw_mean, "qw_std": qw_std,
            "ds_mean": ds_mean, "ds_std": ds_std,
            "qw_low_var": qw_std < LOW_VAR_THRESHOLD,
            "ds_low_var": ds_std < LOW_VAR_THRESHOLD,
        }
        global_qw_var_sum += qw_std ** 2
        global_ds_var_sum += ds_std ** 2

    # 方差加权：方差越大的模型权重越高（区分度越好）
    qw_global_weight = global_qw_var_sum / (global_qw_var_sum + global_ds_var_sum) if (global_qw_var_sum + global_ds_var_sum) > 0 else 0.5
    ds_global_weight = 1 - qw_global_weight

    # 打印校准信息
    qw_total_raw = [r["aggregated"]["qwen_total"] for r in valid if r["aggregated"].get("qwen_total") is not None]
    ds_total_raw = [r["aggregated"]["deepseek_total"] for r in valid if r["aggregated"].get("deepseek_total") is not None]
    qw_t_mean = statistics.mean(qw_total_raw) if qw_total_raw else 0
    qw_t_std = statistics.stdev(qw_total_raw) if len(qw_total_raw) > 1 else 1
    ds_t_mean = statistics.mean(ds_total_raw) if ds_total_raw else 0
    ds_t_std = statistics.stdev(ds_total_raw) if len(ds_total_raw) > 1 else 1

    print(f"\n  ═══ Z-Score校准 ═══")
    print(f"  Qwen总分:   μ={qw_t_mean:.1f}  σ={qw_t_std:.1f}  "
          f"[{'低区分度!' if qw_t_std < LOW_VAR_THRESHOLD else '正常'}]")
    print(f"  DeepSeek总分: μ={ds_t_mean:.1f}  σ={ds_t_std:.1f}  "
          f"[{'低区分度!' if ds_t_std < LOW_VAR_THRESHOLD else '正常'}]")
    print(f"  权重: Qwen={qw_global_weight:.3f}  DeepSeek={ds_global_weight:.3f}")
    print(f"  (模型方差越大→区分度越好→权重越高)")

    # ============================================================
    # 2. 对各维度逐项校准
    # ============================================================
    for dim_key in DIM_KEYS:
        st = dim_stats[dim_key]
        qw_mean, qw_std = st["qw_mean"], st["qw_std"]
        ds_mean, ds_std = st["ds_mean"], st["ds_std"]
        common_mean = (qw_mean + ds_mean) / 2
        common_std = (qw_std + ds_std) / 2

        for r in valid:
            d = r["aggregated"]["dimensions"].get(dim_key, {})
            qs = d.get("qwen_score")
            dss = d.get("deepseek_score")
            if qs is None or dss is None:
                continue

            # Z-Score
            z_qw = (qs - qw_mean) / qw_std if qw_std > 0 else 0
            z_ds = (dss - ds_mean) / ds_std if ds_std > 0 else 0
            # 方差加权平均
            z_avg = z_qw * qw_global_weight + z_ds * ds_global_weight
            # 映射回共同量表
            calibrated = common_mean + z_avg * common_std
            calibrated = max(0, min(d.get("max", 999), round(calibrated)))

            d["score"] = calibrated
            d["qwen_score_raw"] = qs
            d["deepseek_score_raw"] = dss
            d["calibrated"] = True

    # ============================================================
    # 3. 重新计算总分 & 分歧
    # ============================================================
    for r in valid:
        agg = r["aggregated"]
        dims = agg.get("dimensions", {})
        # 总分 = 各维度校准分之和
        new_total = sum(d.get("score", 0) for d in dims.values())
        old_total = agg["total_score"]

        # 在Z空间中计算分歧
        qw_t = agg.get("qwen_total", 0) or 0
        ds_t = agg.get("deepseek_total", 0) or 0
        z_qw_t = (qw_t - qw_t_mean) / qw_t_std if qw_t_std > 0 else 0
        z_ds_t = (ds_t - ds_t_mean) / ds_t_std if ds_t_std > 0 else 0
        z_divergence = abs(z_qw_t - z_ds_t) * ((qw_t_std + ds_t_std) / 2)

        agg["total_score"] = new_total
        agg["total_score_raw_avg"] = old_total
        agg["divergence"] = round(z_divergence)
        agg["need_human_review"] = z_divergence > DIVERGENCE_THRESH
        agg["scoring_method"] = "zscore_calibrated_average"
        agg["review_reason"] = (
            f"Z-Space分歧 {z_divergence:.0f} 分 (>{DIVERGENCE_THRESH}分阈值)"
            if z_divergence > DIVERGENCE_THRESH else ""
        )

    print(f"  校准完成: {len(valid)} 份提交已Z-Score归一化\n")
    return dim_stats


# ══════════════════════════════════════════════════════════════
# ⑩ 排名与报告
# ══════════════════════════════════════════════════════════════

def rank_submissions(aggregated_results):
    def sort_key(item):
        agg = item.get("aggregated", {})
        dims = agg.get("dimensions", {})
        total = agg.get("total_score", 0)
        auth = dims.get("authenticity", {}).get("score", 0)
        prof = dims.get("professionalism", {}).get("score", 0)
        innov = dims.get("innovation", {}).get("score", 0)
        return (-total, -auth, -prof, -innov)
    ranked = sorted(aggregated_results, key=sort_key)
    for i, item in enumerate(ranked):
        item["rank"] = i + 1
    return ranked

def generate_ranked_entries(ranked_results):
    rows = []
    for item in ranked_results:
        track_id = item.get("track_id", 0)
        track_map_short = {1: "优选案例", 2: "使用反馈", 3: "模型对比"}
        agg = item.get("aggregated", {})
        dims = agg.get("dimensions", {})
        dim_scores = []
        for key in DIM_KEYS:
            d = dims.get(key, {})
            dim_scores.append(f"{d.get('score', 0)}/{d.get('max', '?')}")
        rows.append({
            "rank": item.get("rank", "-"),
            "id": item.get("id", ""),
            "participant_name": item.get("participant_name", ""),
            "track": f"板块{track_id}·{track_map_short.get(track_id, '?')}",
            "label": item.get("label", ""),
            "total": agg.get("total_score", 0),
            "qwen_total": agg.get("qwen_total", 0),
            "deepseek_total": agg.get("deepseek_total", 0),
            "divergence": agg.get("divergence", 0),
            "need_review": "[!]是" if agg.get("need_human_review") else "",
            "disqualified": agg.get("disqualification_reason", ""),
            "dim_scores": " | ".join(dim_scores),
            "dim_detail": dims,
            "qwen_overall": agg.get("qwen_overall_comment", ""),
            "deepseek_overall": agg.get("deepseek_overall_comment", ""),
        })
    return rows

def generate_csv(ranked_entries):
    with open(OUTPUT_CSV, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["排名", "姓名", "板块", "最终总分", "Qwen总分",
                          "DeepSeek总分", "分歧", "需人工复核", "一票否决",
                          "真实性", "完整性", "创新性", "专业性"])
        for r in ranked_entries:
            dims = r["dim_detail"]
            writer.writerow([
                r["rank"], r.get("participant_name", ""), r["track"], r["total"],
                r["qwen_total"], r["deepseek_total"], r["divergence"],
                r["need_review"], r["disqualified"],
                dims.get("authenticity", {}).get("score", ""),
                dims.get("completeness", {}).get("score", ""),
                dims.get("innovation", {}).get("score", ""),
                dims.get("professionalism", {}).get("score", ""),
            ])


def generate_markdown_report(ranked_entries, stats, all_results):
    lines = []
    lines.append("# 讯飞智食—FoodSeek 体验官活动 · 双模型评审报告")
    lines.append(f"\n**生成时间**: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    lines.append(f"**评审模型**: Qwen ({QWEN_MODEL}) + DeepSeek ({DEEPSEEK_MODEL})")
    lines.append(f"**温度参数**: {TEMPERATURE}")
    lines.append(f"**分歧阈值**: {DIVERGENCE_THRESH} 分")
    lines.append(f"\n---\n")

    # ================================================================
    # 第一部分（原有）：评审统计 + 分数分布
    # ================================================================
    lines.append("## 一、评审统计")
    lines.append(f"- 参赛作品总数: {stats['total']}")
    lines.append(f"- 成功评分: {stats['success']}")
    lines.append(f"- 评分失败: {stats['failed']}")
    lines.append(f"- 需人工复核: {stats['need_review']}")
    lines.append(f"- 一票否决: {stats['disqualified']}")
    lines.append(f"- 评分方法: Z-Score校准后平均 (消除模型系统性偏差)")
    lines.append(f"- 板块一(优选案例): {stats['track1']} 份")
    lines.append(f"- 板块二(使用反馈): {stats['track2']} 份")
    lines.append(f"- 板块三(模型对比): {stats['track3']} 份")

    lines.append(f"\n### 分数分布")
    dist = stats.get("distribution", {})
    for label in ["90+ (卓越)", "80-89 (优秀)", "70-79 (良好)", "60-69 (合格)", "<60 (不合格)"]:
        lines.append(f"- {label}: {dist.get(label, 0)} 份")

    # ================================================================
    # 第二部分（新增①）：Qwen 与 DeepSeek 独立打分表
    # ================================================================
    lines.append("\n## 二、各模型独立打分表（双模型原始输出对比）")
    lines.append("下表展示每个作品由 Qwen 和 DeepSeek 分别给出的各维度得分及总分（未经Z-Score校准的原始分数）。")
    lines.append("| 参赛者 | 板块 | Qwen总分 | Qwen-真实性 | Qwen-完整性 | Qwen-创新性 | Qwen-专业性 | DeepSeek总分 | DS-真实性 | DS-完整性 | DS-创新性 | DS-专业性 |")
    lines.append("|--------|------|---------|------------|------------|------------|------------|--------------|----------|----------|----------|----------|")
    for item in all_results:
        agg = item.get("aggregated")
        if not agg:
            continue
        dims = agg.get("dimensions", {})
        qw_total = agg.get("qwen_total", "N/A")
        ds_total = agg.get("deepseek_total", "N/A")
        qw_auth = dims.get("authenticity", {}).get("qwen_score", "N/A")
        qw_comp = dims.get("completeness", {}).get("qwen_score", "N/A")
        qw_innov = dims.get("innovation", {}).get("qwen_score", "N/A")
        qw_prof = dims.get("professionalism", {}).get("qwen_score", "N/A")
        ds_auth = dims.get("authenticity", {}).get("deepseek_score", "N/A")
        ds_comp = dims.get("completeness", {}).get("deepseek_score", "N/A")
        ds_innov = dims.get("innovation", {}).get("deepseek_score", "N/A")
        ds_prof = dims.get("professionalism", {}).get("deepseek_score", "N/A")
        track_name = TRACK_NAMES.get(item.get("track_id"), "未知")
        name = item.get("participant_name", "")
        lines.append(
            f"| {name} | {track_name} | {qw_total} | {qw_auth} | {qw_comp} | {qw_innov} | {qw_prof} | "
            f"{ds_total} | {ds_auth} | {ds_comp} | {ds_innov} | {ds_prof} |"
        )

    # ================================================================
    # 第三部分（原有）：评分排名（保留原表）
    # ================================================================
    lines.append(f"\n## 三、最终评分排名（校准后总分）")
    lines.append("| 排名 | 姓名 | 板块 | 最终总分 | Qwen | DeepSeek | 分歧 | 复核 |")
    lines.append("|------|------|------|----------|------|----------|------|------|")
    for r in ranked_entries:
        review_mark = "[!]" if r["need_review"] else ""
        dq_mark = f" 🚫{r['disqualified']}" if r.get("disqualified") else ""
        name = r.get("participant_name", "")
        lines.append(
            f"| {r['rank']} | {name} | {r['track']} | "
            f"**{r['total']}**{dq_mark} | {r['qwen_total']} | {r['deepseek_total']} | "
            f"{r['divergence']} | {review_mark} |"
        )

    # ================================================================
    # 第四部分（新增②）：评分标准及明细内容（维度级评语）
    # ================================================================
    lines.append("\n## 四、评分标准及明细内容（各维度打分依据）")
    lines.append("以下展示每个作品在四个维度上的具体得分、等级、子等级，以及双模型给出的评语（体现加分/扣分理由）。")
    for item in all_results:
        agg = item.get("aggregated")
        if not agg:
            continue
        name = item.get("participant_name", "")
        track_id = item.get("track_id", 0)
        track_name = TRACK_NAMES.get(track_id, "未知板块")
        lines.append(f"\n### {name} （{track_name}）")
        dims = agg.get("dimensions", {})
        for key in DIM_KEYS:
            d = dims.get(key, {})
            if not d:
                continue
            # 得分与满分
            score = d.get("score", "?")
            max_score = d.get("max", "?")
            # 等级：优先取 level 字段，若没有则从 sub_level 中提取首字符
            level = d.get("level", "")
            sub_level = d.get("sub_level", "")
            if not level and sub_level:
                # 从 "良好A" 中提取 "A"
                import re
                match = re.search(r'[ABCD]$', sub_level)
                if match:
                    level = match.group()
            if not level:
                level = "?"
            # 评语
            qw_comment = d.get("qwen_comment", "（无评语）")
            ds_comment = d.get("deepseek_comment", "（无评语）")
            dim_name = DIM_NAMES.get(key, key)
            lines.append(f"- **{dim_name}** ({key})：得分 {score}/{max_score}，等级 {level}，子等级 {sub_level}")
            lines.append(f"  - Qwen评语：{qw_comment}")
            lines.append(f"  - DeepSeek评语：{ds_comment}")
        # 总体评语
        qw_overall = agg.get("qwen_overall_comment", "")
        ds_overall = agg.get("deepseek_overall_comment", "")
        if qw_overall or ds_overall:
            lines.append(f"- **总体评价**：")
            if qw_overall:
                lines.append(f"  - Qwen：{qw_overall}")
            if ds_overall:
                lines.append(f"  - DeepSeek：{ds_overall}")

    # ================================================================
    # 第五部分（原有）：需要人工复核的清单 + 一票否决清单
    # ================================================================
    review_items = [r for r in ranked_entries if r["need_review"]]
    if review_items:
        lines.append(f"\n## 五、需人工复核作品（分歧 > {DIVERGENCE_THRESH} 分）")
        for r in review_items:
            lines.append(f"\n### {r['participant_name']} — {r['track']}")
            lines.append(f"- 最终总分: **{r['total']}** | Qwen总分: {r['qwen_total']} | DeepSeek总分: {r['deepseek_total']} | 分歧: {r['divergence']}分")
            if r.get("disqualified"):
                lines.append(f"- 一票否决: {r['disqualified']}")
            lines.append(f"- Qwen 总评: {r.get('qwen_overall', '')}")
            lines.append(f"- DeepSeek 总评: {r.get('deepseek_overall', '')}")

    dq_items = [r for r in ranked_entries if r.get("disqualified")]
    if dq_items:
        lines.append(f"\n## 六、一票否决作品")
        for r in dq_items:
            lines.append(f"- **{r['participant_name']}**: {r['disqualified']}")

    # ================================================================
    # 第六部分（新增③）：打分规则合理性分析
    # ================================================================
    lines.append("\n## 七、打分规则合理性分析")
    # 统计有效分数
    valid_scores = [r["total"] for r in ranked_entries if not r.get("disqualified")]
    if valid_scores:
        import statistics
        avg_score = statistics.mean(valid_scores)
        std_score = statistics.stdev(valid_scores) if len(valid_scores) > 1 else 0
        max_score = max(valid_scores)
        min_score = min(valid_scores)
        lines.append(f"- **最终总分统计**：平均分 {avg_score:.1f}，标准差 {std_score:.1f}，最高 {max_score}，最低 {min_score}")
        lines.append(f"- **分数段分布**：{stats.get('distribution', {})}")

        # 模型一致性分析
        divergences = [r["divergence"] for r in ranked_entries if r.get("divergence") is not None]
        if divergences:
            avg_div = statistics.mean(divergences)
            max_div = max(divergences)
            lines.append(f"- **双模型总分分歧**：平均分歧 {avg_div:.1f} 分，最大分歧 {max_div} 分（阈值 {DIVERGENCE_THRESH} 分）")
            lines.append(f"  需人工复核作品数：{stats['need_review']} 份")

        # 各维度区分度
        dim_avg = {}
        for key in DIM_KEYS:
            scores = []
            for r in ranked_entries:
                d = r.get("dim_detail", {}).get(key, {})
                s = d.get("score")
                if s is not None:
                    scores.append(s)
            if scores:
                dim_avg[key] = statistics.mean(scores)
                dim_std = statistics.stdev(scores) if len(scores) > 1 else 0
                max_score_dim = max(scores)
                min_score_dim = min(scores)
                lines.append(f"- **维度「{DIM_NAMES.get(key, key)}」**：平均 {dim_avg[key]:.1f}，标准差 {dim_std:.1f}，范围 {min_score_dim}-{max_score_dim}")

        # 校准效果
        calibrated_count = sum(1 for r in all_results if r.get("aggregated", {}).get("scoring_method") == "zscore_calibrated_average")
        lines.append(f"- **Z-Score校准**：共 {calibrated_count} 份作品采用校准平均分，用于消除模型系统性偏差。")

        # 建议部分
        lines.append("\n### 规则调整建议")
        if std_score < 8:
            lines.append("- **总分区分度不足**：标准差低于8，建议检查评分标准是否过于宽松，考虑增大维度权重差异或细化评分指南。")
        else:
            lines.append("- **总分区分度良好**：标准差在合理范围，当前规则能有效区分作品质量。")

        if max_div > DIVERGENCE_THRESH * 1.5:
            lines.append("- **模型分歧较大**：部分作品分歧远超阈值，建议复核这些作品并考虑是否需要调整评分规则中主观性较强的维度（如创新性）的描述。")
        else:
            lines.append("- **模型一致性较好**：多数作品双模型分歧在可接受范围，当前规则解释性强。")

        # 额外提示
        lines.append("\n**潜在改进方向**：")
        lines.append("- 若「创新性」维度平均分明显低于其他维度，可考虑在评分标准中增加更多创新类型的示例，帮助评委把握尺度。")
        lines.append("- 若「真实性」维度分歧较大，可进一步明确“可验证材料”的具体形式（如截图、录屏、时间戳等），减少模型主观判断差异。")
        lines.append("- 若校准前后排名变化较大，说明某个模型的评分偏差较明显，可考虑后续人工复核校准幅度较大的作品。")

    lines.append(f"\n---\n*本报告由双模型打分 + Z-Score校准脚本自动生成*")
    return "\n".join(lines)

# ══════════════════════════════════════════════════════════════
# ⑪ 主流程
# ══════════════════════════════════════════════════════════════

def main():
    print("=" * 70)
    print("讯飞智食—FoodSeek 体验官活动 · 双模型批量打分 (v2)")
    print(f"启动时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"输入源: {NAME_DIR}")
    print("=" * 70)

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    # 加载提交
    print("\n[1/6] 从 name/ 目录加载参赛作品...")
    entries = load_submissions_from_name_dir()

    if not entries:
        print("[ERROR] 未找到有效提交")
        return 1

    # 加载评分标准
    print("\n[2/6] 加载评分标准 System Prompt...")
    rubric = load_file(RUBRIC_PATH)
    print(f"  评分标准 {len(rubric)} 字符")

    # 逐份打分
    print(f"\n[3/6] 逐份双模型评分 (Qwen + DeepSeek)...")
    print("-" * 50)

    all_results = []
    success_count = 0
    fail_count = 0

    for idx, entry in enumerate(entries):
        sub_id = entry["id"]
        track = entry["track"]
        label = entry["label"]
        content = entry["content"]
        name_str = entry.get("participant_name", "")

        print(f"\n[{idx+1}/{len(entries)}] {name_str} | track={track}")

        try:
            qwen_resp, ds_resp = score_submission(sub_id, content, track, name_str)

            qw_ok = qwen_resp.get("result") is not None
            ds_ok = ds_resp.get("result") is not None
            print(f"    Qwen: {'OK' if qw_ok else 'FAIL'} | DeepSeek: {'OK' if ds_ok else 'FAIL'}")

            if not qw_ok and not ds_ok:
                print(f"    [ERROR] 双模型均失败")
                fail_count += 1
                all_results.append({
                    "id": sub_id, "track_id": track, "label": label,
                    "participant_name": name_str,
                    "qwen_error": qwen_resp.get("error"),
                    "deepseek_error": ds_resp.get("error"),
                    "aggregated": None,
                })
                continue

            # 单模型成功处理
            if qw_ok and not ds_ok:
                result = qwen_resp["result"]
                dim_max = DIM_MAX_MAP.get(track, DIM_MAX_MAP[1])
                dims = {}
                for k in DIM_KEYS:
                    d = result.get("dimensions", {}).get(k, {})
                    dims[k] = {"score": d.get("score", 0), "max": dim_max.get(k, 0),
                               "qwen_score": d.get("score", 0), "deepseek_score": None,
                               "qwen_sub_level": d.get("sub_level", ""), "deepseek_sub_level": "",
                               "qwen_comment": d.get("comment", ""), "deepseek_comment": "[DeepSeek评分失败]",
                               "divergence": 0}
                aggregated = {
                    "total_score": result.get("total_score", 0),
                    "qwen_total": result.get("total_score", 0), "deepseek_total": None,
                    "divergence": 0, "need_human_review": True,
                    "review_reason": "DeepSeek评分失败，仅Qwen参考",
                    "dimensions": dims, "scoring_method": "qwen_only",
                    "qwen_overall_comment": result.get("overall_comment", ""),
                    "deepseek_overall_comment": "",
                }
            elif ds_ok and not qw_ok:
                result = ds_resp["result"]
                dim_max = DIM_MAX_MAP.get(track, DIM_MAX_MAP[1])
                dims = {}
                for k in DIM_KEYS:
                    d = result.get("dimensions", {}).get(k, {})
                    dims[k] = {"score": d.get("score", 0), "max": dim_max.get(k, 0),
                               "qwen_score": None, "deepseek_score": d.get("score", 0),
                               "qwen_sub_level": "", "deepseek_sub_level": d.get("sub_level", ""),
                               "qwen_comment": "[Qwen评分失败]", "deepseek_comment": d.get("comment", ""),
                               "divergence": 0}
                aggregated = {
                    "total_score": result.get("total_score", 0),
                    "qwen_total": None, "deepseek_total": result.get("total_score", 0),
                    "divergence": 0, "need_human_review": True,
                    "review_reason": "Qwen评分失败，仅DeepSeek参考",
                    "dimensions": dims, "scoring_method": "deepseek_only",
                    "qwen_overall_comment": "",
                    "deepseek_overall_comment": result.get("overall_comment", ""),
                }
            else:
                aggregated = aggregate_scores(qwen_resp["result"], ds_resp["result"], track)

            print(f"    最终总分: {aggregated['total_score']} "
                  f"(Qwen: {aggregated.get('qwen_total','?')}, "
                  f"DeepSeek: {aggregated.get('deepseek_total','?')})", end="")
            if aggregated.get("need_human_review"):
                print(" [!]需复核", end="")
            print()

            success_count += 1
            all_results.append({
                "id": sub_id,
                "track_id": track,
                "label": label,
                "participant_name": name_str,
                "folder_name": entry.get("folder_name", ""),
                "text_chars": entry.get("text_chars", 0),
                "qwen_raw": qwen_resp.get("raw", "") if qw_ok else f"ERROR: {qwen_resp.get('error','')}",
                "deepseek_raw": ds_resp.get("raw", "") if ds_ok else f"ERROR: {ds_resp.get('error','')}",
                "qwen_result": qwen_resp.get("result") if qw_ok else None,
                "deepseek_result": ds_resp.get("result") if ds_ok else None,
                "aggregated": aggregated,
                "scored_at": datetime.now().isoformat(),
            })

        except Exception as e:
            print(f"    [ERROR] 异常: {e}")
            traceback.print_exc()
            fail_count += 1
            all_results.append({
                "id": sub_id, "track_id": track, "label": label,
                "participant_name": name_str,
                "error": str(e), "aggregated": None,
            })

    # Z-Score 校准
    print(f"\n[4/6] Z-Score校准消除双模型系统性偏差...")
    calibrate_all_scores(all_results)

    # 排名
    print(f"\n[5/6] 汇总排名...")
    valid_results = [r for r in all_results if r.get("aggregated")]
    ranked = rank_submissions(valid_results)
    ranked_entries = generate_ranked_entries(ranked)
    print(f"  {len(ranked_entries)} 份有效评分参与排名")

    # 统计
    need_review_count = sum(1 for r in ranked_entries if r["need_review"])
    disqualified_count = sum(1 for r in ranked_entries if r.get("disqualified"))
    scores = [r["total"] for r in ranked_entries if not r.get("disqualified")]
    distribution = {
        "90+ (卓越)": sum(1 for s in scores if s >= 90),
        "80-89 (优秀)": sum(1 for s in scores if 80 <= s < 90),
        "70-79 (良好)": sum(1 for s in scores if 70 <= s < 80),
        "60-69 (合格)": sum(1 for s in scores if 60 <= s < 70),
        "<60 (不合格)": sum(1 for s in scores if s < 60),
    }

    stats = {
        "total": len(entries),
        "success": success_count,
        "failed": fail_count,
        "need_review": need_review_count,
        "disqualified": disqualified_count,
        "track1": sum(1 for e in entries if e.get("track") == 1),
        "track2": sum(1 for e in entries if e.get("track") == 2),
        "track3": sum(1 for e in entries if e.get("track") == 3),
        "distribution": distribution,
    }

    # 输出
    print(f"\n[6/6] 保存输出文件...")

    # JSON
    with open(OUTPUT_JSON, "w", encoding="utf-8") as f:
        json.dump({
            "generated_at": datetime.now().isoformat(),
            "config": {
                "qwen_model": QWEN_MODEL,
                "deepseek_model": DEEPSEEK_MODEL,
                "temperature": TEMPERATURE,
                "divergence_threshold": DIVERGENCE_THRESH,
                "input_source": NAME_DIR,
            },
            "stats": stats,
            "rankings": ranked_entries,
            "all_results": all_results,
        }, f, ensure_ascii=False, indent=2)

    # CSV
    generate_csv(ranked_entries)

    # Markdown
    report_md = generate_markdown_report(ranked_entries, stats, all_results)
    with open(OUTPUT_REPORT, "w", encoding="utf-8") as f:
        f.write(report_md)

    # 终端输出
    print("\n" + "=" * 70)
    print("评分完成！")
    print("=" * 70)
    print(f"  成功: {success_count} / 失败: {fail_count} / 需复核: {need_review_count} / 一票否决: {disqualified_count}")
    print(f"  板块一(优选案例): {stats['track1']}份 | 板块二(使用反馈): {stats['track2']}份 | 板块三(模型对比): {stats['track3']}份")
    print(f"\n  分数分布:")
    for k, v in distribution.items():
        bar = "█" * v
        print(f"    {k}: {v} {bar}")

    print(f"\n  输出文件:")
    print(f"    JSON:  {OUTPUT_JSON}")
    print(f"    CSV:   {OUTPUT_CSV}")
    print(f"    报告:  {OUTPUT_REPORT}")

    # 排名表
    print(f"\n  --- 排名 ---")
    for r in ranked_entries:
        flag = " [!]" if r["need_review"] else ""
        dq = f" 🚫{r['disqualified']}" if r.get("disqualified") else ""
        name = r.get("participant_name", "")
        print(f"  {r['rank']:>2}. {name:<8s} [{r['track']}] → **{r['total']}** "
              f"(Q:{r['qwen_total']} D:{r['deepseek_total']}){flag}{dq}")


    print("\n" + "=" * 70)
    return 0

if __name__ == "__main__":
    sys.exit(main())
