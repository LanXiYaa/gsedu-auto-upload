#!/usr/bin/env python3
"""甘肃省综合素质评价系统（gaokao.gsedu.cn）AI 智能批量上传工具（分享版）。

功能亮点:
  1. 首次启动引导获取基础配置（Cookie / token / UserID / SchoolID / SystemID 等），
     询问是否保存到本地 user_profile.json（下次免重复输入，也可一键只更新 Cookie/Token）。
  2. 支持绑定任意 OpenAI 兼容格式大模型（OpenAI / DeepSeek / 硅基流动 / 通义 / Ollama 等）。
  3. 传入证明材料总文件夹与所需提交项（文本/文件/内置预设），自动分析每项活动的全部参数与对应照片。
  4. 自动检测并询问缺失的动态信息：班主任姓名、家长姓名、小区名称、班级、志愿服务信息等。
  5. 展示完整预览清单，确认后一键上传并提交公示。
  6. 内置「如何获取所有参数」图文式步骤教程（菜单选 h 查看）。

依赖:
  pip install requests
  （可选，用于直接读取 PDF/Excel/Word 清单文本：pip install pypdf openpyxl python-docx）

运行:
  python upload_zspj_ai.py
"""

from __future__ import annotations

import hashlib
import json
import mimetypes
import re
import sys
import time
import urllib.parse
from datetime import datetime
from pathlib import Path
from typing import Any

try:
    import requests
except ImportError:
    print("缺少依赖 requests，请先运行: pip install requests", file=sys.stderr)
    raise SystemExit(1)

BASE_URL = "https://gaokao.gsedu.cn"
PROFILE_PATH = Path("user_profile.json")
ALLOWED_EXTS = {".jpg", ".jpeg", ".png", ".pdf", ".doc", ".docx", ".xls", ".xlsx"}

# 已知分类 ID（思想品德下已抓包验证）
DEFAULT_ROOT_CATEGORY = "919118377110077442"  # 思想品德
DEFAULT_SUB_CATEGORY = "919118377143631872"
KNOWN_EVENT_CATEGORIES = {
    "党团活动": ("919118377110077442", "919118377143631872", "919119187080511488"),
    "社团活动": ("919118377110077442", "919118377143631872", "919119394446901248"),
}

TUTORIAL_TEXT = """
====================================================================
              如何获取所有参数（Chrome / Edge 浏览器教程）
====================================================================

一、获取账号基础参数（Cookie / token / UserID / SchoolID / SystemID）
  1. 用 Chrome 或 Edge 打开甘肃省综合素质评价系统并登录：
     https://gaokao.gsedu.cn/newsocial/index.html
  2. 按键盘 F12 打开开发者工具，切换到顶部的【Network（网络）】标签。
  3. 在 Filter（筛选）输入框里填入：saveEventRecord
     （建议勾选上方 Keep log / 保留日志）。
  4. 在网页上任意手动提交一次活动（或测试暂存一次），左侧列表会出现：
     saveEventRecord?t=...
  5. 点开这条请求，分别查看两个标签页：

     ▶【Headers（标头）】→ 往下拉到 Request Headers（请求标头）：
       - 复制 Cookie 冒号后面的【整串内容】
         （形如 JSESSIONID=xxxx; fid=xxxx; _uid=xxxx; uf=xxxx）

     ▶【Payload（载荷）】→ 点击 Request payload 旁的 View source：
       - 复制 "token": "..."          → 填入 token
       - 复制 "UserID": "..."         → 填入 UserID
       - 复制 "SchoolID": "..."       → 填入 SchoolID
       - 复制 "SystemID": "..."       → 填入 SystemID
       - （可选）核对 Grade、termID、termType、yearID、EducationStage

二、获取其他活动类型的 eventCategoryID（如志愿服务、劳动实践等）
  1. 在网页点开对应活动的「添加活动」表单。
  2. 看浏览器地址栏或同样抓一次 saveEventRecord 的 Payload：
     - "eventCategoryID": "..."      → 填入 eventCategoryID
     - "eventCategoryName": "..."    → 填入活动类型名称
     - eventFields 里 libraryID=2    → rootCategory（所属指标）
     - eventFields 里 libraryID=3    → category（所属分类）
  3. 目前脚本已内置：
     - 思想品德 → 党团活动：eventCategoryID = 919119187080511488
     - 思想品德 → 社团活动：eventCategoryID = 919119394446901248

三、获取大模型 API Key（OpenAI 兼容格式）
  常见可用平台（任选其一）：
    - OpenAI:   Base URL = https://api.openai.com/v1       Model = gpt-4o-mini
    - DeepSeek: Base URL = https://api.deepseek.com/v1     Model = deepseek-chat
    - 硅基流动: Base URL = https://api.siliconflow.cn/v1   Model = Qwen/Qwen2.5-7B-Instruct
    - 通义千问: Base URL = https://dashscope.aliyuncs.com/compatible-mode/v1
    - 本地 Ollama: Base URL = http://localhost:11434/v1    API Key 随便填

四、隐私与安全提醒
  - Cookie / token 等同于你的临时登录凭证，API Key 等同于你的调用额度。
  - 千万不要把保存了凭证的 user_profile.json 发给他人或上传到公开仓库！
  - Cookie 过期后重新按「一」复制一次，启动脚本选「仅更新 Cookie 与 Token」即可。
====================================================================
"""

SYSTEM_PROMPT = """你是一个严谨的综合素质评价活动整理助手。
你的任务是根据用户提供的【所需提交项描述】和【本地证明材料文件清单】，输出严格的 JSON 对象，格式如下：
{
  "tasks": [
    {
      "event_name": "完整活动名称",
      "date": "YYYY-MM-DD（日期必须补零；若不确定则填 \"\"）",
      "location": "地点（若表里写 XXX小区 / 高二（XX）班教室 / 志愿服务地点名称 等占位内容，保留占位词）",
      "count": 1,
      "total_time": 2,
      "organization": "认证机构",
      "certifier": "证明人字段原文（如 班主任姓名 / 家长姓名 / 志愿服务机构证明人姓名）",
      "root_category_id": "919118377110077442",
      "category_id": "919118377143631872",
      "event_category_id": "对应分类ID，已知党团活动=919119187080511488，社团活动=919119394446901248，未知则填 \"\"",
      "event_category_name": "活动类型名称（如 党团活动 / 社团活动 / 志愿服务 / 日常生活劳动）",
      "files": ["必须从提供的本地文件清单中逐字复制的完整路径，每项不超过用户指定的照片数量"],
      "needs_input": ["从以下标签中选择需要的补充信息：teacher_name, parent_name, community_name, class_name, volunteer_info"],
      "note": "如果有特定名单限制、疑似重复或信息缺失，简短说明"
    }
  ]
}
要求：
1. 只输出合法 JSON，不要包含 Markdown 代码块或多余文字。
2. files 数组中的路径必须与输入清单中的路径完全一致，严禁编造不存在的路径。
3. 严格按照用户要求排除不需要的项目；严格控制每项挑选的照片数量（优先按自然序号选 1,2,3...，运动会优先选带“运动会”的文件而非“星光夜”）。
4. date 统一为 YYYY-MM-DD。count 为整数，total_time 为数字。
5. 若某项活动在文件清单中找不到对应照片，files 设为空数组 [] 并在 note 中标注“未找到匹配照片”。
"""


def clean_input(raw: str) -> str:
    s = raw.strip()
    if len(s) >= 2 and s[0] == s[-1] and s[0] in ('"', "'"):
        s = s[1:-1].strip()
    return s


def prompt_required(label: str) -> str:
    while True:
        val = clean_input(input(f"{label}: "))
        if val:
            return val
        print("  此项为必填，请重新输入。")


def prompt_default(label: str, default: str) -> str:
    val = clean_input(input(f"{label} [默认: {default}]: "))
    return val if val else default


def prompt_int(label: str, default: int, minimum: int = 0) -> int:
    while True:
        raw = clean_input(input(f"{label} [默认: {default}]: "))
        if not raw:
            return default
        try:
            num = int(raw)
            if num >= minimum:
                return num
            print(f"  请输入不小于 {minimum} 的整数。")
        except ValueError:
            print("  请输入有效整数。")


def natural_sort_key(path: Path) -> list[Any]:
    parts = re.split(r"(\d+)", path.name)
    return [int(p) if p.isdigit() else p.lower() for p in parts]


def load_profile() -> dict[str, Any] | None:
    if not PROFILE_PATH.exists():
        return None
    try:
        return json.loads(PROFILE_PATH.read_text(encoding="utf-8"))
    except Exception as exc:
        print(f"[警告] 读取本地配置失败 ({exc})，将重新引导填写。")
        return None


def save_profile(profile: dict[str, Any]) -> None:
    PROFILE_PATH.write_text(
        json.dumps(profile, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(f"[已保存] 基础配置已保存到: {PROFILE_PATH.resolve()}")
    print("  [安全提醒] 该文件包含你的个人登录凭证与 API Key，请勿分享给他人！")


def setup_base_config(existing: dict[str, Any] | None = None) -> dict[str, Any]:
    print("\n=== 基础账号配置（不知道怎么找？返回主菜单输入 h 查看教程）===")
    old = existing or {}
    cookie = prompt_required("Cookie（请求头里的整串 Cookie）")
    token = prompt_required("token（Payload 里的 token）")
    user_id = prompt_default("UserID", old.get("user_id", "")) if old.get("user_id") else prompt_required("UserID（Payload 里的 UserID）")
    school_id = prompt_default("SchoolID", old.get("school_id", "")) if old.get("school_id") else prompt_required("SchoolID（Payload 里的 SchoolID）")
    system_id = prompt_default("SystemID", old.get("system_id", "")) if old.get("system_id") else prompt_required("SystemID（Payload 里的 SystemID）")

    print("\n--- 以下参数一般保持默认，直接回车即可 ---")
    region_id = prompt_default("RegionID", old.get("region_id", "620000"))
    grade = prompt_default("Grade / gradeID（年级代码）", old.get("grade", "1012025"))
    education_stage = prompt_default("EducationStage", old.get("education_stage", "1"))
    term_id = prompt_int("termID", int(old.get("term_id", 3)), minimum=1)
    term_type = prompt_int("termType", int(old.get("term_type", 1)), minimum=0)
    year_id = prompt_int("yearID", int(old.get("year_id", 102)), minimum=1)

    return {
        "cookie": cookie,
        "token": token,
        "user_id": user_id,
        "school_id": school_id,
        "system_id": system_id,
        "region_id": region_id,
        "grade": grade,
        "grade_id": grade,
        "branch_id": "",
        "education_stage": education_stage,
        "term_id": term_id,
        "term_type": term_type,
        "year_id": year_id,
        "defaults": old.get("defaults", {}),
        "llm": old.get("llm", {}),
    }


def setup_llm_config(existing_llm: dict[str, Any] | None = None) -> dict[str, Any]:
    old = existing_llm or {}
    print("\n=== 绑定大模型 API（OpenAI 兼容格式）===")
    print("示例：")
    print("  OpenAI:   https://api.openai.com/v1       | gpt-4o-mini")
    print("  DeepSeek: https://api.deepseek.com/v1     | deepseek-chat")
    print("  硅基流动: https://api.siliconflow.cn/v1   | Qwen/Qwen2.5-7B-Instruct")
    print("  （直接留空 API Key 可跳过）\n")

    default_url = old.get("base_url", "https://api.openai.com/v1")
    default_model = old.get("model", "gpt-4o-mini")
    base_url = prompt_default("API Base URL", default_url).rstrip("/")
    api_key = clean_input(input("API Key（留空表示暂不修改/跳过）: ")) or old.get("api_key", "")
    model = prompt_default("模型名称 (model)", default_model)

    if not api_key:
        print("  未设置 API Key，跳过大模型绑定。")
        return {}
    return {"base_url": base_url, "api_key": api_key, "model": model}


def read_document_text(path: Path) -> str:
    """尽量读取常见文本/表格/PDF/Word 文件内容。"""
    suffix = path.suffix.lower()
    if suffix in {".txt", ".md", ".csv", ".json"}:
        return path.read_text(encoding="utf-8", errors="ignore")
    if suffix == ".pdf":
        try:
            from pypdf import PdfReader  # type: ignore

            reader = PdfReader(str(path))
            return "\n".join(page.extract_text() or "" for page in reader.pages)
        except ImportError:
            raise RuntimeError("读取 PDF 需要安装可选依赖：pip install pypdf（或直接粘贴活动清单文本）")
    if suffix in {".xlsx", ".xlsm"}:
        try:
            import openpyxl  # type: ignore

            wb = openpyxl.load_workbook(str(path), data_only=True)
            lines = []
            for ws in wb.worksheets:
                lines.append(f"## 工作表: {ws.title}")
                for row in ws.iter_rows(values_only=True):
                    vals = [str(v).strip() for v in row if v is not None]
                    if vals:
                        lines.append(" | ".join(vals))
            return "\n".join(lines)
        except ImportError:
            raise RuntimeError("读取 Excel 需要安装可选依赖：pip install openpyxl（或另存为 CSV）")
    if suffix == ".docx":
        try:
            import docx  # type: ignore

            doc = docx.Document(str(path))
            lines = [p.text for p in doc.paragraphs if p.text.strip()]
            for table in doc.tables:
                for row in table.rows:
                    lines.append(" | ".join(c.text.strip() for c in row.cells))
            return "\n".join(lines)
        except ImportError:
            raise RuntimeError("读取 Word 需要安装可选依赖：pip install python-docx（或直接粘贴文本）")
    return path.read_text(encoding="utf-8", errors="ignore")


def scan_folder(root_dir: Path) -> tuple[list[Path], str]:
    """扫描目录下所有可用证明文件并生成紧凑的文本清单给大模型分析。"""
    files = [
        p for p in root_dir.rglob("*")
        if p.is_file() and p.suffix.lower() in ALLOWED_EXTS
    ]
    files.sort(key=lambda p: [natural_sort_key(Path(part)) for part in p.parts])
    grouped: dict[str, list[str]] = {}
    for f in files:
        rel_parent = str(f.parent.relative_to(root_dir)) if f.parent != root_dir else "."
        grouped.setdefault(rel_parent, []).append(str(f))

    lines = [f"根目录: {root_dir}（共 {len(files)} 个可用证明文件）"]
    for folder, paths in grouped.items():
        # 为避免 token 爆炸，每个子目录最多展示前 12 个文件
        shown = paths[:12]
        more = f" ...（另有 {len(paths) - 12} 个文件未列出）" if len(paths) > 12 else ""
        lines.append(f"\n[子目录] {folder}{more}")
        for p in shown:
            lines.append(f"  - {p}")
    return files, "\n".join(lines)


def extract_json_object(text: str) -> dict[str, Any]:
    s = text.strip()
    if s.startswith("```"):
        s = re.sub(r"^```(?:json)?\s*", "", s)
        s = re.sub(r"\s*```$", "", s)
    try:
        return json.loads(s)
    except json.JSONDecodeError:
        match = re.search(r"\{.*\}", s, re.S)
        if match:
            return json.loads(match.group(0))
        raise


def call_llm_analyze(
    llm_cfg: dict[str, Any],
    items_text: str,
    file_tree_text: str,
    max_photos: int,
    extra_instructions: str,
) -> list[dict[str, Any]]:
    url = f"{llm_cfg['base_url']}/chat/completions"
    user_prompt = (
        f"【每项活动最多上传照片数量】{max_photos} 张\n"
        f"【用户补充要求】{extra_instructions or '无'}\n\n"
        f"【所需提交项描述】\n{items_text}\n\n"
        f"【本地证明材料文件清单】\n{file_tree_text}\n\n"
        "请严格按照系统提示输出 JSON 对象。"
    )
    payload = {
        "model": llm_cfg["model"],
        "temperature": 0.1,
        "messages": [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": user_prompt},
        ],
    }
    headers = {
        "Authorization": f"Bearer {llm_cfg['api_key']}",
        "Content-Type": "application/json",
    }
    print(f"\n[AI 分析中] 正在调用 {llm_cfg['model']}，请稍候...")
    resp = requests.post(url, headers=headers, json=payload, timeout=120)
    if resp.status_code >= 400:
        raise RuntimeError(f"大模型接口错误 HTTP {resp.status_code}: {resp.text[:300]}")
    data = resp.json()
    content = data["choices"][0]["message"]["content"]
    parsed = extract_json_object(content)
    tasks = parsed.get("tasks")
    if not isinstance(tasks, list):
        raise RuntimeError("大模型返回的 JSON 缺少 tasks 数组。")
    return tasks


def fill_dynamic_placeholders(tasks: list[dict[str, Any]], profile: dict[str, Any]) -> None:
    """自动检测并询问班主任姓名、家长姓名、小区名称、班级、志愿服务信息等。"""
    defaults = profile.setdefault("defaults", {})

    need_teacher = any(
        "班主任" in str(t.get("certifier", "")) or "teacher_name" in (t.get("needs_input") or [])
        for t in tasks
    )
    need_parent = any(
        "家长" in str(t.get("certifier", "")) or "parent_name" in (t.get("needs_input") or [])
        for t in tasks
    )
    need_community = any(
        "小区" in str(t.get("location", "")) or "community_name" in (t.get("needs_input") or [])
        for t in tasks
    )
    need_class = any(
        "XX" in str(t.get("location", "")) or "class_name" in (t.get("needs_input") or [])
        for t in tasks
    )

    if any((need_teacher, need_parent, need_community, need_class)):
        print("\n=== 补充个人信息（用于替换表格中的占位文字）===")

    teacher_name = ""
    if need_teacher:
        teacher_name = prompt_default("班主任姓名（证明人）", defaults.get("teacher_name", ""))
        if not teacher_name:
            teacher_name = prompt_required("班主任姓名（证明人）")
        defaults["teacher_name"] = teacher_name

    parent_name = ""
    if need_parent:
        parent_name = prompt_default("家长姓名（家务劳动证明人）", defaults.get("parent_name", ""))
        defaults["parent_name"] = parent_name

    community_name = ""
    if need_community:
        community_name = prompt_default("小区名称（用于替换 XXX小区）", defaults.get("community_name", ""))
        defaults["community_name"] = community_name

    class_name = ""
    if need_class:
        class_name = prompt_default("班级（例如：高二（7）班）", defaults.get("class_name", ""))
        defaults["class_name"] = class_name

    for idx, t in enumerate(tasks, start=1):
        cert = str(t.get("certifier") or "").strip()
        loc = str(t.get("location") or "").strip()

        if teacher_name and ("班主任" in cert or not cert):
            t["certifier"] = teacher_name
        if parent_name and "家长" in cert:
            t["certifier"] = parent_name
        if community_name and "小区" in loc:
            t["location"] = loc.replace("XXX小区", community_name).replace("xxx小区", community_name)
        if class_name and ("XX" in loc or "xx" in loc):
            t["location"] = re.sub(r"高[一二三][（(]\s*[Xx]+\s*[)）]班", class_name, loc)

        # 校外志愿服务等逐项缺失信息补充
        if "volunteer_info" in (t.get("needs_input") or []) or "志愿服务具体" in str(t.get("date", "")):
            print(f"\n[需补充] 第 {idx} 条: {t.get('event_name')}")
            if not re.match(r"^\d{4}-\d{2}-\d{2}$", str(t.get("date", ""))):
                t["date"] = prompt_required("  志愿服务日期（YYYY-MM-DD）")
            if "志愿服务地点" in str(t.get("location", "")):
                t["location"] = prompt_required("  志愿服务地点名称")
            if "志愿服务机构" in str(t.get("organization", "")):
                t["organization"] = prompt_required("  志愿服务机构名称")
            if "志愿服务" in str(t.get("certifier", "")):
                t["certifier"] = prompt_required("  志愿服务证明人姓名")

        # 补齐已知分类 ID
        cat_name = str(t.get("event_category_name") or "").strip()
        if cat_name in KNOWN_EVENT_CATEGORIES:
            root_id, sub_id, ev_id = KNOWN_EVENT_CATEGORIES[cat_name]
            t["root_category_id"] = t.get("root_category_id") or root_id
            t["category_id"] = t.get("category_id") or sub_id
            t["event_category_id"] = t.get("event_category_id") or ev_id
        else:
            t["root_category_id"] = t.get("root_category_id") or DEFAULT_ROOT_CATEGORY
            t["category_id"] = t.get("category_id") or DEFAULT_SUB_CATEGORY
            if not t.get("event_category_id"):
                print(f"\n[需补充] 第 {idx} 条「{cat_name or t.get('event_name')}」缺少 eventCategoryID（可输入 h 查看教程）")
                t["event_category_id"] = prompt_required("  eventCategoryID")


def verify_task_files(tasks: list[dict[str, Any]], valid_files: set[str]) -> None:
    """校验 AI 选出的文件路径均真实存在，并检测重复图片。"""
    for idx, t in enumerate(tasks, start=1):
        raw_files = t.get("files") or []
        verified: list[str] = []
        seen_md5: dict[str, str] = {}
        for f in raw_files:
            p = Path(f)
            if str(p) not in valid_files and not p.exists():
                print(f"  [警告] 第 {idx} 条AI返回了不存在的路径，已忽略: {f}")
                continue
            digest = hashlib.md5(p.read_bytes()).hexdigest()
            if digest in seen_md5:
                print(f"  [提示] 第 {idx} 条中 {p.name} 与 {seen_md5[digest]} 内容完全相同。")
            else:
                seen_md5[digest] = p.name
            verified.append(str(p))
        t["files"] = verified


def guess_content_type(file_path: Path) -> str:
    content_type, _ = mimetypes.guess_type(str(file_path))
    return content_type or "application/octet-stream"


def upload_proof_file(
    session: requests.Session,
    cfg: dict[str, Any],
    file_path: Path,
    dry_run: bool = False,
) -> dict[str, Any]:
    ts_ms = int(time.time() * 1000)
    today = datetime.now().strftime("%Y/%m/%d")
    school_id = cfg["school_id"]
    user_id = cfg["user_id"]

    rel_path = (
        f"/s3/hqjl-nzy/forever/public/{today}"
        f"/socialserv/{school_id}/{user_id}/event/{ts_ms}/{file_path.name}"
    )
    put_url = (
        f"{BASE_URL}/s3/hqjl-nzy/forever/public/{today}"
        f"/socialserv/{school_id}/{user_id}/event/{ts_ms}/{urllib.parse.quote(file_path.name)}"
    )
    content_type = guess_content_type(file_path)

    if dry_run:
        print(f"  [DRY-RUN] PUT {put_url} ({content_type}, {file_path.stat().st_size} bytes)")
        return {"fileUrl": rel_path, "uploadType": 3}

    resp = session.put(
        put_url,
        data=file_path.read_bytes(),
        headers={"Content-Type": content_type},
        timeout=60,
    )
    resp.raise_for_status()
    print(f"  [OK] 上传文件: {file_path.name} -> HTTP {resp.status_code}")
    return {"fileUrl": rel_path, "uploadType": 3}


def build_payload(
    cfg: dict[str, Any],
    task: dict[str, Any],
    uploaded_files: list[dict[str, Any]],
) -> dict[str, Any]:
    return {
        "termID": cfg["term_id"],
        "termType": cfg["term_type"],
        "yearID": cfg["year_id"],
        "UserID": cfg["user_id"],
        "RegionID": cfg["region_id"],
        "branchID": cfg.get("branch_id", ""),
        "SchoolID": cfg["school_id"],
        "Grade": cfg["grade"],
        "gradeID": cfg["grade_id"],
        "SystemID": cfg["system_id"],
        "token": cfg["token"],
        "EducationStage": cfg["education_stage"],
        "eventFields": [
            {"libraryID": 1, "libraryName": "活动名称", "info": "eventName", "value": task["event_name"]},
            {"libraryID": 2, "libraryName": "所属指标", "info": "rootCategory", "value": task["root_category_id"]},
            {"libraryID": 3, "libraryName": "所属分类", "info": "category", "value": task["category_id"]},
            {"libraryID": 4, "libraryName": "地点", "info": None, "value": task["location"]},
            {"libraryID": 6, "libraryName": "次数", "info": None, "value": task["count"]},
            {"libraryID": 7, "libraryName": "累计时长（小时）", "info": "totalTime", "value": task["total_time"]},
            {"libraryID": 8, "libraryName": "证明人", "info": None, "value": task["certifier"]},
            {"libraryID": 10, "libraryName": "认证机构", "info": None, "value": task["organization"]},
            {"libraryID": 11, "libraryName": "学科", "info": "subject", "value": 12},
            {"libraryID": 13, "libraryName": "课题学分", "info": "credit", "value": None},
            {"libraryID": 27, "libraryName": "活动时间", "info": None, "value": task["date"]},
            {"libraryID": 32, "libraryName": "相关证明", "info": "file", "value": uploaded_files},
        ],
        "deleteDocID": [],
        "docTemporaryIDs": [],
        "eventHolderType": 2,
        "eventCategoryID": task["event_category_id"],
        "eventCategoryName": task["event_category_name"],
        "eventHolderID": None,
        "termArchiveSelected": 1,
        "targetUserID": cfg["user_id"],
        "actionState": 1,
    }


def save_event_record(
    session: requests.Session,
    cfg: dict[str, Any],
    payload: dict[str, Any],
    dry_run: bool = False,
) -> dict[str, Any]:
    ts_ms = int(time.time() * 1000)
    url = (
        f"{BASE_URL}/socialserv/srest/social/{cfg['region_id']}/{cfg['school_id']}"
        f"/student/event/saveEventRecord?t={ts_ms}"
    )
    if dry_run:
        print(f"  [DRY-RUN] POST {url}")
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return {"code": 0, "status": "dry-run", "result": {}}

    resp = session.post(url, json=payload, timeout=30)
    resp.raise_for_status()
    data = resp.json()
    if data.get("code") != 0 or data.get("status") != "success":
        raise RuntimeError(f"保存失败，接口返回: {json.dumps(data, ensure_ascii=False)}")
    return data


def print_tasks_preview(tasks: list[dict[str, Any]]) -> None:
    print("\n==================== 待上传清单预览 ====================")
    for idx, t in enumerate(tasks, start=1):
        files = t.get("files") or []
        names = ", ".join(Path(f).name for f in files) if files else "无（提交前请注意）"
        note = f"\n     备注: {t['note']}" if t.get("note") else ""
        print(
            f"  {idx:2d}. [{t.get('event_category_name')}] {t.get('event_name')}\n"
            f"      时间:{t.get('date')} | 地点:{t.get('location')} | "
            f"次数:{t.get('count')} | 时长:{t.get('total_time')}h\n"
            f"      证明人:{t.get('certifier')} | 机构:{t.get('organization')}\n"
            f"      附件({len(files)}): {names}{note}"
        )
    print("========================================================")


def collect_items_text() -> str:
    print("\n=== 提供所需提交项清单 ===")
    print("  1. 拖入/输入清单文件路径（支持 .txt / .md / .csv / .pdf / .xlsx / .docx）")
    print("  2. 直接在终端粘贴多行活动文字（以单独一行 END 结束）")
    mode = prompt_default("请选择", "1")
    if mode == "1":
        while True:
            raw = clean_input(input("清单文件路径: "))
            p = Path(raw)
            if p.is_file():
                try:
                    text = read_document_text(p)
                    print(f"  [OK] 已读取 {len(text)} 字符。")
                    return text
                except Exception as exc:
                    print(f"  [读取失败] {exc}")
                    return ""
            print("  文件不存在，请重试。")
    else:
        print("请粘贴活动清单文字，输入完成换行后输入 END 回车：")
        lines = []
        while True:
            line = input()
            if line.strip() == "END":
                break
            lines.append(line)
        return "\n".join(lines)


def run_upload(cfg: dict[str, Any], tasks: list[dict[str, Any]], dry_run: bool) -> int:
    session = requests.Session()
    session.headers.update(
        {
            "Cookie": cfg["cookie"],
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36"
            ),
            "Referer": f"{BASE_URL}/newsocial/index.html",
        }
    )

    success_count = 0
    for idx, task in enumerate(tasks, start=1):
        print(f"\n[{idx}/{len(tasks)}] 处理: {task['event_name']}")
        try:
            uploaded_files = []
            for raw_path in task.get("files", []):
                info = upload_proof_file(session, cfg, Path(raw_path), dry_run=dry_run)
                uploaded_files.append(info)
                if not dry_run:
                    time.sleep(0.3)

            payload = build_payload(cfg, task, uploaded_files)
            result = save_event_record(session, cfg, payload, dry_run=dry_run)
            holder_id = (result.get("result") or {}).get("eventHolderID")
            print(f"  [SUCCESS] status={result.get('status')}, eventHolderID={holder_id}")
            success_count += 1
        except Exception as exc:
            print(f"  [ERROR] {exc}", file=sys.stderr)

        if idx < len(tasks) and not dry_run:
            time.sleep(1.5)

    print(f"\n完成：成功 {success_count}/{len(tasks)} 条。")
    return 0 if success_count == len(tasks) else 2


def main() -> int:
    print("========================================================")
    print("    综合素质评价 AI 智能批量上传工具（OpenAI 兼容版）")
    print("========================================================")

    while True:
        profile = load_profile()
        if profile:
            print(f"\n检测到本地配置: {PROFILE_PATH.resolve()}")
            print(f"  UserID: {profile.get('user_id')} | SchoolID: {profile.get('school_id')}")
            llm_info = profile.get("llm") or {}
            print(f"  大模型: {llm_info.get('model') or '未绑定'}")
        else:
            print("\n尚未检测到本地配置文件（首次使用）。")

        print("\n主菜单:")
        print("  1. 开始 AI 智能分析并上传活动")
        print("  2. 配置 / 更新账号基础数据（含 Cookie / Token）")
        print("  3. 绑定 / 更换大模型 API Key（OpenAI 格式）")
        print("  h. 查看「如何获取所有参数」详细教程")
        print("  q. 退出")
        choice = clean_input(input("请选择: ")).lower()

        if choice == "q":
            return 0
        if choice == "h":
            print(TUTORIAL_TEXT)
            continue
        if choice == "2":
            if profile:
                sub = prompt_default("[1] 仅更新 Cookie 和 Token  [2] 重新填写全部基础数据", "1")
                if sub == "1":
                    profile["cookie"] = prompt_required("新的 Cookie")
                    profile["token"] = prompt_required("新的 token")
                else:
                    profile = setup_base_config(profile)
            else:
                profile = setup_base_config()
            if clean_input(input("\n是否保存到本地 user_profile.json？(y/N): ")).lower() in ("y", "yes"):
                save_profile(profile)
            continue
        if choice == "3":
            if not profile:
                profile = setup_base_config()
            llm = setup_llm_config(profile.get("llm"))
            if llm:
                profile["llm"] = llm
                if clean_input(input("\n是否同时保存到本地 user_profile.json？(y/N): ")).lower() in ("y", "yes"):
                    save_profile(profile)
            continue
        if choice != "1":
            print("无效选项。")
            continue

        # 进入主流程：确保基础配置和大模型已就绪
        changed = False
        if not profile:
            profile = setup_base_config()
            changed = True
        if not (profile.get("llm") or {}).get("api_key"):
            llm = setup_llm_config()
            if not llm:
                print("需要绑定大模型 API Key 才能执行自动分析。")
                continue
            profile["llm"] = llm
            changed = True
        if changed:
            if clean_input(input("\n是否将这些配置保存到本地 user_profile.json，下次免输入？(y/N): ")).lower() in ("y", "yes"):
                save_profile(profile)

        # 扫描证明材料文件夹
        print("\n=== 上传证明材料文件夹 ===")
        while True:
            dir_raw = clean_input(input("请拖入/输入证明材料总文件夹路径: "))
            root_dir = Path(dir_raw)
            if root_dir.is_dir():
                break
            print("  路径不存在或不是文件夹，请重试。")

        all_files, file_tree = scan_folder(root_dir)
        valid_file_set = {str(p) for p in all_files}
        print(f"  [OK] 共扫描到 {len(all_files)} 个可用证明文件。")

        items_text = collect_items_text()
        if not items_text.strip():
            print("清单内容为空，返回主菜单。")
            continue

        max_photos = prompt_int("每项活动最多上传几张照片", 2, minimum=1)
        extra_req = clean_input(input("补充要求（例如：只上传党团活动，排除开学典礼和学生干部大会；无则回车）: "))

        try:
            tasks = call_llm_analyze(profile["llm"], items_text, file_tree, max_photos, extra_req)
        except Exception as exc:
            print(f"[AI 分析失败] {exc}", file=sys.stderr)
            continue

        if not tasks:
            print("大模型未解析出任何待上传任务。")
            continue

        verify_task_files(tasks, valid_file_set)
        fill_dynamic_placeholders(tasks, profile)

        # 确认循环（支持排除编号、导出 JSON、Dry-run、一键上传）
        while tasks:
            print_tasks_preview(tasks)
            act = clean_input(
                input("操作: [y]一键上传并提交公示  [e]排除部分编号  [s]导出分析结果JSON  [d]仅预览请求体  [n]取消: ")
            ).lower()
            if act == "e":
                raw_exc = clean_input(input("输入要排除的编号（英文逗号分隔，例如 1,3）: "))
                drop = {
                    int(x.strip()) for x in raw_exc.replace("，", ",").split(",") if x.strip().isdigit()
                }
                tasks = [t for i, t in enumerate(tasks, start=1) if i not in drop]
                continue
            if act == "s":
                out_path = Path(prompt_default("导出文件名", "ai_tasks.json"))
                out_path.write_text(json.dumps(tasks, ensure_ascii=False, indent=2), encoding="utf-8")
                print(f"  [已导出] {out_path.resolve()}")
                continue
            if act in ("d", "dry", "dry-run"):
                run_upload(profile, tasks, dry_run=True)
                continue
            if act in ("y", "yes"):
                run_upload(profile, tasks, dry_run=False)
                # 如保存过配置文件，顺便把最新填写的默认姓名/小区更新进去
                if PROFILE_PATH.exists():
                    save_profile(profile)
                break
            print("已取消。")
            break


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        print("\n已手动中断。")
        raise SystemExit(130)
