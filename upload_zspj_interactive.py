#!/usr/bin/env python3
"""甘肃省综合素质评价系统（gaokao.gsedu.cn）交互式批量上传脚本（分享版）。

特点:
  - 无需预先编辑 JSON 配置文件，启动后按提示手动输入参数即可。
  - 支持直接把文件夹拖入终端窗口输入路径。
  - 不包含任何个人账号、Cookie、Token 或教师姓名，可放心分享。
  - 上传前会完整展示待提交清单并要求二次确认。

依赖安装:
  pip install requests

运行:
  python upload_zspj_interactive.py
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
IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".pdf", ".doc", ".docx", ".xls", ".xlsx"}

# 内置分类 ID（来自兰州二中 2026-2027 第一学期页面）
ROOT_CATEGORY_IDEOLOGY = "919118377110077442"  # 思想品德
SUB_CATEGORY_DEFAULT = "919118377143631872"

PRESET_CATEGORIES: dict[str, dict[str, Any]] = {
    "1": {
        "label": "党团活动",
        "event_category_id": "919119187080511488",
        "event_category_name": "党团活动",
        "default_photos": 2,
        "items": [
            {
                "event_name": "兰州市第二中学2026-2027学年第一学期高一高二学生教育大会",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "date": "2026-08-24",
                "keywords": ["教育大会", "启航新征程"],
            },
            {
                "event_name": "乘风越山海 逐梦启新程——兰州市第二中学2026-2027学年第一学期开学典礼",
                "location": "兰州二中雁滩分校体育馆",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "date": "2026-08-25",
                "keywords": ["开学典礼", "乘风越山海"],
            },
            {
                "event_name": "兰州市第二中学2026-2027学年度第一学期升旗仪式",
                "location": "兰州二中雁滩分校操场",
                "count": 20,
                "total_time": 5,
                "organization": "兰州二中学生发展中心",
                "date": "2026-12-31",
                "keywords": ["升旗仪式"],
            },
            {
                "event_name": "铭记九一八 吾辈当自强——兰州市第二中学开展“九一八”事变爱国主义教育暨应急疏散演练活动",
                "location": "兰州二中雁滩分校操场",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生保障中心",
                "date": "2026-09-18",
                "keywords": ["九一八", "爱国主义"],
            },
            {
                "event_name": "赓续长征精神 跑好青春赛道——兰州市第二中学第六十一届田径运动会",
                "location": "兰州二中雁滩分校操场",
                "count": 1,
                "total_time": 18,
                "organization": "兰州二中学生发展中心",
                "date": "2026-09-28",
                "keywords": ["运动会", "田径"],
                "prefer_prefix": "运动会",
            },
            {
                "event_name": "礼敬至圣 赓续文脉——兰州市第二中学举行至圣先师孔子诞辰2577周年典礼",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "date": "2026-09-28",
                "keywords": ["孔子", "祭孔", "礼敬至圣"],
            },
            {
                "event_name": "专家引领 智启未来——北京交通大学周航教授“智能信息处理”专题讲座",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "date": "2026-09-28",
                "keywords": ["周航", "智能信息处理"],
            },
            {
                "event_name": "溯千年记录文明 赴今朝AI星河——兰州市第二中学博学讲堂科普专题讲座",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "date": "2026-10-11",
                "keywords": ["博学讲堂", "AI星河", "科普"],
            },
            {
                "event_name": "全民消防 生命至上——兰州市第二中学开展“11·9”消防疏散应急演练",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生保障中心",
                "date": "2026-11-09",
                "keywords": ["消防", "11·9"],
            },
            {
                "event_name": "兰州市第二中学2026-2027学年度第一学期学生干部大会",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "date": "2026-09-17",
                "keywords": ["学生干部"],
                "note": "仅限学生干部名单内成员",
            },
            {
                "event_name": "奋楫扬帆逐光行 赓续韶华启新章——兰州市第二中学2026—2027学年第一学期“大成杯”校长奖颁奖典礼",
                "location": "兰州二中雁滩分校操场",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "date": "2026-11-19",
                "keywords": ["校长奖", "大成杯"],
            },
            {
                "event_name": "音为心声 美育同行——兰州市第二中学红色音乐情景展演",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "date": "2026-11-13",
                "keywords": ["红色音乐", "美育"],
            },
        ],
    },
    "2": {
        "label": "社团活动",
        "event_category_id": "919119394446901248",
        "event_category_name": "社团活动",
        "default_photos": 3,
        "items": [
            {
                "event_name": "青春集结 梦想启航——兰州市第二中学2026年秋季社团招新活动",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "date": "2026-09-03",
                "keywords": ["社团招新", "青春集结"],
            },
            {
                "event_name": "辩以明志 论而果行——兰州市第二中学第三届“志果杯”辩论赛",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "date": "2026-12-10",
                "keywords": ["辩论赛", "志果杯"],
            },
        ],
    },
}


def clean_input(raw: str) -> str:
    """去除首尾空白和拖入终端时自动加上的引号。"""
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


def prompt_float_or_int(label: str, default: int | float) -> int | float:
    while True:
        raw = clean_input(input(f"{label} [默认: {default}]: "))
        if not raw:
            return default
        try:
            val = float(raw)
            return int(val) if val.is_integer() else val
        except ValueError:
            print("  请输入有效数字。")


def natural_sort_key(path: Path) -> list[Any]:
    parts = re.split(r"(\d+)", path.name)
    return [int(p) if p.isdigit() else p.lower() for p in parts]


def pick_photos(folder: Path, limit: int, prefer_prefix: str | None = None) -> list[Path]:
    """从文件夹按自然序号选取前 limit 张证明文件。"""
    files = [
        p for p in folder.iterdir()
        if p.is_file() and p.suffix.lower() in IMAGE_EXTS
    ]
    if prefer_prefix:
        preferred = [p for p in files if p.name.startswith(prefer_prefix)]
        if preferred:
            files = preferred
    files.sort(key=natural_sort_key)
    selected = files[:limit]

    # 检测重复文件（MD5 相同）并提醒
    seen: dict[str, str] = {}
    for p in selected:
        digest = hashlib.md5(p.read_bytes()).hexdigest()
        if digest in seen:
            print(f"  [提示] {p.name} 与 {seen[digest]} 内容完全相同，请确认是否需要替换。")
        else:
            seen[digest] = p.name
    return selected


def match_subfolder(root_dir: Path, keywords: list[str]) -> Path | None:
    if not root_dir.is_dir():
        return None
    for sub in sorted(root_dir.iterdir(), key=natural_sort_key):
        if not sub.is_dir():
            continue
        if any(kw in sub.name for kw in keywords):
            return sub
    return None


def collect_account_config() -> dict[str, Any]:
    print("=== 第 1 步：输入账号登录信息（可从浏览器 F12 -> Network -> saveEventRecord 获取）===")
    print("提示：请勿把你的 Cookie / Token 发给他人。\n")
    cookie = prompt_required("Cookie（请求头里的整串 Cookie）")
    token = prompt_required("token（Payload 里的 token）")
    user_id = prompt_required("UserID（Payload 里的 UserID）")
    school_id = prompt_required("SchoolID（Payload 里的 SchoolID）")
    system_id = prompt_required("SystemID（Payload 里的 SystemID）")
    certifier = prompt_required("证明人 / 班主任姓名")

    print("\n--- 以下参数一般保持默认，直接回车即可 ---")
    region_id = prompt_default("RegionID", "620000")
    grade = prompt_default("Grade / gradeID（年级代码）", "1012025")
    education_stage = prompt_default("EducationStage", "1")
    term_id = prompt_int("termID", 3, minimum=1)
    term_type = prompt_int("termType", 1, minimum=0)
    year_id = prompt_int("yearID", 102, minimum=1)

    return {
        "cookie": cookie,
        "token": token,
        "user_id": user_id,
        "school_id": school_id,
        "system_id": system_id,
        "certifier": certifier,
        "region_id": region_id,
        "grade": grade,
        "grade_id": grade,
        "branch_id": "",
        "education_stage": education_stage,
        "term_id": term_id,
        "term_type": term_type,
        "year_id": year_id,
    }


def collect_preset_tasks(preset: dict[str, Any], certifier: str) -> list[dict[str, Any]]:
    items = preset["items"]
    print(f"\n=== 第 2 步：选择要上传的「{preset['label']}」===")
    for idx, item in enumerate(items, start=1):
        note = f"  [{item['note']}]" if item.get("note") else ""
        print(
            f"  {idx:2d}. {item['event_name']} ({item['date']} | "
            f"时长:{item['total_time']}h | 次数:{item['count']}){note}"
        )

    exclude_raw = clean_input(
        input("\n请输入要【排除】的编号（英文逗号分隔，例如 1,2,10；不排除直接回车）: ")
    )
    excluded: set[int] = set()
    if exclude_raw:
        for part in exclude_raw.replace("，", ",").split(","):
            part = part.strip()
            if part.isdigit():
                excluded.add(int(part))

    selected_items = [item for idx, item in enumerate(items, start=1) if idx not in excluded]
    if not selected_items:
        print("没有选中任何活动。")
        return []

    photo_limit = prompt_int("每项活动上传前几张照片", preset["default_photos"], minimum=1)
    root_raw = clean_input(
        input(f"请输入「{preset['label']}」照片总文件夹路径（可直接拖入窗口；留空则逐项输入）: ")
    )
    root_dir = Path(root_raw) if root_raw else None

    tasks: list[dict[str, Any]] = []
    for idx, item in enumerate(selected_items, start=1):
        print(f"\n[{idx}/{len(selected_items)}] {item['event_name']}")
        folder = match_subfolder(root_dir, item.get("keywords", [])) if root_dir else None
        if folder:
            print(f"  已自动匹配目录: {folder.name}")
        else:
            while True:
                sub_raw = clean_input(input("  未自动匹配，请拖入/输入该活动的照片文件夹路径（输入 skip 跳过）: "))
                if sub_raw.lower() == "skip":
                    break
                candidate = Path(sub_raw)
                if candidate.is_dir():
                    folder = candidate
                    break
                print("  路径不存在或不是文件夹，请重试。")

        if not folder:
            print("  已跳过此项。")
            continue

        photos = pick_photos(folder, photo_limit, prefer_prefix=item.get("prefer_prefix"))
        if not photos:
            print(f"  [警告] 目录中没有可用证明文件: {folder}")
        else:
            print(f"  已选取 {len(photos)} 个文件: {', '.join(p.name for p in photos)}")

        tasks.append(
            {
                "event_name": item["event_name"],
                "location": item["location"],
                "count": item["count"],
                "total_time": item["total_time"],
                "certifier": certifier,
                "organization": item["organization"],
                "date": item["date"],
                "root_category_id": ROOT_CATEGORY_IDEOLOGY,
                "category_id": SUB_CATEGORY_DEFAULT,
                "event_category_id": preset["event_category_id"],
                "event_category_name": preset["event_category_name"],
                "files": photos,
            }
        )
    return tasks


def collect_custom_tasks(certifier: str) -> list[dict[str, Any]]:
    print("\n=== 第 2 步：手动添加自定义活动 ===")
    root_cat = prompt_default("rootCategory（所属指标 ID，思想品德默认不变）", ROOT_CATEGORY_IDEOLOGY)
    sub_cat = prompt_default("category（所属分类 ID）", SUB_CATEGORY_DEFAULT)
    event_cat_id = prompt_required("eventCategoryID（活动类型 ID）")
    event_cat_name = prompt_required("eventCategoryName（活动类型名称，如 党团活动/社团活动）")
    photo_limit = prompt_int("每项活动默认选取前几张照片", 2, minimum=1)

    tasks: list[dict[str, Any]] = []
    while True:
        print(f"\n--- 添加第 {len(tasks) + 1} 条活动 ---")
        name = prompt_required("活动名称")
        date = prompt_required("活动时间（YYYY-MM-DD）")
        location = prompt_required("地点")
        count = prompt_int("次数", 1, minimum=1)
        total_time = prompt_float_or_int("累计时长（小时）", 2)
        org = prompt_default("认证机构", "兰州二中学生发展中心")
        item_certifier = prompt_default("证明人姓名", certifier)

        while True:
            folder_raw = clean_input(input("照片文件夹路径（可直接拖入窗口）: "))
            folder = Path(folder_raw)
            if folder.is_dir():
                break
            print("  路径不存在或不是文件夹，请重试。")
        photos = pick_photos(folder, photo_limit)
        print(f"  已选取 {len(photos)} 个文件: {', '.join(p.name for p in photos)}")

        tasks.append(
            {
                "event_name": name,
                "location": location,
                "count": count,
                "total_time": total_time,
                "certifier": item_certifier,
                "organization": org,
                "date": date,
                "root_category_id": root_cat,
                "category_id": sub_cat,
                "event_category_id": event_cat_id,
                "event_category_name": event_cat_name,
                "files": photos,
            }
        )
        more = clean_input(input("\n是否继续添加下一条？(y/N): ")).lower()
        if more not in ("y", "yes"):
            break
    return tasks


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
        "branchID": cfg["branch_id"],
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


def main() -> int:
    print("========================================")
    print("  综合素质评价活动 交互式批量上传工具")
    print("========================================\n")

    cfg = collect_account_config()

    print("\n请选择要上传的活动类型:")
    print("  1. 党团活动（内置 12 项，可按编号排除已传项）")
    print("  2. 社团活动（内置 2 项，可按编号排除已传项）")
    print("  3. 手动添加自定义活动")
    choice = prompt_default("请输入选项编号", "1")

    if choice in PRESET_CATEGORIES:
        tasks = collect_preset_tasks(PRESET_CATEGORIES[choice], cfg["certifier"])
    elif choice == "3":
        tasks = collect_custom_tasks(cfg["certifier"])
    else:
        print("无效选项，已退出。")
        return 1

    if not tasks:
        print("没有可上传的任务，已退出。")
        return 0

    print("\n=== 第 3 步：核对待上传清单 ===")
    for idx, t in enumerate(tasks, start=1):
        names = ", ".join(p.name for p in t["files"]) if t["files"] else "无"
        print(
            f"  {idx}. [{t['event_category_name']}] {t['event_name']}\n"
            f"     时间:{t['date']} | 地点:{t['location']} | 次数:{t['count']} | "
            f"时长:{t['total_time']}h | 证明人:{t['certifier']} | 机构:{t['organization']}\n"
            f"     附件({len(t['files'])}): {names}"
        )

    action = clean_input(
        input("\n请选择操作: [y]正式上传并提交公示  [d]仅预览请求体不上传  [n]取消: ")
    ).lower()
    if action in ("d", "dry", "dry-run"):
        dry_run = True
    elif action in ("y", "yes"):
        dry_run = False
    else:
        print("已取消。")
        return 0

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
            for path in task["files"]:
                info = upload_proof_file(session, cfg, path, dry_run=dry_run)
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


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        print("\n已手动中断。")
        raise SystemExit(130)
