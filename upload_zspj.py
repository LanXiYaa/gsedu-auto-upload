#!/usr/bin/env python3
"""甘肃省综合素质评价系统（gaokao.gsedu.cn）批量自动上传脚本。

使用前请先复制:
  config.example.json -> config.json  (填入你自己的登录 Cookie 与账号参数)
  tasks.example.json  -> tasks.json   (填入要上传的活动记录和本地证明文件路径)

运行:
  python upload_zspj.py --dry-run   # 仅预览请求体，不实际上传
  python upload_zspj.py             # 正式上传
"""

from __future__ import annotations

import argparse
import json
import mimetypes
import sys
import time
import urllib.parse
from datetime import datetime
from pathlib import Path
from typing import Any

import requests

BASE_URL = "https://gaokao.gsedu.cn"


def load_json(path: Path) -> Any:
    if not path.exists():
        raise FileNotFoundError(f"找不到文件: {path}（请先从 .example.json 复制并填写）")
    return json.loads(path.read_text(encoding="utf-8"))


def guess_content_type(file_path: Path) -> str:
    content_type, _ = mimetypes.guess_type(str(file_path))
    return content_type or "application/octet-stream"


def upload_proof_file(
    session: requests.Session,
    cfg: dict[str, Any],
    file_path: Path,
    dry_run: bool = False,
) -> dict[str, Any]:
    """第 1 步：将本地证明文件 PUT 到对象存储，返回 eventFields 所需的对象。"""
    if not file_path.exists():
        raise FileNotFoundError(f"证明文件不存在: {file_path}")

    ts_ms = int(time.time() * 1000)
    today = datetime.now().strftime("%Y/%m/%d")
    school_id = cfg["school_id"]
    user_id = cfg["user_id"]

    # JSON 中保留原始文件名（相对路径），PUT 请求 URL 中对文件名做 URL 编码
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
    """构造 saveEventRecord 的完整 JSON 请求体。"""
    defaults = cfg.get("defaults", {})

    def pick(key: str, fallback: Any = None) -> Any:
        if key in task:
            return task[key]
        if key in defaults:
            return defaults[key]
        return fallback

    return {
        "termID": cfg["term_id"],
        "termType": cfg["term_type"],
        "yearID": cfg["year_id"],
        "UserID": cfg["user_id"],
        "RegionID": cfg.get("region_id", "620000"),
        "branchID": cfg.get("branch_id", ""),
        "SchoolID": cfg["school_id"],
        "Grade": cfg["grade"],
        "gradeID": cfg["grade_id"],
        "SystemID": cfg["system_id"],
        "token": cfg["token"],
        "EducationStage": cfg.get("education_stage", "1"),
        "eventFields": [
            {
                "libraryID": 1,
                "libraryName": "活动名称",
                "info": "eventName",
                "value": task["event_name"],
            },
            {
                "libraryID": 2,
                "libraryName": "所属指标",
                "info": "rootCategory",
                "value": pick("root_category_id"),
            },
            {
                "libraryID": 3,
                "libraryName": "所属分类",
                "info": "category",
                "value": pick("category_id"),
            },
            {
                "libraryID": 4,
                "libraryName": "地点",
                "info": None,
                "value": task["location"],
            },
            {
                "libraryID": 6,
                "libraryName": "次数",
                "info": None,
                "value": task.get("count", 1),
            },
            {
                "libraryID": 7,
                "libraryName": "累计时长（小时） ",  # 保留原抓包中的末尾空格
                "info": "totalTime",
                "value": task["total_time"],
            },
            {
                "libraryID": 8,
                "libraryName": "证明人",
                "info": None,
                "value": task["certifier"],
            },
            {
                "libraryID": 10,
                "libraryName": "认证机构",
                "info": None,
                "value": task["organization"],
            },
            {
                "libraryID": 11,
                "libraryName": "学科",
                "info": "subject",
                "value": pick("subject", 12),
            },
            {
                "libraryID": 13,
                "libraryName": "课题学分",
                "info": "credit",
                "value": task.get("credit", None),
            },
            {
                "libraryID": 27,
                "libraryName": "活动时间",
                "info": None,
                "value": task["date"],
            },
            {
                "libraryID": 32,
                "libraryName": "相关证明",
                "info": "file",
                "value": uploaded_files,
            },
        ],
        "deleteDocID": [],
        "docTemporaryIDs": [],
        "eventHolderType": pick("event_holder_type", 2),
        "eventCategoryID": pick("event_category_id"),
        "eventCategoryName": pick("event_category_name"),
        "eventHolderID": None,
        "termArchiveSelected": pick("term_archive_selected", 1),
        "targetUserID": cfg["user_id"],
        "actionState": pick("action_state", 1),
    }


def save_event_record(
    session: requests.Session,
    cfg: dict[str, Any],
    payload: dict[str, Any],
    dry_run: bool = False,
) -> dict[str, Any]:
    """第 2 步：提交活动记录 JSON。"""
    ts_ms = int(time.time() * 1000)
    region_id = cfg.get("region_id", "620000")
    school_id = cfg["school_id"]
    url = (
        f"{BASE_URL}/socialserv/srest/social/{region_id}/{school_id}"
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
    parser = argparse.ArgumentParser(description="批量上传综合素质评价活动记录")
    parser.add_argument("--config", default="config.json", help="配置文件路径")
    parser.add_argument("--tasks", default="tasks.json", help="任务列表 JSON 路径")
    parser.add_argument("--dry-run", action="store_true", help="仅预览请求，不实际上传")
    parser.add_argument("--delay", type=float, default=1.5, help="每条记录之间的间隔秒数")
    parser.add_argument("--allow-empty-files", action="store_true", help="允许某条记录不带证明文件")
    parser.add_argument("--yes", action="store_true", help="跳过上传前的手动确认提示")
    args = parser.parse_args()

    cfg = load_json(Path(args.config))
    tasks = load_json(Path(args.tasks))

    if not isinstance(tasks, list) or not tasks:
        print("tasks.json 必须是非空数组。", file=sys.stderr)
        return 1

    # 打印待上传清单，方便确认
    print(f"共读取到 {len(tasks)} 条待上传任务:")
    missing_files = []
    unfilled_fields = []
    for idx, task in enumerate(tasks, start=1):
        files = task.get("files", [])
        if not files:
            missing_files.append(idx)
        for field in ("root_category_id", "category_id", "event_category_id", "event_category_name"):
            val = task.get(field)
            if isinstance(val, str) and "<待填写" in val:
                unfilled_fields.append((idx, field))
        print(
            f"  {idx}. {task.get('event_name')} | {task.get('date')} | "
            f"次数:{task.get('count', 1)} | 时长:{task.get('total_time')}h | "
            f"{task.get('organization')} | 证明人:{task.get('certifier')} | 附件:{len(files)}个"
        )

    if not args.dry_run and unfilled_fields:
        print(
            "\n[提示] 以下任务仍有待填写的占位字段，请先补全后再上传:",
            file=sys.stderr,
        )
        for idx, field in unfilled_fields:
            print(f"  - 第 {idx} 条: {field}", file=sys.stderr)
        return 1

    if not args.dry_run and missing_files and not args.allow_empty_files:
        print(
            f"\n[提示] 第 {missing_files} 条任务尚未填写证明文件 (files)。\n"
            "「相关证明」为必填项，请先在任务 JSON 中填入本地图片/文档路径后再运行。\n"
            "（如仅想预览请求体，请加 --dry-run；如确认无附件也要提交，请加 --allow-empty-files。）",
            file=sys.stderr,
        )
        return 1

    if not args.dry_run and not args.yes:
        ans = input("\n确认开始正式上传并提交公示？(y/N): ").strip().lower()
        if ans not in ("y", "yes"):
            print("已取消上传。")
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
        name = task.get("event_name", f"第{idx}条")
        print(f"\n[{idx}/{len(tasks)}] 处理: {name}")
        try:
            uploaded_files = []
            for raw_path in task.get("files", []):
                info = upload_proof_file(session, cfg, Path(raw_path), dry_run=args.dry_run)
                uploaded_files.append(info)
                if not args.dry_run:
                    time.sleep(0.3)

            payload = build_payload(cfg, task, uploaded_files)
            result = save_event_record(session, cfg, payload, dry_run=args.dry_run)
            holder_id = (result.get("result") or {}).get("eventHolderID")
            print(f"  [SUCCESS] status={result.get('status')}, eventHolderID={holder_id}")
            success_count += 1
        except Exception as exc:
            print(f"  [ERROR] {exc}", file=sys.stderr)

        if idx < len(tasks) and not args.dry_run and args.delay > 0:
            time.sleep(args.delay)

    print(f"\n完成：成功 {success_count}/{len(tasks)} 条。")
    return 0 if success_count == len(tasks) else 2


if __name__ == "__main__":
    raise SystemExit(main())
