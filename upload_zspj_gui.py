#!/usr/bin/env python3
"""甘肃省综合素质评价系统（gaokao.gsedu.cn）图形化智能批量上传工具。

功能:
  1. 现代化 tkinter/ttk 桌面界面（左侧导航 + 卡片式布局 + 高分屏适配）。
  2. 支持从 https://www.gsedu.cn 启动可见浏览器，手动登录跳转至综素评价页面后，
     自动监听并抓取 Cookie / token / UserID / SchoolID / SystemID / 学期参数与分类 ID。
  3. 首次配置可保存到本地 user_profile.json（绝不包含任何硬编码个人凭证）。
  4. 支持绑定任意 OpenAI 兼容格式大模型，自动分析证明材料文件夹与清单。
  5. 自动询问/批量替换班主任姓名、家长姓名、小区名称、班级等动态信息。
  6. 内置提交配置（如「兰州二中高二」）：随程序附带 profiles 目录下的压缩包，
     首次加载自动解压并按活动匹配照片，列出本学期全部活动条目，可逐项勾选后直接提交。
  7. 表格预览、勾选/取消勾选提交项、排除选中项、导出 JSON、Dry-run 预览、一键上传并提交公示。
  8. 每次 AI 分析与内置配置加载结果自动存入 analysis_history.json，可在「历史记录」
     窗口查看、恢复或删除（最多保留最近 100 条）。

依赖:
  pip install requests
  （自动抓参可选安装：pip install playwright）
  （直接读取 PDF/Excel/Word 清单可选安装：pip install pypdf openpyxl python-docx）

运行:
  python upload_zspj_gui.py
"""

from __future__ import annotations

import copy
import hashlib
import json
import mimetypes
import re
import shutil
import sys
import threading
import time
import tkinter as tk
import urllib.parse
import zipfile
import zlib
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import Any

try:
    import requests
except ImportError:
    raise SystemExit("缺少依赖 requests，请先运行: pip install requests")

# ---------------------------------------------------------------------------
# 常量与默认主题
# ---------------------------------------------------------------------------
BASE_URL = "https://gaokao.gsedu.cn"
PORTAL_START_URL = "https://www.gsedu.cn"


def _app_base_dir() -> Path:
    """用户数据（配置、历史、浏览器资料、解压后的照片）所在目录。

    源码运行时是脚本目录；PyInstaller 打包后是 exe 所在目录，
    不再随着单文件模式的临时解包目录 _MEIPASS 跑。
    """
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _resource_base_dir() -> Path:
    """只读资源目录：源码运行=脚本目录，PyInstaller 单文件=_MEIPASS。"""
    return Path(getattr(sys, "_MEIPASS", _app_base_dir()))


APP_DIR = _app_base_dir()
RESOURCE_DIR = _resource_base_dir()
PROFILE_PATH = APP_DIR / "user_profile.json"
# Playwright 的持久化用户目录：登录状态（Cookie / localStorage）存在这里，
# 再次抓参时通常不需要重新输入账号密码。
BROWSER_PROFILE_DIR = APP_DIR / "browser_profile"
ALLOWED_EXTS = {".jpg", ".jpeg", ".png", ".pdf", ".doc", ".docx", ".xls", ".xlsx"}

# 自动抓参需要显示的 15 个参数（用于进度提示）
CAPTURE_PILL_FIELDS = (
    "Cookie", "token", "UserID", "SchoolID", "SystemID",
    "EducationStage", "Grade", "gradeID", "targetUserID",
    "termID", "termType", "yearID", "eventHolderType", "actionState",
    "branchID",
)

# 网站在登录页会检测自动化浏览器，这里在页面任何脚本执行之前，
# 把最常见的 Playwright / CDP 自动化特征抹掉。
STEALTH_INIT_SCRIPT = """
(() => {
  const define = (key, value) => {
    try { Object.defineProperty(navigator, key, { get: () => value, configurable: true }); } catch (e) {}
  };
  define("webdriver", false);
  define("languages", ["zh-CN", "zh", "en"]);
  define("language", "zh-CN");
  define("deviceMemory", 8);
  define("hardwareConcurrency", 8);
  define("pdfViewerEnabled", true);
  try {
    const pluginNames = [
      "PDF Viewer", "Chrome PDF Viewer", "Chromium PDF Viewer",
      "Microsoft Edge PDF Viewer", "WebKit built-in PDF"
    ];
    const plugins = pluginNames.map((name) => ({
      name, filename: "internal-pdf-viewer", description: "Portable Document Format"
    }));
    plugins.item = (i) => plugins[i] || null;
    plugins.namedItem = (name) => plugins.find((p) => p.name === name) || null;
    plugins.refresh = () => {};
    define("plugins", plugins);
    const mimeTypes = [{
      type: "application/pdf", suffixes: "pdf", description: "Portable Document Format",
      enabledPlugin: plugins[0]
    }];
    mimeTypes.item = (i) => mimeTypes[i] || null;
    mimeTypes.namedItem = (type) => mimeTypes.find((m) => m.type === type) || null;
    define("mimeTypes", mimeTypes);
  } catch (e) {}
  if (!window.chrome) { window.chrome = { runtime: {} }; }
  const permissions = window.navigator && window.navigator.permissions;
  if (permissions && permissions.query) {
    const originalQuery = permissions.query.bind(permissions);
    permissions.query = (parameters) => (
      parameters && parameters.name === "notifications"
        ? Promise.resolve({ state: (window.Notification && window.Notification.permission) || "default" })
        : originalQuery(parameters)
    );
  }
  try {
    delete Object.getPrototypeOf(navigator).webdriver;
  } catch (e) {}
})();
"""

DEFAULT_ROOT_CATEGORY = "919118377110077442"  # 思想品德
DEFAULT_SUB_CATEGORY = "919118377143631872"
KNOWN_EVENT_CATEGORIES = {
    "党团活动": ("919118377110077442", "919118377143631872", "919119187080511488"),
    "社团活动": ("919118377110077442", "919118377143631872", "919119394446901248"),
    "志愿服务": ("919118377110077442", "919118377143631872", "919119754016194560"),
    # 日常生活劳动属于「劳动与社会实践」指标，与上面三类（思想品德）不同
    "日常生活劳动": ("919118377042968579", "919118377076523008", "931545079874453504"),
    # 军训属于「劳动与社会实践」指标（2026-12-26 高一军训 Payload 校准）
    "军训": ("919118377042968579", "919118377076523008", "931547766846259200"),
}

# 各类活动的表单字段差异（依据 2026-12-25 抓到的四类 saveEventRecord Payload 对比）：
# - 学科(libraryID 11)：党团活动=12；社团活动/志愿服务/日常生活劳动=13
# - 日常生活劳动表单没有「次数」(libraryID 6)，多一个「成果呈现形式」(libraryID 21，默认 1)
# - 军训(2026-12-26 抓包校准)：属于「劳动与社会实践」，但学科=12；同样不带「次数」，
#   多一个「成果呈现形式」(libraryID 21，这里是文字心得，每次提交时由 AI 精简重写)
CATEGORY_FORM_RULES: dict[str, dict[str, Any]] = {
    "党团活动": {"subject": 12},
    "社团活动": {"subject": 13},
    "志愿服务": {"subject": 13},
    "日常生活劳动": {
        "subject": 13,
        "omit_library_ids": {6},
        "extra_fields": [{"libraryID": 21, "libraryName": "成果呈现形式", "info": None, "value": 1}],
    },
    "军训": {
        "subject": 12,
        "omit_library_ids": {6},
        "extra_fields": [
            {
                "libraryID": 21,
                "libraryName": "成果呈现形式",
                "info": None,
                "value": "我觉得通过军训，可以磨练我的意志，让我的意志变得更加坚定，也可以锻练身体。",
            }
        ],
        # 该字段的值每次提交前由 AI 重写；default_achievement 是重写的原文依据
        "achievement_library_id": 21,
        "default_achievement": "我觉得通过军训，可以磨练我的意志，让我的意志变得更加坚定，也可以锻练身体。",
    },
}

BUNDLED_PROFILES_DIR = APP_DIR / "profiles"
RESOURCE_PROFILES_DIR = RESOURCE_DIR / "profiles"
ANALYSIS_HISTORY_PATH = APP_DIR / "analysis_history.json"

# ---------------------------------------------------------------------------
# 内置提交配置：「兰州二中高二」「兰州二中高一」
# 活动条目来自压缩包内的综素档案内容条目 PDF / 填写清单，
# 证明照片来自随程序附带的 profiles/兰州二中高二.zip、profiles/兰州二中高一.zip（首次加载时自动解压）。
# 选填项：folder_keywords 用来在解压目录里定位对应照片文件夹。
# ---------------------------------------------------------------------------
BUILTIN_PROFILES: dict[str, dict[str, Any]] = {
    "兰州二中高二": {
        "title": "兰州二中 · 高二（2026—2027学年度第一学期）",
        "archive": "兰州二中高二.zip",
        "source_archive": "",
        # 若抓参保存的学段参数与内置配置不一致，正式提交前会提醒，防止用错年级的账号提交。
        "expected_params": {"term_id": 3, "year_id": 102, "grade_id": "1012025", "grade": "1012025"},
        "activities": [
            {
                "event_name": "兰州市第二中学2026-2027学年第一学期高一高二学生教育大会",
                "event_category_name": "党团活动",
                "date": "2026-08-24",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "班主任姓名",
                "folder_keywords": ["党团活动", "教育大会"],
                "photo_prefer": ["教育大会"],
                "note": "",
                "needs_input": ["teacher_name"],
            },
            {
                "event_name": "乘风越山海 逐梦启新程——兰州市第二中学2026-2027学年第一学期开学典礼",
                "event_category_name": "党团活动",
                "date": "2026-08-25",
                "location": "兰州二中雁滩分校体育馆",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "班主任姓名",
                "folder_keywords": ["党团活动", "开学典礼"],
                "photo_prefer": ["开学典礼"],
                "note": "",
                "needs_input": ["teacher_name"],
            },
            {
                "event_name": "兰州市第二中学2026-2027学年度第一学期升旗仪式",
                "event_category_name": "党团活动",
                "date": "2026-12-31",
                "location": "兰州二中雁滩分校操场",
                "count": 20,
                "total_time": 5,
                "organization": "兰州二中学生发展中心",
                "certifier": "班主任姓名",
                "folder_keywords": ["党团活动", "升旗仪式"],
                "photo_prefer": ["升旗仪式"],
                "note": "",
                "needs_input": ["teacher_name"],
            },
            {
                "event_name": "铭记九一八 吾辈当自强——兰州市第二中学开展“九一八”事变爱国主义教育暨应急疏散演练活动",
                "event_category_name": "党团活动",
                "date": "2026-09-18",
                "location": "兰州二中雁滩分校操场",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生保障中心",
                "certifier": "班主任姓名",
                "folder_keywords": ["党团活动", "九一八"],
                "photo_prefer": ["爱国主义教育"],
                "note": "",
                "needs_input": ["teacher_name"],
            },
            {
                "event_name": "赓续长征精神  跑好青春赛道——兰州市第二中学第六十一届田径运动会",
                "event_category_name": "党团活动",
                "date": "2026-09-28",
                "location": "兰州二中雁滩分校操场",
                "count": 1,
                "total_time": 18,
                "organization": "兰州二中学生发展中心",
                "certifier": "班主任姓名",
                "folder_keywords": ["党团活动", "田径运动会"],
                "photo_prefer": ["运动会"],
                "photo_exclude": ["星光夜"],
                "note": "",
                "needs_input": ["teacher_name"],
            },
            {
                "event_name": "礼敬至圣 赓续文脉——兰州市第二中学举行至圣先师孔子诞辰2577周年典礼",
                "event_category_name": "党团活动",
                "date": "2026-09-28",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "班主任姓名",
                "folder_keywords": ["党团活动", "孔子诞辰"],
                "photo_prefer": ["祭孔"],
                "note": "",
                "needs_input": ["teacher_name"],
            },
            {
                "event_name": "专家引领 智启未来——北京交通大学周航教授“智能信息处理”专题讲座",
                "event_category_name": "党团活动",
                "date": "2026-09-28",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "班主任姓名",
                "folder_keywords": ["党团活动", "智能信息处理"],
                "photo_prefer": ["智能信息处理讲座"],
                "note": "",
                "needs_input": ["teacher_name"],
            },
            {
                "event_name": "溯千年记录文明 赴今朝AI星河——兰州市第二中学博学讲堂科普专题讲座",
                "event_category_name": "党团活动",
                "date": "2026-10-11",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "班主任姓名",
                "folder_keywords": ["党团活动", "博学讲堂"],
                "photo_prefer": ["科普专题讲座"],
                "note": "",
                "needs_input": ["teacher_name"],
            },
            {
                "event_name": "全民消防 生命至上——兰州市第二中学开展“11·9”消防疏散应急演练",
                "event_category_name": "党团活动",
                "date": "2026-11-09",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生保障中心",
                "certifier": "班主任姓名",
                "folder_keywords": ["党团活动", "消防"],
                "photo_prefer": ["消防演练"],
                "note": "",
                "needs_input": ["teacher_name"],
            },
            {
                "event_name": "兰州市第二中学2026-2027学年度第一学期学生干部大会",
                "event_category_name": "党团活动",
                "date": "2026-09-17",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "班主任姓名",
                "folder_keywords": ["党团活动", "学生干部大会"],
                "photo_prefer": ["学生干部大会"],
                "note": "仅限学生干部名单内成员填写（查看 PDF 附件4）",
                "needs_input": ["teacher_name"],
            },
            {
                "event_name": "奋楫扬帆逐光行 赓续韶华启新章——兰州市第二中学2026—2027学年第一学期“大成杯”校长奖颁奖典礼",
                "event_category_name": "党团活动",
                "date": "2026-11-19",
                "location": "兰州二中雁滩分校操场",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "班主任姓名",
                "folder_keywords": ["党团活动", "校长奖"],
                "photo_prefer": ["校长奖"],
                "note": "",
                "needs_input": ["teacher_name"],
            },
            {
                "event_name": "音为心声 美育同行——兰州市第二中学红色音乐情景展演",
                "event_category_name": "党团活动",
                "date": "2026-11-13",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "班主任姓名",
                "folder_keywords": ["党团活动", "红色音乐"],
                "photo_prefer": ["红色音乐展演"],
                "note": "",
                "needs_input": ["teacher_name"],
            },
            {
                "event_name": "青春集结 梦想启航——兰州市第二中学2026年秋季社团招新活动",
                "event_category_name": "社团活动",
                "date": "2026-09-03",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "班主任姓名",
                "folder_keywords": ["社团活动", "社团招新"],
                "photo_prefer": ["社团招新"],
                "note": "",
                "needs_input": ["teacher_name"],
            },
            {
                "event_name": "辩以明志 论而果行——兰州市第二中学第三届“志果杯”辩论赛",
                "event_category_name": "社团活动",
                "date": "2026-12-10",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "班主任姓名",
                "folder_keywords": ["社团活动", "辩论赛"],
                "photo_prefer": ["辩论赛"],
                "note": "",
                "needs_input": ["teacher_name"],
            },
            {
                "event_name": "赓续长征精神  跑好青春赛道——兰州市第二中学第六十一届田径运动会（志愿服务）",
                "event_category_name": "志愿服务",
                "date": "2026-09-28",
                "location": "兰州二中雁滩分校操场",
                "count": 1,
                "total_time": 18,
                "organization": "兰州二中学生发展中心",
                "certifier": "班主任姓名",
                "folder_keywords": [],
                "photo_prefer": [],
                "note": "有服务证明的学生上传，证明材料为自己的志愿服务证明（内置配置无照片）",
                "needs_input": ["teacher_name", "volunteer_info"],
            },
            {
                "event_name": "辩以明志 论而果行——兰州市第二中学第三届“志果杯”辩论赛（志愿服务）",
                "event_category_name": "志愿服务",
                "date": "2026-12-10",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 8,
                "organization": "兰州二中学生发展中心",
                "certifier": "班主任姓名",
                "folder_keywords": [],
                "photo_prefer": [],
                "note": "有服务证明的学生上传，证明材料为自己的志愿服务证明（内置配置无照片）",
                "needs_input": ["teacher_name", "volunteer_info"],
            },
            {
                "event_name": "兰州市第二中学升旗仪式国旗班",
                "event_category_name": "志愿服务",
                "date": "2026-12-31",
                "location": "兰州二中雁滩分校操场",
                "count": 20,
                "total_time": 5,
                "organization": "兰州二中学生发展中心",
                "certifier": "班主任姓名",
                "folder_keywords": ["志愿服务", "国旗班"],
                "photo_prefer": ["国旗班"],
                "note": "仅限国旗班学生（查看 PDF 附件3）",
            },
            {
                "event_name": "学生在校外自行参加的志愿者服务",
                "event_category_name": "志愿服务",
                "date": "志愿服务具体时间",
                "location": "志愿服务地点名称",
                "count": 1,
                "total_time": 10,
                "organization": "志愿服务机构名称",
                "certifier": "证明人姓名",
                "folder_keywords": [],
                "photo_prefer": [],
                "note": "证明材料及相关资料自行准备并上传（内置配置无照片）",
                "needs_input": ["volunteer_info"],
            },
            {
                "event_name": "学生在家家务劳动",
                "event_category_name": "日常生活劳动",
                "date": "2026-12-17",
                "location": "XXX小区",
                "count": 22,
                "total_time": 22,
                "organization": "兰州二中学生发展中心",
                "certifier": "家长姓名",
                "folder_keywords": ["劳动与社会实践", "在家家务劳动"],
                "photo_prefer": [],
                "note": "自行拍照上传（内置配置无照片，可双击「附件」添加自己的照片）",
                "needs_input": ["parent_name", "community_name"],
            },
            {
                "event_name": "学生在校生活劳动",
                "event_category_name": "日常生活劳动",
                "date": "2026-12-29",
                "location": "高二（XX）班教室",
                "count": 10,
                "total_time": 10,
                "organization": "兰州二中学生发展中心",
                "certifier": "班主任姓名",
                "folder_keywords": ["劳动与社会实践", "在校生活劳动"],
                "photo_prefer": ["宿舍"],
                "note": "各班自行拍照上传（内置已带 2 张宿舍劳动照片，可双击「附件」换成自己上传的）",
                "needs_input": ["teacher_name", "class_name"],
            },
        ],
    },
    "兰州二中高一": {
        "title": "兰州二中 · 高一（2026—2027学年度第一学期）",
        "archive": "兰州二中高一.zip",
        "source_archive": "",
        # 若抓参保存的学段参数与内置配置不一致，正式提交前会提醒，防止用错年级的账号提交。
        "expected_params": {"term_id": 1, "year_id": 101, "grade_id": "1012026", "grade": "1012026"},
        "activities": [
            {
                "event_name": "兰州市第二中学2026-2027学年第一学期高一高二学生教育大会",
                "event_category_name": "党团活动",
                "date": "2026-08-24",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "folder_keywords": [
                    "党团活动",
                    "01-启航新征程"
                ],
                "note": "",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "乘风越山海 逐梦启新程——兰州市第二中学2026-2027学年第一学期开学典礼",
                "event_category_name": "党团活动",
                "date": "2026-08-25",
                "location": "兰州二中雁滩分校体育馆",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "folder_keywords": [
                    "党团活动",
                    "02-乘风越山海"
                ],
                "note": "",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "兰州市第二中学2026-2027学年度第一学期升旗仪式",
                "event_category_name": "党团活动",
                "date": "2026-12-31",
                "location": "兰州二中雁滩分校操场",
                "count": 20,
                "total_time": 5,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "folder_keywords": [
                    "党团活动",
                    "03-兰州市第二中学"
                ],
                "note": "",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "铭记九一八 吾辈当自强——兰州市第二中学开展“九一八”事变爱国主义教育暨应急疏散演练活动",
                "event_category_name": "党团活动",
                "date": "2026-09-18",
                "location": "兰州二中雁滩分校操场",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生保障中心",
                "certifier": "李兰兰",
                "folder_keywords": [
                    "党团活动",
                    "04-铭记九一八"
                ],
                "photo_exclude": [
                    "爱国主义教育2"
                ],
                "note": "已自动跳过重复照片（爱国主义教育2.jpg 与 1 相同）",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "赓续长征精神  跑好青春赛道——兰州市第二中学第六十一届田径运动会",
                "event_category_name": "党团活动",
                "date": "2026-09-28",
                "location": "兰州二中雁滩分校操场",
                "count": 1,
                "total_time": 18,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "folder_keywords": [
                    "党团活动",
                    "05-赓续长征精神"
                ],
                "photo_prefer": [
                    "运动会"
                ],
                "photo_exclude": [
                    "星光夜"
                ],
                "note": "已优先选择运动会照片，未使用星光夜照片",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "礼敬至圣 赓续文脉——兰州市第二中学举行至圣先师孔子诞辰2577周年典礼",
                "event_category_name": "党团活动",
                "date": "2026-09-28",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "folder_keywords": [
                    "党团活动",
                    "06-礼敬至圣"
                ],
                "note": "",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "专家引领 智启未来——北京交通大学周航教授“智能信息处理”专题讲座",
                "event_category_name": "党团活动",
                "date": "2026-09-28",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "folder_keywords": [
                    "党团活动",
                    "07-专家引领"
                ],
                "note": "",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "溯千年记录文明 赴今朝AI星河——兰州市第二中学博学讲堂科普专题讲座",
                "event_category_name": "党团活动",
                "date": "2026-10-11",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "folder_keywords": [
                    "党团活动",
                    "08-溯千年"
                ],
                "note": "",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "发扬“两弹一星”精神 壮我国威——名家专家讲座",
                "event_category_name": "党团活动",
                "date": "2026-11-05",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "folder_keywords": [
                    "党团活动",
                    "09-发扬"
                ],
                "note": "",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "兰州市第二中学2026-2027学年度第一学期学生干部大会",
                "event_category_name": "党团活动",
                "date": "2026-09-17",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "folder_keywords": [
                    "党团活动",
                    "10-兰州市第二中学"
                ],
                "note": "仅限学生干部名单（附件4）内成员填写",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "奋楫扬帆逐光行 赓续韶华启新章——兰州市第二中学2026—2027学年第一学期“大成杯”校长奖颁奖典礼",
                "event_category_name": "党团活动",
                "date": "2026-11-19",
                "location": "兰州二中雁滩分校操场",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "folder_keywords": [
                    "党团活动",
                    "11-奋楫扬帆"
                ],
                "note": "",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "一图明去向 四笔绘征途——国家级名师吕晓燕高一学法指导讲座",
                "event_category_name": "党团活动",
                "date": "2026-11-27",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "folder_keywords": [
                    "党团活动",
                    "12-一图明去向"
                ],
                "note": "",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "青春集结 梦想启航——兰州市第二中学2026年秋季社团招新活动",
                "event_category_name": "社团活动",
                "date": "2026-09-03",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "folder_keywords": [
                    "社团活动",
                    "社团招新"
                ],
                "note": "",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "诵经典华章 展青春风采——兰州市第二中学经典诵读展演",
                "event_category_name": "社团活动",
                "date": "2026-11-29",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 2,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "folder_keywords": [
                    "社团活动",
                    "诵经典华章"
                ],
                "note": "",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "赓续长征精神  跑好青春赛道——兰州市第二中学第六十一届田径运动会",
                "event_category_name": "志愿服务",
                "date": "2026-09-28",
                "location": "兰州二中雁滩分校操场",
                "count": 1,
                "total_time": 18,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "note": "志愿服务类，需上传本人志愿服务证明；本地清单未见独立志愿服务证明",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "诵经典华章 展青春风采——兰州市第二中学经典诵读展演",
                "event_category_name": "志愿服务",
                "date": "2026-11-29",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 8,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "note": "志愿服务类，需上传本人志愿服务证明；本地清单未见独立志愿服务证明",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "兰州市第二中学高一年级参加志愿者扫雪活动",
                "event_category_name": "志愿服务",
                "date": "2026-12-14",
                "location": "兰州二中雁滩分校",
                "count": 1,
                "total_time": 4,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "folder_keywords": [
                    "志愿服务",
                    "扫雪"
                ],
                "note": "仅限高一（5）、（15）班学生",
                "needs_input": [
                    "teacher_name",
                    "class_name"
                ]
            },
            {
                "event_name": "兰州市第二中学升旗仪式国旗班",
                "event_category_name": "志愿服务",
                "date": "2026-12-31",
                "location": "兰州二中雁滩分校操场",
                "count": 20,
                "total_time": 5,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "folder_keywords": [
                    "志愿服务",
                    "国旗班"
                ],
                "note": "仅限国旗班名单（附件3）内学生",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "学生在校外自行参加的志愿者服务",
                "event_category_name": "志愿服务",
                "date": "",
                "location": "志愿服务地点名称",
                "count": 1,
                "total_time": 10,
                "organization": "志愿服务机构名称",
                "certifier": "志愿服务机构证明人姓名",
                "note": "需自行准备证明材料并上传；本地清单未见相关材料",
                "needs_input": [
                    "volunteer_info",
                    "community_name"
                ]
            },
            {
                "event_name": "兰州市第二中学2026级高一新生军训",
                "event_category_name": "军训",
                "date": "2026-11-09",
                "location": "兰州中小学生综合实践教育学校",
                "count": 1,
                "total_time": 50,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "folder_keywords": [
                    "军训"
                ],
                "note": "已内置军训照片；提交时 AI 会自动精简重写「成果呈现形式」",
                "needs_input": [
                    "teacher_name"
                ]
            },
            {
                "event_name": "学生在家家务劳动",
                "event_category_name": "日常生活劳动",
                "date": "2026-12-17",
                "location": "XXX小区",
                "count": 22,
                "total_time": 22,
                "organization": "兰州二中学生发展中心",
                "certifier": "家长姓名",
                "note": "需自行拍照上传（本地清单未见照片，可双击「附件」添加）",
                "needs_input": [
                    "parent_name"
                ]
            },
            {
                "event_name": "学生在校生活劳动",
                "event_category_name": "日常生活劳动",
                "date": "2026-12-29",
                "location": "高一（6）班教室",
                "count": 10,
                "total_time": 10,
                "organization": "兰州二中学生发展中心",
                "certifier": "李兰兰",
                "note": "各班自行拍照上传（本地清单未见照片，可双击「附件」添加）",
                "needs_input": [
                    "teacher_name",
                    "class_name"
                ]
            },
        ],
    },
}

LLM_PRESETS = {
    "OpenAI": ("https://api.openai.com/v1", "gpt-4o-mini"),
    "DeepSeek": ("https://api.deepseek.com/v1", "deepseek-chat"),
    "硅基流动": ("https://api.siliconflow.cn/v1", "Qwen/Qwen2.5-7B-Instruct"),
    "通义千问": ("https://dashscope.aliyuncs.com/compatible-mode/v1", "qwen-plus"),
    "Ollama": ("http://localhost:11434/v1", "qwen2.5:7b"),
}

COLORS = {
    "sidebar": "#1E293B",
    "sidebar_hover": "#334155",
    "sidebar_active": "#4F46E5",
    "sidebar_text": "#CBD5E1",
    "bg": "#F1F5F9",
    "card": "#FFFFFF",
    "border": "#E2E8F0",
    "primary": "#4F46E5",
    "primary_hover": "#4338CA",
    "success": "#059669",
    "warning": "#D97706",
    "danger": "#DC2626",
    "text": "#0F172A",
    "muted": "#64748B",
    "input_bg": "#F8FAFC",
}

FONT_FAMILY = "Microsoft YaHei UI"

SYSTEM_PROMPT = """你是一个严谨的综合素质评价活动整理助手。
根据用户提供的【所需提交项描述】和【本地证明材料文件清单】，输出严格的 JSON 对象：
{
  "tasks": [
    {
      "event_name": "完整活动名称",
      "date": "YYYY-MM-DD（必须补零；不确定填 \"\"）",
      "location": "地点（如原表写 XXX小区 / 高二（XX）班教室 / 志愿服务地点名称，保留原占位词）",
      "count": 1,
      "total_time": 2,
      "organization": "认证机构",
      "certifier": "证明人字段原文（如 班主任姓名 / 家长姓名 / 志愿服务机构证明人姓名）",
      "root_category_id": "919118377110077442",
      "category_id": "919118377143631872",
      "event_category_id": "已知党团活动=919119187080511488，社团活动=919119394446901248，志愿服务=919119754016194560，军训=931547766846259200，未知填 \"\"",
      "event_category_name": "活动类型名称（如 党团活动 / 社团活动 / 志愿服务 / 日常生活劳动 / 军训）",
      "achievement": "可选：仅军训活动的成果/心得原文，没有就填 \"\"（提交时程序会用 AI 重新精简改写，无需自己写）",
      "files": ["必须从提供的本地文件清单中逐字复制的完整路径，每项不超过用户指定的照片数量"],
      "needs_input": ["可选标签：teacher_name, parent_name, community_name, class_name, volunteer_info"],
      "note": "若有特定名单限制、疑似重复或缺失，简短说明"
    }
  ]
}
要求：
1. 只输出合法 JSON，不要包含 Markdown 代码块或多余解释。
2. files 数组中的路径必须与输入清单完全一致，严禁编造路径。
3. 严格排除用户要求排除的项目；每项按自然序号选 1,2,3...，运动会优先选带“运动会”的文件而非“星光夜”。
4. date 统一为 YYYY-MM-DD；count 为整数；total_time 为数字。
5. 军训活动的 root_category_id 必须是 919118377042968579、category_id 必须是 919118377076523008、event_category_id 必须是 931547766846259200、event_category_name 必须是「军训」；其余类别不要乱用这些值。
"""

TUTORIAL_TEXT = """一、自动抓参（推荐，无需手动按 F12）
  1. 确保已安装 Playwright：
       pip install playwright
     （本工具会优先调用电脑自带的 Edge 或 Chrome，通常无需额外下载浏览器）
  2. 在左侧「账号与抓参」页面，点击【启动浏览器并自动抓参】。
  3. 在弹出的浏览器窗口中：
       - 从甘肃智慧教育平台（www.gsedu.cn）正常登录（工具已隐藏自动化特征并跳过 debugger 断点）
       - 登录后进入【综合素质评价】（gaokao.gsedu.cn/newsocial/index.html），进入即自动读取登录参数
  4. 工具会持续监听并实时填入全部参数（Cookie / token / UserID / SchoolID / SystemID / RegionID /
     Grade / gradeID / termID / termType / yearID / eventHolderType / actionState / branchID 共 15 项），
     抓到后不会停止，后续参数变化会自动更新，空值不会覆盖已有值：
       - 再点开任意活动或提交/暂存一次，会自动补齐 termType / yearID / eventHolderType / actionState 与活动分类 ID
  5. 抓参日志显示「已捕获配置参数 15/15」后，点击【保存配置到本地】；
     确认不再需要抓取后点【停止监听】关闭浏览器。登录状态会保存在工具目录的 browser_profile 文件夹，下次通常无需重新登录。

二、手动获取参数（备用方案）
  1. Chrome/Edge 登录 https://gaokao.gsedu.cn/newsocial/index.html
  2. 按 F12 → Network（网络）→ Filter 输入 saveEventRecord（勾选 Keep log）。
  3. 任意提交/暂存一次活动，点开 saveEventRecord?t=...：
     - Headers → Request Headers → 复制整串 Cookie
     - Payload → View source → 复制 token / UserID / SchoolID / SystemID
  4. 党团活动 / 社团活动 / 志愿服务 / 日常生活劳动 / 军训 这五类的分类 ID 已全部内置；
     以后如需新增其他活动类型，在对应表单点一次保存，查看 Payload 里的
     eventCategoryID、eventFields(libraryID=2,3) 以及学科等字段，再补进 KNOWN_EVENT_CATEGORIES 即可。

三、绑定大模型 API Key（OpenAI 兼容格式）
  - OpenAI:   https://api.openai.com/v1       | gpt-4o-mini
  - DeepSeek: https://api.deepseek.com/v1     | deepseek-chat
  - 硅基流动: https://api.siliconflow.cn/v1   | Qwen/Qwen2.5-7B-Instruct
  - 通义千问: https://dashscope.aliyuncs.com/compatible-mode/v1 | qwen-plus
  - Ollama:   http://localhost:11434/v1       | 本地模型名（API Key 任意填）

四、内置提交配置与勾选提交
  1. 在「智能分析与上传」顶部「内置提交配置」下拉框选择「兰州二中高二」或「兰州二中高一」，点【加载配置】。
  2. 首次加载会自动解压随程序附带的 profiles\兰州二中高二.zip（20 条活动）或
     profiles\兰州二中高一.zip（22 条活动），按活动自动匹配照片（每项最多取「每项最多照片数」张）。
     「高一」内置了军训照片（军训1~6.jpg，已纠正归类为「军训」），九一八重复的「爱国主义教育2.jpg」会自动跳过。
  3. 表格第一列「选」中的 ☑/☐ 可直接点击切换；选中一行后按空格可批量勾选/取消。
     没有照片或备注里写「仅限…」「服务证明…」的项目默认不勾选，可自行勾选决定是否提交。
     想换照片：双击该行「附件」列，在弹窗里添加自己电脑里的照片/材料、删除选中项或调整顺序，
     保存后即按新顺序上传（可在弹窗里一并勾选「保存后勾选此项」）。
  4. 班主任/家长/小区/班级先在「动态补充信息」填好，再点「批量应用到清单」；
     点【一键上传并提交公示】只提交已勾选的项目。
  5. 五类活动的提交参数已按抓包结果内置：
     - 党团活动/社团活动/志愿服务属于「思想品德」；日常生活劳动属于「劳动与社会实践」；
       军训在系统里归「劳动与社会实践」，但学科填 12；
     - 学科(libraryID=11)：党团活动、军训发 12，其余发 13；日常生活劳动/军训表单不带「次数」
       (libraryID=6)。日常生活劳动的「成果呈现形式」(libraryID=21) 固定 1；
       军训的「成果呈现形式」是文字心得，每次点上传/预览时都会调用大模型 API 重新精简改写
       （约 30 字内，每次措辞不同），所以提交军训前要确保「大模型 API 配置」有可用的 Base URL / API Key / 模型；
     - 学生自己的 UserID / SchoolID / SystemID / token 等不写死，提交时实时取
       「账号与抓参」里抓取或填写的内容。提交「高一」前请先用高一账号重新抓参并保存
       （学段参数为 termID=1、yearID=101、Grade/gradeID=1012026）。
     - 正式提交前若发现当前保存的学段参数与所选内置配置（高一/高二）不一致，会弹窗提醒并默认取消，
       防止误用另一个年级的登录态提交。

五、历史记录
  - 每次【AI 自动分析】和【加载配置】都会自动保存到程序目录的 analysis_history.json（最多保留 100 条），
    也可点【保存当前结果】手动存档。点【历史记录】可查看、恢复到工作区或删除旧记录。

六、隐私与安全提醒
  - 本地保存的 user_profile.json 包含你的登录凭证与 API Key，严禁分享给他人！
   - 分享本工具时，请连同 profiles 文件夹（至少包含 profiles\兰州二中高二.zip 与 profiles\兰州二中高一.zip）一起打包，
    只发 upload_zspj_gui.py 的话内置配置没有照片压缩包，需要手动选压缩包路径。
  - Cookie 过期后，点击【从 www.gsedu.cn 启动并自动抓参】重新抓取即可。
"""


# ---------------------------------------------------------------------------
# 工具函数
# ---------------------------------------------------------------------------
def enable_dpi_awareness() -> None:
    try:
        import ctypes

        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass


def natural_sort_key(path: Path) -> list[Any]:
    parts = re.split(r"(\d+)", path.name)
    return [int(p) if p.isdigit() else p.lower() for p in parts]


def read_document_text(path: Path) -> str:
    suffix = path.suffix.lower()
    if suffix in {".txt", ".md", ".csv", ".json"}:
        return path.read_text(encoding="utf-8", errors="ignore")
    if suffix == ".pdf":
        try:
            from pypdf import PdfReader  # type: ignore
        except ImportError:
            raise RuntimeError(
                "未安装 PDF 解析依赖 pypdf，请运行：\n"
                "pip install pypdf -i https://pypi.org/simple\n"
                "（或直接把活动清单文字粘贴到下方文本框）"
            )
        reader = PdfReader(str(path))
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    if suffix in {".xlsx", ".xlsm"}:
        try:
            import openpyxl  # type: ignore
        except ImportError:
            raise RuntimeError(
                "未安装 Excel 解析依赖 openpyxl，请运行：\n"
                "pip install openpyxl -i https://pypi.org/simple\n"
                "（或另存为 CSV 后选择）"
            )
        wb = openpyxl.load_workbook(str(path), data_only=True)
        lines = []
        for ws in wb.worksheets:
            lines.append(f"## 工作表: {ws.title}")
            for row in ws.iter_rows(values_only=True):
                vals = [str(v).strip() for v in row if v is not None]
                if vals:
                    lines.append(" | ".join(vals))
        return "\n".join(lines)
    if suffix == ".docx":
        try:
            import docx  # type: ignore
        except ImportError:
            raise RuntimeError(
                "未安装 Word 解析依赖 python-docx，请运行：\n"
                "pip install python-docx -i https://pypi.org/simple\n"
                "（或直接把活动清单文字粘贴到下方文本框）"
            )
        doc = docx.Document(str(path))
        lines = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                lines.append(" | ".join(c.text.strip() for c in row.cells))
        return "\n".join(lines)
    return path.read_text(encoding="utf-8", errors="ignore")


def scan_folder(root_dir: Path) -> tuple[list[Path], str]:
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


def guess_content_type(file_path: Path) -> str:
    ctype, _ = mimetypes.guess_type(str(file_path))
    return ctype or "application/octet-stream"


def build_payload(cfg: dict[str, Any], task: dict[str, Any], uploaded_files: list[dict[str, Any]]) -> dict[str, Any]:
    cname = str(task.get("event_category_name") or "").strip()
    rule = CATEGORY_FORM_RULES.get(cname, {})
    omit_ids = set(rule.get("omit_library_ids") or [])
    subject = task.get("subject")
    if subject is None:
        subject = rule.get("subject", 12)
    event_fields: list[dict[str, Any]] = [
        {"libraryID": 1, "libraryName": "活动名称", "info": "eventName", "value": task["event_name"]},
        {"libraryID": 2, "libraryName": "所属指标", "info": "rootCategory", "value": task.get("root_category_id") or DEFAULT_ROOT_CATEGORY},
        {"libraryID": 3, "libraryName": "所属分类", "info": "category", "value": task.get("category_id") or DEFAULT_SUB_CATEGORY},
        {"libraryID": 4, "libraryName": "地点", "info": None, "value": task.get("location", "")},
    ]
    if 6 not in omit_ids:
        event_fields.append({"libraryID": 6, "libraryName": "次数", "info": None, "value": int(task.get("count", 1))})
    event_fields += [
        {"libraryID": 7, "libraryName": "累计时长（小时）", "info": "totalTime", "value": task.get("total_time", 0)},
        {"libraryID": 8, "libraryName": "证明人", "info": None, "value": task.get("certifier", "")},
        {"libraryID": 10, "libraryName": "认证机构", "info": None, "value": task.get("organization", "")},
        {"libraryID": 11, "libraryName": "学科", "info": "subject", "value": subject},
        {"libraryID": 13, "libraryName": "课题学分", "info": "credit", "value": task.get("credit")},
    ]
    extra_overrides = task.get("extra_fields") if isinstance(task.get("extra_fields"), dict) else {}
    for extra in rule.get("extra_fields") or []:
        field = dict(extra)
        override = extra_overrides.get(str(field.get("libraryID")))
        if override is not None:
            field["value"] = override
        if rule.get("achievement_library_id") == field.get("libraryID"):
            # 军训等类别的「成果呈现形式」是文字心得，每次提交前由 AI 重写
            achievement = str(task.get("achievement") or "").strip()
            if achievement:
                field["value"] = achievement
        event_fields.append(field)
    event_fields += [
        {"libraryID": 27, "libraryName": "活动时间", "info": None, "value": task.get("date", "")},
        {"libraryID": 32, "libraryName": "相关证明", "info": "file", "value": uploaded_files},
    ]
    return {
        "termID": int(cfg["term_id"]),
        "termType": int(cfg["term_type"]),
        "yearID": int(cfg["year_id"]),
        "UserID": str(cfg["user_id"]),
        "RegionID": str(cfg.get("region_id", "620000")),
        "branchID": str(cfg.get("branch_id", "")),
        "SchoolID": str(cfg["school_id"]),
        "Grade": str(cfg.get("grade", "1012025")),
        "gradeID": str(cfg.get("grade_id", cfg.get("grade", "1012025"))),
        "SystemID": str(cfg["system_id"]),
        "token": str(cfg["token"]),
        "EducationStage": str(cfg.get("education_stage", "1")),
        "eventFields": event_fields,
        "deleteDocID": [],
        "docTemporaryIDs": [],
        "eventHolderType": int(cfg.get("event_holder_type", 2)),
        "eventCategoryID": task.get("event_category_id", ""),
        "eventCategoryName": task.get("event_category_name", ""),
        "eventHolderID": None,
        "termArchiveSelected": 1,
        "targetUserID": str(cfg.get("target_user_id") or cfg["user_id"]),
        "actionState": int(cfg.get("action_state", 1)),
    }


MAX_ACHIEVEMENT_CHARS = 36

ACHIEVEMENT_REWRITE_PROMPT = """你是一名高中生，正在填写综合素质评价系统中军训活动的「成果呈现形式」（军训心得、收获）。
请把用户给的原文用第一人称改写得更精简、自然、真诚：保留“磨练意志、让意志更坚定、锻炼身体”的意思，但换一种说法，不要照抄原文。
要求：只写一句通顺的话，15~30 个汉字，必须同时提到意志/坚持和锻炼/体魄两方面的收获；不要用“我觉得通过军训”开头，不要引号、标题、序号、解释、Markdown 或表情符号。
只输出改写后的正文。"""


def _clean_achievement_text(text: str, max_chars: int = MAX_ACHIEVEMENT_CHARS) -> str:
    """把大模型返回的成果文字清成一行可直接提交的短心得（去引号/序号/多余说明，并限制字数）。"""
    raw_lines = [ln.strip() for ln in str(text or "").splitlines() if ln.strip()]
    lines = [ln for ln in raw_lines if not ln.lstrip().startswith("```")]
    if not lines:
        return ""
    s = lines[0].strip().strip('"“”「」《》\'’`*# ')
    s = re.sub(r"^[\s\d.、)\]]+", "", s)
    s = re.sub(r"^(成果呈现形式|成果|心得体会|军训心得|感想|改写后|润色后)\s*[:：]\s*", "", s)
    s = s.strip().strip('"“”「」《》\'’`*# ')
    s = re.sub(r"\s+", "", s)
    if len(s) > max_chars:
        s = s[:max_chars].rstrip("，,、；;：: ")
    if s and s[-1] not in "。！？!?….":
        s += "。"
    return s


def rewrite_achievement_text(llm_cfg: dict[str, Any], source_text: str, event_name: str = "") -> str:
    """每次提交前调用 OpenAI 兼容大模型，把成果原文重写成一句精简、措辞新鲜的心得。"""
    base_url = str(llm_cfg.get("base_url") or "").strip().rstrip("/")
    api_key = str(llm_cfg.get("api_key") or "").strip()
    model = str(llm_cfg.get("model") or "").strip()
    if not base_url or not api_key or not model:
        raise RuntimeError("未配置大模型的 Base URL / API Key / 模型名称，无法重写军训成果")
    src = str(source_text or "").strip()
    if not src:
        raise RuntimeError("缺少要重写的成果原文")
    last_error = ""
    for _attempt in range(3):
        resp = requests.post(
            f"{base_url}/chat/completions",
            headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"},
            json={
                "model": model,
                "temperature": 1.0,
                # 推理型模型（如 deepseek-flash）会先消耗 reasoning_tokens，
                # 上限太小会把额度全花在思考上、正文为空；给足并带重试。
                "max_tokens": 800,
                "messages": [
                    {"role": "system", "content": ACHIEVEMENT_REWRITE_PROMPT},
                    {"role": "user", "content": f"活动：{event_name or '军训'}\n原文：{src}"},
                ],
            },
            timeout=60,
        )
        if resp.status_code >= 400:
            raise RuntimeError(f"AI 重写成果失败 HTTP {resp.status_code}: {resp.text[:200]}")
        try:
            body = resp.json()
            choice = body["choices"][0]
            content = choice["message"].get("content") or ""
            result = _clean_achievement_text(content)
        except Exception as exc:
            last_error = f"响应格式异常: {exc}"
            continue
        if len(result) >= 6:
            return result
        last_error = f"模型未返回正文（finish_reason={choice.get('finish_reason')}，content={str(content)[:40]!r}）"
    raise RuntimeError(f"AI 重写成果失败（已重试 3 次）：{last_error}")


# ---------------------------------------------------------------------------
# GUI 应用主类
# ---------------------------------------------------------------------------
class ZspjGuiApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("综合素质评价 AI 智能批量上传工具")
        self.root.geometry("1180x780")
        self.root.minsize(1020, 680)
        self.root.configure(bg=COLORS["bg"])

        self.tasks: list[dict[str, Any]] = []
        self.valid_file_set: set[str] = set()
        self.captured_categories: dict[str, dict[str, str]] = {}
        # 页面 sessionStorage 与请求里见到的全部参数（原样保存，方便排查/兜底）
        self.captured_all_params: dict[str, str] = {}
        self.captured_branch_id = ""
        self._capture_stop = threading.Event()
        self._show_key = False

        # 账号变量
        self.v_cookie = tk.StringVar()
        self.v_token = tk.StringVar()
        self.v_user_id = tk.StringVar()
        self.v_target_user_id = tk.StringVar()
        self.v_school_id = tk.StringVar()
        self.v_system_id = tk.StringVar()
        self.v_region_id = tk.StringVar(value="620000")
        self.v_grade = tk.StringVar(value="1012025")
        self.v_grade_id = tk.StringVar(value="1012025")
        self.v_stage = tk.StringVar(value="1")
        self.v_term_id = tk.StringVar(value="3")
        self.v_term_type = tk.StringVar(value="1")
        self.v_year_id = tk.StringVar(value="102")
        self.v_event_holder_type = tk.StringVar(value="2")
        self.v_action_state = tk.StringVar(value="1")

        # 大模型变量
        self.v_llm_url = tk.StringVar(value="https://api.openai.com/v1")
        self.v_llm_key = tk.StringVar()
        self.v_llm_model = tk.StringVar(value="gpt-4o-mini")

        # 动态补充信息变量
        self.v_teacher = tk.StringVar()
        self.v_parent = tk.StringVar()
        self.v_community = tk.StringVar()
        self.v_class = tk.StringVar()

        # 分析与上传变量
        self.v_proof_dir = tk.StringVar()
        self.v_list_file = tk.StringVar()
        self.v_max_photos = tk.IntVar(value=2)
        self.v_extra_req = tk.StringVar()
        self.v_builtin_profile = tk.StringVar(value=next(iter(BUILTIN_PROFILES), ""))
        self.v_status = tk.StringVar(value="就绪 — 请先在「账号与抓参」抓取或填写配置")
        self._history_window: tk.Toplevel | None = None
        self._history_tree: ttk.Treeview | None = None
        self._history_records: list[dict[str, Any]] = []
        self._last_profile_name = ""
        self._last_photo_dir = ""

        self._setup_styles()
        self._build_layout()
        self._load_profile_silent()
        self._switch_page("account")

    # ---------------- 样式与布局 ----------------
    def _setup_styles(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure(".", font=(FONT_FAMILY, 9), background=COLORS["bg"], foreground=COLORS["text"])
        style.configure("TFrame", background=COLORS["bg"])
        style.configure("Card.TFrame", background=COLORS["card"])
        style.configure("TLabel", background=COLORS["card"], foreground=COLORS["text"])
        style.configure("Muted.TLabel", background=COLORS["card"], foreground=COLORS["muted"], font=(FONT_FAMILY, 8))
        style.configure("PageTitle.TLabel", background=COLORS["bg"], foreground=COLORS["text"], font=(FONT_FAMILY, 16, "bold"))
        style.configure("PageSub.TLabel", background=COLORS["bg"], foreground=COLORS["muted"], font=(FONT_FAMILY, 9))
        style.configure("CardTitle.TLabel", background=COLORS["card"], foreground=COLORS["text"], font=(FONT_FAMILY, 11, "bold"))

        style.configure(
            "Primary.TButton",
            background=COLORS["primary"],
            foreground="#FFFFFF",
            borderwidth=0,
            padding=(14, 7),
            font=(FONT_FAMILY, 9, "bold"),
        )
        style.map("Primary.TButton", background=[("active", COLORS["primary_hover"])])

        style.configure(
            "Success.TButton",
            background=COLORS["success"],
            foreground="#FFFFFF",
            borderwidth=0,
            padding=(14, 7),
            font=(FONT_FAMILY, 9, "bold"),
        )
        style.map("Success.TButton", background=[("active", "#047857")])

        style.configure(
            "Ghost.TButton",
            background="#E2E8F0",
            foreground=COLORS["text"],
            borderwidth=0,
            padding=(10, 6),
        )
        style.map("Ghost.TButton", background=[("active", "#CBD5E1")])

        style.configure(
            "Danger.TButton",
            background="#FEE2E2",
            foreground=COLORS["danger"],
            borderwidth=0,
            padding=(10, 6),
        )
        style.map("Danger.TButton", background=[("active", "#FECACA")])

        style.configure(
            "Treeview",
            background=COLORS["card"],
            fieldbackground=COLORS["card"],
            foreground=COLORS["text"],
            rowheight=28,
            borderwidth=0,
        )
        style.configure(
            "Treeview.Heading",
            background="#F1F5F9",
            foreground=COLORS["text"],
            font=(FONT_FAMILY, 9, "bold"),
            relief="flat",
            padding=(6, 6),
        )
        style.map("Treeview", background=[("selected", "#E0E7FF")], foreground=[("selected", COLORS["text"])])

    def _build_layout(self) -> None:
        # 左侧导航栏
        self.sidebar = tk.Frame(self.root, bg=COLORS["sidebar"], width=220)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        brand = tk.Frame(self.sidebar, bg=COLORS["sidebar"], pady=24, padx=20)
        brand.pack(fill="x")
        tk.Label(
            brand, text="综素评价助手", bg=COLORS["sidebar"], fg="#FFFFFF",
            font=(FONT_FAMILY, 14, "bold"), anchor="w"
        ).pack(fill="x")
        tk.Label(
            brand, text="GSedu AI Uploader", bg=COLORS["sidebar"], fg="#94A3B8",
            font=(FONT_FAMILY, 9), anchor="w"
        ).pack(fill="x", pady=(2, 0))

        self.nav_buttons: dict[str, tk.Button] = {}
        nav_items = [
            ("account", "  账号与自动抓参"),
            ("llm", "  大模型 API 配置"),
            ("workspace", "  智能分析与上传"),
            ("tutorial", "  使用与取参教程"),
        ]
        for key, text in nav_items:
            btn = tk.Button(
                self.sidebar,
                text=text,
                anchor="w",
                bd=0,
                relief="flat",
                cursor="hand2",
                padx=20,
                pady=12,
                font=(FONT_FAMILY, 10),
                bg=COLORS["sidebar"],
                fg=COLORS["sidebar_text"],
                activebackground=COLORS["sidebar_hover"],
                activeforeground="#FFFFFF",
                command=lambda k=key: self._switch_page(k),
            )
            btn.pack(fill="x", pady=2, padx=10)
            self.nav_buttons[key] = btn

        # 底部安全提醒
        tip = tk.Label(
            self.sidebar,
            text="本地配置 user_profile.json\n含个人凭证，切勿外传",
            bg=COLORS["sidebar"],
            fg="#64748B",
            font=(FONT_FAMILY, 8),
            justify="left",
            padx=20,
            pady=18,
        )
        tip.pack(side="bottom", fill="x")

        # 右侧主内容区
        right = tk.Frame(self.root, bg=COLORS["bg"])
        right.pack(side="left", fill="both", expand=True)

        self.container = tk.Frame(right, bg=COLORS["bg"])
        self.container.pack(fill="both", expand=True, padx=24, pady=(18, 8))

        # 底部状态栏
        status_bar = tk.Frame(right, bg=COLORS["card"], height=34, highlightbackground=COLORS["border"], highlightthickness=1)
        status_bar.pack(side="bottom", fill="x")
        status_bar.pack_propagate(False)
        tk.Label(
            status_bar, textvariable=self.v_status, bg=COLORS["card"], fg=COLORS["muted"],
            font=(FONT_FAMILY, 8), anchor="w", padx=16
        ).pack(side="left", fill="y")
        self.progress = ttk.Progressbar(status_bar, mode="indeterminate", length=160)
        self.progress.pack(side="right", padx=16, pady=6)

        self.pages: dict[str, tk.Frame] = {
            "account": self._build_account_page(),
            "llm": self._build_llm_page(),
            "workspace": self._build_workspace_page(),
            "tutorial": self._build_tutorial_page(),
        }

    def _make_card(self, parent: tk.Widget, title: str | None = None, pady: tuple[int, int] = (0, 12)) -> tk.Frame:
        card = tk.Frame(parent, bg=COLORS["card"], highlightbackground=COLORS["border"], highlightthickness=1, padx=18, pady=14)
        card.pack(fill="x", pady=pady)
        if title:
            ttk.Label(card, text=title, style="CardTitle.TLabel").pack(anchor="w", pady=(0, 10))
        return card

    def _make_entry(self, parent: tk.Widget, var: tk.StringVar, show: str = "") -> tk.Entry:
        return tk.Entry(
            parent,
            textvariable=var,
            show=show,
            bg=COLORS["input_bg"],
            fg=COLORS["text"],
            relief="flat",
            highlightbackground=COLORS["border"],
            highlightcolor=COLORS["primary"],
            highlightthickness=1,
            font=(FONT_FAMILY, 9),
        )

    def _switch_page(self, key: str) -> None:
        for k, frame in self.pages.items():
            frame.pack_forget()
            btn = self.nav_buttons[k]
            if k == key:
                btn.configure(bg=COLORS["sidebar_active"], fg="#FFFFFF")
            else:
                btn.configure(bg=COLORS["sidebar"], fg=COLORS["sidebar_text"])
        self.pages[key].pack(fill="both", expand=True)

    # ---------------- 页面 1：账号与自动抓参 ----------------
    def _build_account_page(self) -> tk.Frame:
        page = tk.Frame(self.container, bg=COLORS["bg"])
        ttk.Label(page, text="账号配置与自动抓参", style="PageTitle.TLabel").pack(anchor="w")
        ttk.Label(
            page,
            text="点击下方按钮启动浏览器（已绕过网站的自动化检测），登录后自动抓取并持续更新全部参数（空值不覆盖已有值）",
            style="PageSub.TLabel",
        ).pack(anchor="w", pady=(2, 14))

        # 自动抓参卡片
        cap_card = self._make_card(page, "一键自动抓参（已隐藏自动化指纹，可正常登录）")
        btn_row = tk.Frame(cap_card, bg=COLORS["card"])
        btn_row.pack(fill="x")
        self.btn_capture = ttk.Button(
            btn_row,
            text="启动浏览器并自动抓参",
            style="Primary.TButton",
            command=self._start_auto_capture,
        )
        self.btn_capture.pack(side="left")
        self.btn_stop_capture = ttk.Button(
            btn_row,
            text="停止监听",
            style="Ghost.TButton",
            command=self._stop_auto_capture,
            state="disabled",
        )
        self.btn_stop_capture.pack(side="left", padx=(8, 0))
        ttk.Button(
            btn_row, text="保存配置到本地", style="Success.TButton", command=self._save_profile_manual
        ).pack(side="right")

        # 捕获状态徽章（分两行显示，避免横向溢出）
        pill_wrap = tk.Frame(cap_card, bg=COLORS["card"])
        pill_wrap.pack(fill="x", pady=(10, 0))
        self.status_pills: dict[str, tk.Label] = {}
        pill_rows = [
            ("Cookie", "token", "UserID", "SchoolID", "SystemID", "targetUserID", "EducationStage"),
            ("Grade", "gradeID", "termID", "termType", "yearID", "eventHolderType", "actionState", "branchID"),
        ]
        for row_fields in pill_rows:
            row_frame = tk.Frame(pill_wrap, bg=COLORS["card"])
            row_frame.pack(fill="x", pady=2)
            for field in row_fields:
                lbl = tk.Label(
                    row_frame, text=f"○ {field}", bg="#F1F5F9", fg=COLORS["muted"],
                    font=(FONT_FAMILY, 8, "bold"), padx=8, pady=3
                )
                lbl.pack(side="left", padx=(0, 6))
                self.status_pills[field] = lbl

        self.capture_log = tk.Label(
            cap_card,
            text="提示：需先安装 Playwright（pip install playwright）。抓参过程不会保存你的密码；登录状态会保存在 browser_profile 目录，下次通常无需重新登录。",
            bg=COLORS["card"], fg=COLORS["muted"], font=(FONT_FAMILY, 8), anchor="w", justify="left"
        )
        self.capture_log.pack(fill="x", pady=(10, 0))

        # 基础参数表单卡片
        form = self._make_card(page, "基础参数明细（自动填充，也可手动修改）")
        grid = tk.Frame(form, bg=COLORS["card"])
        grid.pack(fill="x")
        grid.columnconfigure(1, weight=1)
        grid.columnconfigure(3, weight=1)

        rows_full = [
            ("Cookie", self.v_cookie),
            ("token", self.v_token),
        ]
        r = 0
        for label, var in rows_full:
            ttk.Label(grid, text=label).grid(row=r, column=0, sticky="w", pady=5, padx=(0, 10))
            self._make_entry(grid, var).grid(row=r, column=1, columnspan=3, sticky="ew", pady=5, ipady=4)
            r += 1

        pairs = [
            ("UserID", self.v_user_id, "targetUserID", self.v_target_user_id),
            ("SchoolID", self.v_school_id, "SystemID", self.v_system_id),
            ("RegionID", self.v_region_id, "EducationStage", self.v_stage),
            ("Grade", self.v_grade, "gradeID", self.v_grade_id),
            ("termID", self.v_term_id, "termType", self.v_term_type),
            ("yearID", self.v_year_id, "eventHolderType", self.v_event_holder_type),
            ("actionState", self.v_action_state, None, None),
        ]
        for l1, v1, l2, v2 in pairs:
            ttk.Label(grid, text=l1).grid(row=r, column=0, sticky="w", pady=5, padx=(0, 10))
            self._make_entry(grid, v1).grid(row=r, column=1, sticky="ew", pady=5, padx=(0, 18), ipady=4)
            if l2 and v2 is not None:
                ttk.Label(grid, text=l2).grid(row=r, column=2, sticky="w", pady=5, padx=(0, 10))
                self._make_entry(grid, v2).grid(row=r, column=3, sticky="ew", pady=5, ipady=4)
            r += 1

        return page

    # ---------------- 页面 2：大模型 API 配置 ----------------
    def _build_llm_page(self) -> tk.Frame:
        page = tk.Frame(self.container, bg=COLORS["bg"])
        ttk.Label(page, text="大模型 API 配置", style="PageTitle.TLabel").pack(anchor="w")
        ttk.Label(page, text="绑定任意 OpenAI 兼容接口（/chat/completions），用于自动分析照片与活动参数", style="PageSub.TLabel").pack(anchor="w", pady=(2, 14))

        preset_card = self._make_card(page, "快速填入常用平台")
        p_row = tk.Frame(preset_card, bg=COLORS["card"])
        p_row.pack(fill="x")
        for name, (url, model) in LLM_PRESETS.items():
            ttk.Button(
                p_row, text=name, style="Ghost.TButton",
                command=lambda u=url, m=model: (self.v_llm_url.set(u), self.v_llm_model.set(m))
            ).pack(side="left", padx=(0, 8))

        card = self._make_card(page, "接口参数")
        g = tk.Frame(card, bg=COLORS["card"])
        g.pack(fill="x")
        g.columnconfigure(1, weight=1)

        ttk.Label(g, text="API Base URL").grid(row=0, column=0, sticky="w", pady=8, padx=(0, 12))
        self._make_entry(g, self.v_llm_url).grid(row=0, column=1, columnspan=2, sticky="ew", pady=8, ipady=5)

        ttk.Label(g, text="API Key").grid(row=1, column=0, sticky="w", pady=8, padx=(0, 12))
        self.key_entry = self._make_entry(g, self.v_llm_key, show="•")
        self.key_entry.grid(row=1, column=1, sticky="ew", pady=8, ipady=5)
        ttk.Button(g, text="显示/隐藏", style="Ghost.TButton", command=self._toggle_api_key).grid(row=1, column=2, padx=(8, 0))

        ttk.Label(g, text="模型名称 (model)").grid(row=2, column=0, sticky="w", pady=8, padx=(0, 12))
        self._make_entry(g, self.v_llm_model).grid(row=2, column=1, columnspan=2, sticky="ew", pady=8, ipady=5)

        act = tk.Frame(card, bg=COLORS["card"])
        act.pack(fill="x", pady=(12, 0))
        ttk.Button(act, text="测试连接", style="Primary.TButton", command=self._test_llm).pack(side="left")
        ttk.Button(act, text="保存到本地配置", style="Success.TButton", command=self._save_profile_manual).pack(side="left", padx=(10, 0))
        return page

    # ---------------- 页面 3：智能分析与上传 ----------------
    def _build_workspace_page(self) -> tk.Frame:
        page = tk.Frame(self.container, bg=COLORS["bg"])
        ttk.Label(page, text="智能分析与一键上传", style="PageTitle.TLabel").pack(anchor="w")
        ttk.Label(page, text="可加载内置提交配置直接勾选提交，也可选择证明材料文件夹用 AI 自动分析；每次分析结果都会自动保存到历史", style="PageSub.TLabel").pack(anchor="w", pady=(2, 10))

        # 内置提交配置卡片
        prof_card = self._make_card(page, "内置提交配置（加载后勾选提交；军训提交时自动用 AI 重写成果）", pady=(0, 10))
        prof_row = tk.Frame(prof_card, bg=COLORS["card"])
        prof_row.pack(fill="x")
        ttk.Label(prof_row, text="配置文件:").pack(side="left")
        self.profile_combo = ttk.Combobox(
            prof_row,
            textvariable=self.v_builtin_profile,
            values=list(BUILTIN_PROFILES.keys()),
            state="readonly",
            width=20,
        )
        self.profile_combo.pack(side="left", padx=(6, 8))
        ttk.Button(prof_row, text="加载配置", style="Primary.TButton", command=self._load_builtin_profile).pack(side="left")
        ttk.Label(
            prof_row,
            text="首次加载会自动解压随程序附带的 profiles\\兰州二中高二.zip 或 兰州二中高一.zip，并列出全部活动条目",
            style="Muted.TLabel",
        ).pack(side="left", padx=(12, 0))

        # 顶部输入卡片
        in_card = self._make_card(page, pady=(0, 10))
        g = tk.Frame(in_card, bg=COLORS["card"])
        g.pack(fill="x")
        g.columnconfigure(1, weight=1)

        ttk.Label(g, text="证明材料总文件夹").grid(row=0, column=0, sticky="w", pady=4, padx=(0, 10))
        self._make_entry(g, self.v_proof_dir).grid(row=0, column=1, sticky="ew", pady=4, ipady=4)
        ttk.Button(g, text="浏览...", style="Ghost.TButton", command=self._pick_proof_dir).grid(row=0, column=2, padx=(8, 0))

        ttk.Label(g, text="清单文件（可选）").grid(row=1, column=0, sticky="w", pady=4, padx=(0, 10))
        self._make_entry(g, self.v_list_file).grid(row=1, column=1, sticky="ew", pady=4, ipady=4)
        ttk.Button(g, text="选择文件...", style="Ghost.TButton", command=self._pick_list_file).grid(row=1, column=2, padx=(8, 0))

        ttk.Label(g, text="或直接粘贴活动清单").grid(row=2, column=0, sticky="nw", pady=6, padx=(0, 10))
        self.txt_items = scrolledtext.ScrolledText(
            g, height=4, bg=COLORS["input_bg"], fg=COLORS["text"], relief="flat",
            highlightbackground=COLORS["border"], highlightthickness=1, font=(FONT_FAMILY, 9)
        )
        self.txt_items.grid(row=2, column=1, columnspan=2, sticky="ew", pady=4)

        opt = tk.Frame(in_card, bg=COLORS["card"])
        opt.pack(fill="x", pady=(6, 0))
        ttk.Label(opt, text="每项最多照片数:").pack(side="left")
        ttk.Spinbox(opt, from_=1, to=9, width=4, textvariable=self.v_max_photos).pack(side="left", padx=(6, 16))
        ttk.Label(opt, text="补充要求:").pack(side="left")
        self._make_entry(opt, self.v_extra_req).pack(side="left", fill="x", expand=True, padx=(6, 12), ipady=4)
        ttk.Button(opt, text="AI 自动分析", style="Primary.TButton", command=self._start_ai_analyze).pack(side="right")

        # 动态个人信息条
        dyn_card = self._make_card(page, "动态补充信息（用于替换“班主任姓名 / 家长姓名 / XXX小区 / 班级”）", pady=(0, 10))
        d = tk.Frame(dyn_card, bg=COLORS["card"])
        d.pack(fill="x")
        for col, (lbl, var) in enumerate([
            ("班主任姓名", self.v_teacher),
            ("家长姓名", self.v_parent),
            ("小区名称", self.v_community),
            ("班级(如高一（7）班)", self.v_class),
        ]):
            ttk.Label(d, text=lbl).pack(side="left", padx=(0 if col == 0 else 10, 4))
            self._make_entry(d, var).pack(side="left", fill="x", expand=True, ipady=3)
        ttk.Button(d, text="批量应用到清单", style="Ghost.TButton", command=self._apply_dynamic_info).pack(side="left", padx=(10, 0))

        # 结果表格卡片
        tbl_card = tk.Frame(page, bg=COLORS["card"], highlightbackground=COLORS["border"], highlightthickness=1, padx=14, pady=12)
        tbl_card.pack(fill="both", expand=True)

        cols = ("check", "idx", "cat", "name", "date", "time", "count", "certifier", "org", "files", "note")
        self.tree = ttk.Treeview(tbl_card, columns=cols, show="headings", selectmode="extended")
        headings = [
            ("check", "选", 34),
            ("idx", "#", 36),
            ("cat", "活动类型", 78),
            ("name", "活动名称", 240),
            ("date", "时间", 88),
            ("time", "时长", 48),
            ("count", "次数", 46),
            ("certifier", "证明人", 74),
            ("org", "认证机构", 130),
            ("files", "附件", 60),
            ("note", "备注", 150),
        ]
        for key, text, width in headings:
            self.tree.heading(key, text=text)
            self.tree.column(
                key,
                width=width,
                anchor="center" if key == "check" else ("w" if key in ("name", "org", "note") else "center"),
            )
        self.tree.bind("<Button-1>", self._on_tree_click)
        self.tree.bind("<space>", self._on_tree_space)
        self.tree.bind("<Double-1>", self._on_tree_double_click)
        ttk.Label(
            tbl_card,
            text="提示：双击某行的「附件」列可以添加 / 删除照片；勾选军训后点上传/预览，每次都会用 AI 精简重写「成果呈现形式」",
            style="Muted.TLabel",
        ).pack(anchor="w", pady=(4, 0))

        vsb = ttk.Scrollbar(tbl_card, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="top", fill="both", expand=True)
        vsb.place(relx=1.0, rely=0.0, relheight=0.84, anchor="ne")

        # 表格底部操作栏
        bar = tk.Frame(tbl_card, bg=COLORS["card"])
        bar.pack(fill="x", pady=(10, 0))
        ttk.Button(bar, text="移除选中项", style="Danger.TButton", command=self._remove_selected_tasks).pack(side="left")
        ttk.Button(bar, text="全选", style="Ghost.TButton", command=lambda: self._set_all_selected(True)).pack(side="left", padx=(8, 0))
        ttk.Button(bar, text="全不选", style="Ghost.TButton", command=lambda: self._set_all_selected(False)).pack(side="left", padx=(4, 0))
        ttk.Button(bar, text="导出 JSON", style="Ghost.TButton", command=self._export_tasks_json).pack(side="left", padx=(8, 0))
        ttk.Button(bar, text="保存当前结果", style="Ghost.TButton", command=self._save_current_to_history).pack(side="left", padx=(8, 0))
        ttk.Button(bar, text="历史记录", style="Primary.TButton", command=self._open_history_window).pack(side="left", padx=(8, 0))
        ttk.Button(bar, text="Dry-run 预览", style="Ghost.TButton", command=lambda: self._start_upload(dry_run=True)).pack(side="right", padx=(8, 0))
        ttk.Button(bar, text="一键上传并提交公示", style="Success.TButton", command=lambda: self._start_upload(dry_run=False)).pack(side="right")

        return page

    # ---------------- 页面 4：使用教程 ----------------
    def _build_tutorial_page(self) -> tk.Frame:
        page = tk.Frame(self.container, bg=COLORS["bg"])
        ttk.Label(page, text="使用与获取参数教程", style="PageTitle.TLabel").pack(anchor="w")
        ttk.Label(page, text="包含从 www.gsedu.cn 自动抓参步骤、手动 F12 备用方法及 API Key 配置说明", style="PageSub.TLabel").pack(anchor="w", pady=(2, 14))

        card = tk.Frame(page, bg=COLORS["card"], highlightbackground=COLORS["border"], highlightthickness=1, padx=16, pady=14)
        card.pack(fill="both", expand=True)
        txt = scrolledtext.ScrolledText(
            card, bg=COLORS["card"], fg=COLORS["text"], relief="flat",
            font=(FONT_FAMILY, 9), wrap="word", padx=6, pady=6
        )
        txt.pack(fill="both", expand=True)
        txt.insert("1.0", TUTORIAL_TEXT.strip())
        txt.configure(state="disabled")
        return page

    # ---------------- 配置读写 ----------------
    def _collect_profile(self) -> dict[str, Any]:
        return {
            "cookie": self.v_cookie.get().strip(),
            "token": self.v_token.get().strip(),
            "user_id": self.v_user_id.get().strip(),
            "target_user_id": self.v_target_user_id.get().strip() or self.v_user_id.get().strip(),
            "school_id": self.v_school_id.get().strip(),
            "system_id": self.v_system_id.get().strip(),
            "region_id": self.v_region_id.get().strip() or "620000",
            "grade": self.v_grade.get().strip() or "1012025",
            "grade_id": self.v_grade_id.get().strip() or self.v_grade.get().strip() or "1012025",
            "branch_id": self.captured_branch_id,
            "education_stage": self.v_stage.get().strip() or "1",
            "term_id": int(self.v_term_id.get().strip() or 3),
            "term_type": int(self.v_term_type.get().strip() or 1),
            "year_id": int(self.v_year_id.get().strip() or 102),
            "event_holder_type": int(self.v_event_holder_type.get().strip() or 2),
            "action_state": int(self.v_action_state.get().strip() or 1),
            "captured_params": dict(self.captured_all_params),
            "captured_categories": dict(self.captured_categories),
            "llm": {
                "base_url": self.v_llm_url.get().strip().rstrip("/"),
                "api_key": self.v_llm_key.get().strip(),
                "model": self.v_llm_model.get().strip(),
            },
            "defaults": {
                "teacher_name": self.v_teacher.get().strip(),
                "parent_name": self.v_parent.get().strip(),
                "community_name": self.v_community.get().strip(),
                "class_name": self.v_class.get().strip(),
            },
        }

    def _load_profile_silent(self) -> None:
        if not PROFILE_PATH.exists():
            return
        try:
            data = json.loads(PROFILE_PATH.read_text(encoding="utf-8"))
        except Exception:
            return
        self.v_cookie.set(data.get("cookie", ""))
        self.v_token.set(data.get("token", ""))
        self.v_user_id.set(data.get("user_id", ""))
        self.v_target_user_id.set(data.get("target_user_id", data.get("user_id", "")))
        self.v_school_id.set(data.get("school_id", ""))
        self.v_system_id.set(data.get("system_id", ""))
        self.v_region_id.set(str(data.get("region_id", "620000")))
        self.v_grade.set(str(data.get("grade", "1012025")))
        self.v_grade_id.set(str(data.get("grade_id", data.get("grade", "1012025"))))
        self.v_stage.set(str(data.get("education_stage", "1")))
        self.captured_branch_id = str(data.get("branch_id", "") or "")
        self.v_term_id.set(str(data.get("term_id", "3")))
        self.v_term_type.set(str(data.get("term_type", "1")))
        self.v_year_id.set(str(data.get("year_id", "102")))
        self.v_event_holder_type.set(str(data.get("event_holder_type", "2")))
        self.v_action_state.set(str(data.get("action_state", "1")))
        params = data.get("captured_params") or {}
        if isinstance(params, dict):
            self.captured_all_params = {
                str(k): str(v) for k, v in params.items() if v is not None and str(v) != ""
            }
        cats = data.get("captured_categories") or {}
        if isinstance(cats, dict):
            self.captured_categories = {
                str(k): v for k, v in cats.items() if isinstance(v, dict)
            }

        llm = data.get("llm") or {}
        if llm.get("base_url"):
            self.v_llm_url.set(llm["base_url"])
        if llm.get("api_key"):
            self.v_llm_key.set(llm["api_key"])
        if llm.get("model"):
            self.v_llm_model.set(llm["model"])

        defaults = data.get("defaults") or {}
        self.v_teacher.set(defaults.get("teacher_name", ""))
        self.v_parent.set(defaults.get("parent_name", ""))
        self.v_community.set(defaults.get("community_name", ""))
        self.v_class.set(defaults.get("class_name", ""))

        self._refresh_pills()
        self.v_status.set(f"已自动加载本地配置: {PROFILE_PATH.resolve()}")

    def _save_profile_manual(self) -> None:
        try:
            profile = self._collect_profile()
            PROFILE_PATH.write_text(json.dumps(profile, ensure_ascii=False, indent=2), encoding="utf-8")
            self._refresh_pills()
            self.v_status.set(f"已保存到 {PROFILE_PATH.resolve()}")
            messagebox.showinfo("保存成功", f"配置已保存到本地：\n{PROFILE_PATH.resolve()}\n\n注意：请勿把此文件分享给他人。")
        except Exception as exc:
            messagebox.showerror("保存失败", str(exc))

    def _refresh_pills(self) -> None:
        mapping = {
            "Cookie": bool(self.v_cookie.get().strip()),
            "token": bool(self.v_token.get().strip()),
            "UserID": bool(self.v_user_id.get().strip()),
            "SchoolID": bool(self.v_school_id.get().strip()),
            "SystemID": bool(self.v_system_id.get().strip()),
            "EducationStage": bool(self.v_stage.get().strip()),
            "Grade": bool(self.v_grade.get().strip()),
            "gradeID": bool(self.v_grade_id.get().strip()),
            "targetUserID": bool(self.v_target_user_id.get().strip()),
            "termID": bool(self.v_term_id.get().strip()),
            "termType": bool(self.v_term_type.get().strip()),
            "yearID": bool(self.v_year_id.get().strip()),
            "eventHolderType": bool(self.v_event_holder_type.get().strip()),
            "actionState": bool(self.v_action_state.get().strip()),
            "branchID": bool(self.captured_branch_id.strip()),
        }
        for name, ok in mapping.items():
            lbl = self.status_pills.get(name)
            if not lbl:
                continue
            if ok:
                lbl.configure(text=f"● {name}", bg="#D1FAE5", fg=COLORS["success"])
            else:
                lbl.configure(text=f"○ {name}", bg="#F1F5F9", fg=COLORS["muted"])

    def _toggle_api_key(self) -> None:
        self._show_key = not self._show_key
        self.key_entry.configure(show="" if self._show_key else "•")

    # ---------------- 自动抓参（Playwright） ----------------
    def _start_auto_capture(self) -> None:
        try:
            import playwright  # noqa: F401
        except ImportError:
            messagebox.showwarning(
                "缺少 Playwright",
                "自动抓参功能需要安装 Playwright：\n\n"
                "  pip install playwright\n\n"
                "安装完成后重新点击本按钮即可（会优先调用系统自带 Edge / Chrome）。"
            )
            return

        self._capture_stop.clear()
        self.btn_capture.configure(state="disabled")
        self.btn_stop_capture.configure(state="normal")
        self.capture_log.configure(text="正在启动浏览器（已隐藏自动化特征、跳过 debugger 断点）并持续监听全部参数，打开 https://www.gsedu.cn ...")
        self.v_status.set("浏览器监听中：请在弹出的窗口登录并跳转到综合素质评价页面")
        self.progress.start(12)
        threading.Thread(target=self._capture_worker, daemon=True).start()

    def _stop_auto_capture(self) -> None:
        self._capture_stop.set()
        self.v_status.set("正在停止浏览器监听...")

    def _capture_worker(self) -> None:
        from playwright.sync_api import sync_playwright

        def post_ui(fn) -> None:
            self.root.after(0, fn)

        captured_fields: set[str] = set()
        required_fields = {"Cookie", "token", "UserID", "SchoolID", "SystemID"}
        all_fields = set(CAPTURE_PILL_FIELDS)

        field_vars = {
            "token": self.v_token,
            "UserID": self.v_user_id,
            "targetUserID": self.v_target_user_id,
            "SchoolID": self.v_school_id,
            "SystemID": self.v_system_id,
            "RegionID": self.v_region_id,
            "Grade": self.v_grade,
            "gradeID": self.v_grade_id,
            "EducationStage": self.v_stage,
            "termID": self.v_term_id,
            "termType": self.v_term_type,
            "yearID": self.v_year_id,
            "eventHolderType": self.v_event_holder_type,
            "actionState": self.v_action_state,
        }

        def normalize_value(value: Any) -> str:
            if value is None:
                return ""
            text = str(value).strip()
            if text in ("undefined", "null", "None"):
                return ""
            return text

        def render_capture_log() -> None:
            got = captured_fields & all_fields
            names = ", ".join(sorted(got)) or "等待登录..."
            self.capture_log.configure(
                text=f"已捕获配置参数 {len(got)}/{len(all_fields)}：{names}；"
                     f"全部参数 {len(self.captured_all_params)} 项、活动分类 {len(self.captured_categories)} 个，"
                     f"持续监听中..."
            )

        def apply_values(values: dict[str, Any], storage: dict[str, Any] | None = None) -> None:
            """在 UI 线程里写入抓到的全部参数；空值不覆盖已有值，持续监听时保持最新。"""
            if storage:
                for raw_key, raw_value in storage.items():
                    text = normalize_value(raw_value)
                    if text:
                        self.captured_all_params[str(raw_key)] = text
            for key, value in values.items():
                text = normalize_value(value)
                if not text:
                    continue
                if key == "Cookie":
                    self.v_cookie.set(text)
                    captured_fields.add("Cookie")
                    self.captured_all_params["Cookie"] = text
                elif key == "branchID":
                    self.captured_branch_id = text
                    captured_fields.add("branchID")
                    self.captured_all_params["branchID"] = text
                elif key in field_vars:
                    field_vars[key].set(text)
                    if key in all_fields:
                        captured_fields.add(key)
                    self.captured_all_params[key] = text
                else:
                    self.captured_all_params[str(key)] = text
            if values.get("eventCategoryName") and values.get("eventCategoryID"):
                self.captured_categories[str(values["eventCategoryName"])] = {
                    "event_category_id": str(values["eventCategoryID"])
                }
            self._refresh_pills()
            render_capture_log()

        def values_from_storage(storage: dict[str, Any]) -> dict[str, str]:
            def pick(*keys: str) -> str:
                for key in keys:
                    text = normalize_value(storage.get(key))
                    if text:
                        return text
                return ""

            picked = [
                ("token", pick("token")),
                ("UserID", pick("UserID")),
                ("targetUserID", pick("targetUserID")),
                ("SchoolID", pick("schoolID", "SchoolID")),
                ("SystemID", pick("systemID", "SystemID")),
                ("RegionID", pick("RegionID")),
                ("Grade", pick("grade")),
                ("gradeID", pick("gradeID")),
                ("EducationStage", pick("EducationStage")),
                ("termID", pick("session_termID", "termID")),
                ("termType", pick("termType", "session_termType")),
                ("yearID", pick("yearID", "session_yearID")),
                ("eventHolderType", pick("eventHolderType")),
                ("actionState", pick("actionState")),
                ("branchID", pick("branchID")),
            ]
            return {k: v for k, v in picked if v}

        storage_script = (
            "() => { const out = {}; for (let i = 0; i < window.sessionStorage.length; i++) {"
            " const k = window.sessionStorage.key(i);"
            " if (k !== null) { out[k] = window.sessionStorage.getItem(k); } }"
            " return out; }"
        )

        try:
            with sync_playwright() as p:
                BROWSER_PROFILE_DIR.mkdir(parents=True, exist_ok=True)
                context = None
                last_error: Exception | None = None
                for channel in ("msedge", "chrome", None):
                    try:
                        options: dict[str, Any] = {
                            "user_data_dir": str(BROWSER_PROFILE_DIR),
                            "headless": False,
                            "viewport": {"width": 1360, "height": 840},
                            "locale": "zh-CN",
                            "ignore_default_args": ["--enable-automation"],
                            "args": [
                                "--disable-blink-features=AutomationControlled",
                                "--no-first-run",
                                "--no-default-browser-check",
                                "--disable-infobars",
                            ],
                        }
                        if channel:
                            options["channel"] = channel
                        context = p.chromium.launch_persistent_context(**options)
                        break
                    except Exception as exc:
                        last_error = exc
                        continue
                if context is None:
                    raise RuntimeError(
                        "未能启动 Edge/Chrome/Chromium：\n"
                        f"{last_error}\n\n"
                        "如果上一次的浏览器窗口还开着，请先把它全部关掉再重试；"
                        "也可以执行: playwright install chromium"
                    )

                # 在所有页面脚本之前注入，隐藏常见的自动化特征
                context.add_init_script(STEALTH_INIT_SCRIPT)

                cdp_sessions: list[Any] = []
                armed_pages: dict[int, Any] = {}

                def arm_page(target) -> None:
                    """给页面挂上 CDP 会话，并跳过所有 debugger 暂停点。"""
                    try:
                        key = id(target)
                        if armed_pages.get(key) is target or target.is_closed():
                            return
                        armed_pages[key] = target
                        cdp = context.new_cdp_session(target)
                        cdp_sessions.append(cdp)
                        try:
                            cdp.send("Debugger.enable")
                        except Exception:
                            pass
                        cdp.send("Debugger.setSkipAllPauses", {"skip": True})
                    except Exception:
                        pass

                last_cookie = ""

                def push_cookie() -> None:
                    nonlocal last_cookie
                    try:
                        cookies = context.cookies("https://gaokao.gsedu.cn")
                    except Exception:
                        return
                    cookie_str = "; ".join(f"{c['name']}={c['value']}" for c in cookies)
                    if cookie_str and "JSESSIONID=" in cookie_str and cookie_str != last_cookie:
                        last_cookie = cookie_str
                        post_ui(lambda cs=cookie_str: apply_values({"Cookie": cs}))

                def inspect_request(req) -> None:
                    url = req.url
                    if "gaokao.gsedu.cn" not in url:
                        return

                    # 从 URL 提取 RegionID / SchoolID（保底手段）
                    m = re.search(r"/socialserv/srest/social/(\d+)/(\d+)/", url)
                    if m:
                        rid, sid = m.group(1), m.group(2)
                        post_ui(lambda rid=rid, sid=sid: apply_values({"RegionID": rid, "SchoolID": sid}))

                    # 从 POST JSON 请求体抓取所有标量参数（保底手段；登录后优先读 sessionStorage）
                    if req.method == "POST" and "/socialserv/srest/social/" in url:
                        raw = req.post_data or ""
                        if raw.strip().startswith("{"):
                            try:
                                body = json.loads(raw)
                            except Exception:
                                body = None
                            if isinstance(body, dict):
                                values: dict[str, Any] = {}
                                for k, v in body.items():
                                    if isinstance(v, (dict, list)):
                                        continue
                                    text = normalize_value(v)
                                    if text:
                                        values[str(k)] = text
                                if values:
                                    post_ui(lambda v=values: apply_values(v))

                    push_cookie()

                context.on("request", inspect_request)

                page = context.pages[0] if context.pages else context.new_page()
                try:
                    page.add_init_script(STEALTH_INIT_SCRIPT)
                except Exception:
                    pass
                page.goto(PORTAL_START_URL, wait_until="domcontentloaded", timeout=60000)
                try:
                    page.bring_to_front()
                except Exception:
                    pass
                post_ui(lambda: self.capture_log.configure(
                    text="浏览器已打开甘肃智慧教育平台：请正常登录并进入综合素质评价页面。"
                         "工具会持续监听全部参数并实时更新（参数变化不会丢失，空值不会覆盖已有值）。"
                ))

                last_storage_snapshots: dict[int, tuple] = {}
                notified_core = False
                notified_all = False
                while not self._capture_stop.is_set():
                    try:
                        pages = [pg for pg in context.pages if not pg.is_closed()]
                    except Exception:
                        break
                    if not pages:
                        break
                    for pg in pages:
                        arm_page(pg)
                        try:
                            if "gaokao.gsedu.cn" not in pg.url:
                                continue
                            storage = pg.evaluate(storage_script)
                        except Exception:
                            continue
                        if isinstance(storage, dict):
                            snapshot = tuple(sorted((str(k), str(v)) for k, v in storage.items()))
                            pid = id(pg)
                            if last_storage_snapshots.get(pid) != snapshot:
                                last_storage_snapshots[pid] = snapshot
                                values = values_from_storage(storage)
                                post_ui(lambda v=values, s=storage: apply_values(v, s))
                    push_cookie()

                    if not notified_core and required_fields.issubset(captured_fields):
                        notified_core = True
                        post_ui(lambda: self.v_status.set(
                            "核心登录参数已捕获，继续监听全部参数（请在网站里点开/暂存一次活动以补齐其余参数）..."
                        ))
                    if not notified_all and all_fields.issubset(captured_fields):
                        notified_all = True
                        post_ui(lambda: self.v_status.set(
                            "全部配置参数已捕获（仍在持续监听，参数变化会自动更新）。"
                            "确认无误后可点「保存配置到本地」，再点「停止监听」。"
                        ))
                    time.sleep(0.5)
                post_ui(lambda: self.v_status.set("自动抓参已停止。"))

                try:
                    context.close()
                except Exception:
                    pass
        except Exception as exc:
            post_ui(lambda e=exc: (
                self.capture_log.configure(text=f"抓参出错: {e}"),
                messagebox.showerror("自动抓参失败", str(e)),
            ))
        finally:
            post_ui(self._finish_capture_ui)

    def _finish_capture_ui(self) -> None:
        self.progress.stop()
        self.btn_capture.configure(state="normal")
        self.btn_stop_capture.configure(state="disabled")

    # ---------------- 大模型测试与分析 ----------------
    def _test_llm(self) -> None:
        base_url = self.v_llm_url.get().strip().rstrip("/")
        api_key = self.v_llm_key.get().strip()
        model = self.v_llm_model.get().strip()
        if not base_url or not api_key or not model:
            messagebox.showwarning("信息不完整", "请填写 Base URL、API Key 和模型名称。")
            return
        self.v_status.set(f"正在测试大模型连接: {model} ...")
        self.progress.start(12)

        def worker() -> None:
            try:
                resp = requests.post(
                    f"{base_url}/chat/completions",
                    headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"},
                    json={"model": model, "messages": [{"role": "user", "content": "回复OK"}], "max_tokens": 10},
                    timeout=30,
                )
                if resp.status_code >= 400:
                    raise RuntimeError(f"HTTP {resp.status_code}: {resp.text[:250]}")
                reply = resp.json()["choices"][0]["message"]["content"]
                self.root.after(0, lambda: messagebox.showinfo("连接成功", f"大模型 {model} 响应正常：\n{reply}"))
                self.root.after(0, lambda: self.v_status.set(f"大模型连接成功：{model}"))
            except Exception as exc:
                self.root.after(0, lambda e=exc: messagebox.showerror("连接失败", str(e)))
                self.root.after(0, lambda: self.v_status.set("大模型连接失败"))
            finally:
                self.root.after(0, self.progress.stop)

        threading.Thread(target=worker, daemon=True).start()

    def _pick_proof_dir(self) -> None:
        path = filedialog.askdirectory(title="选择证明材料总文件夹")
        if path:
            self.v_proof_dir.set(path)

    def _pick_list_file(self) -> None:
        path = filedialog.askopenfilename(
            title="选择活动清单文件",
            filetypes=[("清单文件", "*.txt *.md *.csv *.json *.pdf *.xlsx *.xlsm *.docx"), ("所有文件", "*.*")],
        )
        if path:
            self.v_list_file.set(path)

    # ---------------- 内置配置、勾选与历史记录 ----------------
    @staticmethod
    def _check_mark(task: dict[str, Any]) -> str:
        return "☑" if task.get("selected", True) else "☐"

    def _on_tree_click(self, event: tk.Event) -> str | None:
        if self.tree.identify_region(event.x, event.y) not in ("cell", "tree"):
            return None
        if self.tree.identify_column(event.x) != "#1":
            return None
        iid = self.tree.identify_row(event.y)
        if not iid or not iid.isdigit():
            return None
        idx = int(iid)
        if 0 <= idx < len(self.tasks):
            self.tasks[idx]["selected"] = not bool(self.tasks[idx].get("selected", True))
            self.tree.set(iid, "check", self._check_mark(self.tasks[idx]))
        return "break"

    def _on_tree_space(self, event: tk.Event) -> str:
        rows = [iid for iid in self.tree.selection() if iid.isdigit() and int(iid) < len(self.tasks)]
        if not rows:
            return "break"
        turn_on = any(not bool(self.tasks[int(iid)].get("selected", True)) for iid in rows)
        for iid in rows:
            t = self.tasks[int(iid)]
            t["selected"] = turn_on
            self.tree.set(iid, "check", self._check_mark(t))
        self.v_status.set(f"已勾选 {len(rows)} 项。" if turn_on else f"已取消勾选 {len(rows)} 项。")
        return "break"

    def _on_tree_double_click(self, event: tk.Event) -> str | None:
        if self.tree.identify_region(event.x, event.y) not in ("cell", "tree"):
            return None
        try:
            files_col = f"#{tuple(self.tree['columns']).index('files') + 1}"
        except ValueError:
            return None
        if self.tree.identify_column(event.x) != files_col:
            return None
        iid = self.tree.identify_row(event.y)
        if not iid or not iid.isdigit():
            return None
        idx = int(iid)
        if 0 <= idx < len(self.tasks):
            self._edit_task_files(idx)
        return "break"

    def _edit_task_files(self, idx: int) -> None:
        """双击「附件」列：在弹窗里添加自己上传的照片 / 证明材料、删除或调整顺序。"""
        task = self.tasks[idx]
        files = [str(p) for p in (task.get("files") or [])]

        win = tk.Toplevel(self.root)
        win.title("修改照片 / 附件")
        win.geometry("760x520")
        win.minsize(640, 420)
        win.configure(bg=COLORS["bg"])
        win.transient(self.root)

        card = tk.Frame(win, bg=COLORS["card"], highlightbackground=COLORS["border"], highlightthickness=1, padx=16, pady=12)
        card.pack(fill="both", expand=True, padx=14, pady=14)

        tk.Label(
            card,
            text=str(task.get("event_name") or "（未命名活动）"),
            bg=COLORS["card"],
            fg=COLORS["text"],
            font=(FONT_FAMILY, 11, "bold"),
            wraplength=660,
            justify="left",
            anchor="w",
        ).pack(fill="x")
        tk.Label(
            card,
            text="勾选或双击下方列表里的照片可移除；点「添加照片 / 材料…」选择自己电脑里的文件。保存后按这里的顺序上传。",
            bg=COLORS["card"],
            fg=COLORS["muted"],
            font=(FONT_FAMILY, 9),
            wraplength=660,
            justify="left",
            anchor="w",
        ).pack(fill="x", pady=(4, 8))

        lb_frame = tk.Frame(card, bg=COLORS["card"])
        lb_frame.pack(fill="both", expand=True)
        lb = tk.Listbox(
            lb_frame,
            bg=COLORS["input_bg"],
            fg=COLORS["text"],
            selectmode="extended",
            activestyle="none",
            font=(FONT_FAMILY, 9),
            relief="flat",
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        lb.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(lb_frame, orient="vertical", command=lb.yview)
        sb.pack(side="right", fill="y")
        lb.configure(yscrollcommand=sb.set)

        status_var = tk.StringVar(value="")
        tk.Label(card, textvariable=status_var, bg=COLORS["card"], fg=COLORS["muted"], font=(FONT_FAMILY, 9)).pack(
            anchor="w", pady=(6, 0)
        )

        def refresh_list() -> None:
            lb.delete(0, "end")
            for p in files:
                path = Path(p)
                try:
                    size = path.stat().st_size
                    exists = True
                except OSError:
                    size = 0
                    exists = False
                size_txt = f"{size / 1024:.0f} KB" if exists else "文件不存在"
                lb.insert("end", f"{path.name}    [{size_txt}]    {p}")
            status_var.set(f"当前共 {len(files)} 个文件")

        refresh_list()

        def add_files() -> None:
            start_dir = self._last_photo_dir or (Path(files[-1]).parent if files else Path.home())
            if start_dir and not Path(start_dir).is_dir():
                start_dir = str(Path.home())
            picked = filedialog.askopenfilenames(
                parent=win,
                title="选择要添加的照片 / 证明材料（可多选）",
                initialdir=str(start_dir),
                filetypes=[
                    ("照片", "*.jpg *.jpeg *.png *.bmp *.webp *.gif"),
                    ("证明材料", "*.jpg *.jpeg *.png *.bmp *.webp *.pdf *.doc *.docx *.xls *.xlsx *.mp4"),
                    ("所有文件", "*.*"),
                ],
            )
            if not picked:
                return
            added = 0
            skipped = 0
            for raw in picked:
                abs_path = str(Path(raw).resolve())
                if abs_path in files:
                    skipped += 1
                    continue
                files.append(abs_path)
                added += 1
                self._last_photo_dir = str(Path(abs_path).parent)
            refresh_list()
            lb.see("end")
            status_var.set(f"已添加 {added} 个文件" + (f"，{skipped} 个重复已跳过" if skipped else ""))

        def remove_selected(event: tk.Event | None = None) -> str | None:
            sel = list(lb.curselection())
            if not sel:
                return None
            for pos in reversed(sel):
                files.pop(pos)
            refresh_list()
            return "break"

        def move(delta: int) -> None:
            sel = list(lb.curselection())
            if len(sel) != 1:
                status_var.set("请先选中一个文件再上移/下移")
                return
            i = sel[0]
            j = i + delta
            if not (0 <= j < len(files)):
                return
            files[i], files[j] = files[j], files[i]
            refresh_list()
            lb.selection_set(j)
            lb.activate(j)

        def clear_all() -> None:
            if files and messagebox.askyesno("清空附件", f"确定清空这 {len(files)} 个附件吗？", parent=win):
                files.clear()
                refresh_list()

        def save_and_close() -> None:
            task["files"] = list(files)
            task["selected"] = bool(var_selected.get())
            self.valid_file_set.update(files)
            self._refresh_tree()
            still = [t for t in self.tasks if t.get("selected", True)]
            self.v_status.set(
                f"已保存「{str(task.get('event_name') or '')[:24]}」的 {len(files)} 个附件"
                f"（当前共勾选 {len(still)} 项）。如需留档可点【保存当前结果】。"
            )
            win.destroy()

        btns = tk.Frame(card, bg=COLORS["card"])
        btns.pack(fill="x", pady=(10, 0))
        ttk.Button(btns, text="添加照片 / 材料...", style="Primary.TButton", command=add_files).pack(side="left")
        ttk.Button(btns, text="删除选中", style="Ghost.TButton", command=remove_selected).pack(side="left", padx=(8, 0))
        ttk.Button(btns, text="上移", style="Ghost.TButton", command=lambda: move(-1)).pack(side="left", padx=(8, 0))
        ttk.Button(btns, text="下移", style="Ghost.TButton", command=lambda: move(1)).pack(side="left", padx=(4, 0))
        ttk.Button(btns, text="清空", style="Danger.TButton", command=clear_all).pack(side="left", padx=(8, 0))

        var_selected = tk.BooleanVar(value=bool(task.get("selected", True)))
        ttk.Checkbutton(btns, text="保存后勾选此项（参与上传）", variable=var_selected).pack(side="left", padx=(18, 0))

        bottom = tk.Frame(card, bg=COLORS["card"])
        bottom.pack(fill="x", pady=(10, 0))
        ttk.Button(bottom, text="取消", style="Ghost.TButton", command=win.destroy).pack(side="right")
        ttk.Button(bottom, text="保存并关闭", style="Success.TButton", command=save_and_close).pack(side="right", padx=(0, 8))

        lb.bind("<Delete>", remove_selected)
        lb.bind("<Double-1>", remove_selected)

    def _set_all_selected(self, selected: bool) -> None:
        for t in self.tasks:
            t["selected"] = selected
        self._refresh_tree()
        if self.tasks:
            self.v_status.set(f"已{'勾选' if selected else '取消勾选'}全部 {len(self.tasks)} 项。")

    def _resolve_task_category(self, task: dict[str, Any]) -> None:
        cname = str(task.get("event_category_name") or "").strip()
        if cname in KNOWN_EVENT_CATEGORIES:
            r_id, s_id, e_id = KNOWN_EVENT_CATEGORIES[cname]
            task["root_category_id"] = task.get("root_category_id") or r_id
            task["category_id"] = task.get("category_id") or s_id
            task["event_category_id"] = task.get("event_category_id") or e_id
        elif cname in self.captured_categories:
            cap = self.captured_categories[cname]
            if cap.get("event_category_id"):
                task["event_category_id"] = task.get("event_category_id") or cap["event_category_id"]
            if cap.get("root_category_id"):
                task["root_category_id"] = task.get("root_category_id") or cap["root_category_id"]
            if cap.get("category_id"):
                task["category_id"] = task.get("category_id") or cap["category_id"]

    @staticmethod
    def _norm_match_text(text: str) -> str:
        return re.sub(r"[\s\-_—–·,，。.、:：;；()（）\[\]【】\"'“”‘’]+", "", str(text)).lower()

    def _prepare_profile_dir(self, name: str, profile: dict[str, Any]) -> Path:
        root_dir = BUNDLED_PROFILES_DIR / name
        marker = root_dir / ".ready"
        if marker.is_file():
            return root_dir
        archive_name = str(profile.get("archive") or f"{name}.zip")
        candidates = [
            BUNDLED_PROFILES_DIR / archive_name,
            RESOURCE_PROFILES_DIR / archive_name,  # PyInstaller 打包进去的那份（若没有本地 zip）
        ]
        source = str(profile.get("source_archive") or "").strip()
        if source:
            candidates.append(Path(source))
        zip_path = next((p for p in candidates if p.is_file()), None)
        if zip_path is None:
            raise RuntimeError(
                f"找不到内置配置压缩包「{archive_name}」。\n"
                f"请把压缩包放到：{candidates[0]}\n（或保留原路径：{source or '无'}）"
            )
        BUNDLED_PROFILES_DIR.mkdir(parents=True, exist_ok=True)
        tmp_dir = BUNDLED_PROFILES_DIR / f".{name}.extracting"
        if tmp_dir.exists():
            shutil.rmtree(tmp_dir, ignore_errors=True)
        tmp_dir.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(zip_path) as zf:
            for info in zf.infolist():
                if info.is_dir():
                    continue
                rel = Path(info.filename)
                if rel.is_absolute() or ".." in rel.parts:
                    continue
                if info.flag_bits & 0x1:
                    raise RuntimeError(f"压缩包条目被加密，无法解压：{info.filename}")
                target = tmp_dir / rel
                target.parent.mkdir(parents=True, exist_ok=True)
                # 部分 Windows 压缩包中央目录是 UTF-8、本地文件头却是 GBK，
                # zipfile 会报「File name ... and header ... differ」，所以直接
                # 按本地文件头定位数据并手动解压。
                with open(zip_path, "rb") as src_f:
                    src_f.seek(info.header_offset)
                    header = src_f.read(30)
                    if len(header) < 30 or header[:4] != b"PK\x03\x04":
                        raise RuntimeError(f"压缩包内文件头无效：{info.filename}")
                    name_len = int.from_bytes(header[26:28], "little")
                    extra_len = int.from_bytes(header[28:30], "little")
                    src_f.seek(info.header_offset + 30 + name_len + extra_len)
                    remaining = info.compress_size
                    if info.compress_type == zipfile.ZIP_STORED:
                        with open(target, "wb") as dst_f:
                            while remaining > 0:
                                chunk = src_f.read(min(1024 * 1024, remaining))
                                if not chunk:
                                    break
                                dst_f.write(chunk)
                                remaining -= len(chunk)
                    elif info.compress_type == zipfile.ZIP_DEFLATED:
                        decomp = zlib.decompressobj(-15)
                        with open(target, "wb") as dst_f:
                            while remaining > 0:
                                chunk = src_f.read(min(1024 * 1024, remaining))
                                if not chunk:
                                    break
                                remaining -= len(chunk)
                                dst_f.write(decomp.decompress(chunk))
                            dst_f.write(decomp.flush())
                    else:
                        raise RuntimeError(f"不支持的压缩方式 {info.compress_type}：{info.filename}")
        children = list(tmp_dir.iterdir())
        subdirs = [p for p in children if p.is_dir()]
        files = [p for p in children if p.is_file()]
        wrapper = subdirs[0] if len(subdirs) == 1 and not files else tmp_dir
        if root_dir.exists():
            shutil.rmtree(root_dir, ignore_errors=True)
        shutil.move(str(wrapper), str(root_dir))
        if tmp_dir.exists():
            shutil.rmtree(tmp_dir, ignore_errors=True)
        (root_dir / ".ready").write_text(f"source={zip_path.name}\n", encoding="utf-8")
        return root_dir

    def _build_builtin_tasks(self, profile: dict[str, Any], root_dir: Path, max_photos: int) -> list[dict[str, Any]]:
        all_files, _tree = scan_folder(root_dir)
        image_files = [p for p in all_files if p.suffix.lower() in {".jpg", ".jpeg", ".png", ".bmp", ".webp"}]

        def norm(s: str) -> str:
            return self._norm_match_text(s)

        def pick_photos(act: dict[str, Any]) -> list[Path]:
            kws = [norm(k) for k in (act.get("folder_keywords") or []) if str(k).strip()]
            if not kws:
                return []
            prefer = [norm(k) for k in (act.get("photo_prefer") or []) if str(k).strip()]
            exclude = [norm(k) for k in (act.get("photo_exclude") or []) if str(k).strip()]
            matched = []
            for p in image_files:
                rel_dirs = p.relative_to(root_dir).parts[:-1]
                haystack = "|".join(norm(x) for x in rel_dirs)
                if all(k in haystack for k in kws):
                    matched.append(p)
            if exclude:
                matched = [p for p in matched if not any(x in norm(p.stem) for x in exclude)]

            def key(p: Path) -> tuple[int, list[tuple[int, Any]]]:
                stem = norm(p.stem)
                pref_rank = 0 if any(x in stem for x in prefer) else 1
                chunks = [(0, int(x)) if x.isdigit() else (1, x.lower()) for x in re.split(r"(\d+)", p.name) if x]
                return (pref_rank, chunks)

            matched.sort(key=key)
            return matched[:max(1, int(max_photos))]

        tasks: list[dict[str, Any]] = []
        for act in profile.get("activities") or []:
            photos = pick_photos(act)
            t: dict[str, Any] = {
                "event_name": act.get("event_name", ""),
                "event_category_name": act.get("event_category_name", ""),
                "date": act.get("date", ""),
                "location": act.get("location", ""),
                "count": act.get("count", 1),
                "total_time": act.get("total_time", 2),
                "certifier": act.get("certifier", ""),
                "organization": act.get("organization", ""),
                "files": [str(p) for p in photos],
                "note": act.get("note", ""),
                "needs_input": list(act.get("needs_input") or []),
            }
            self._resolve_task_category(t)
            rule = CATEGORY_FORM_RULES.get(str(t.get("event_category_name") or "").strip(), {})
            if rule.get("achievement_library_id") is not None:
                # 军训：先带上原文，真正提交/预览时会用 AI 重新精简改写 task["achievement"]
                ach_src = str(act.get("achievement") or rule.get("default_achievement") or "").strip()
                t["achievement"] = ach_src
                t["achievement_source"] = ach_src
            has_id = bool(str(t.get("event_category_id") or "").strip())
            note = str(t.get("note") or "")
            restricted = "仅限" in note or "服务证明" in note
            # 材料齐全且无限制条件的项目默认勾选，其余留空让用户自行决定
            t["selected"] = has_id and bool(photos) and not restricted
            tasks.append(t)
        return tasks

    @staticmethod
    def _builtin_items_text(profile: dict[str, Any], name: str) -> str:
        lines = [
            f"【内置配置】{name} — {profile.get('title', '')}",
            "以下为内置提交配置中的全部活动条目，可直接勾选提交：",
        ]
        for i, act in enumerate(profile.get("activities") or [], start=1):
            lines.append(
                f"{i}. {act.get('event_category_name', '')}｜{act.get('event_name', '')}"
                f"｜时间：{act.get('date', '')}｜地点：{act.get('location', '')}"
                f"｜次数：{act.get('count', 1)}｜时长：{act.get('total_time', 2)}小时"
                f"｜证明人：{act.get('certifier', '')}｜认证机构：{act.get('organization', '')}"
                + (f"｜备注：{act.get('note', '')}" if act.get("note") else "")
            )
        return "\n".join(lines)

    def _load_builtin_profile(self) -> None:
        name = self.v_builtin_profile.get().strip()
        profile = BUILTIN_PROFILES.get(name)
        if not profile:
            messagebox.showwarning("未选择配置", "请先在下拉框选择内置提交配置。")
            return
        if getattr(self, "_loading_builtin", False):
            return
        self._loading_builtin = True
        max_photos = max(1, int(self.v_max_photos.get() or 1))
        self.v_status.set(f"正在准备内置配置「{name}」...")
        self.progress.start(12)

        def finish(root_dir: Path, tasks: list[dict[str, Any]], valid_set: set[str], items_text: str) -> None:
            self._loading_builtin = False
            self.progress.stop()
            self.valid_file_set = valid_set
            self.tasks = tasks
            self.v_proof_dir.set(str(root_dir))
            self.v_list_file.set("")
            self.txt_items.delete("1.0", "end")
            self.txt_items.insert("1.0", items_text)
            self._last_profile_name = name
            self._apply_dynamic_info(silent=True)
            self._refresh_tree()
            self._save_history_record(
                source="builtin",
                label=f"内置配置 · {name}",
                proof_dir=str(root_dir),
                tasks=tasks,
                raw="",
                items_text=items_text,
            )
            self._refresh_history_window()
            checked = sum(1 for t in tasks if t.get("selected", True))
            self.v_status.set(
                f"已加载内置配置「{name}」：共 {len(tasks)} 条，已按材料预勾选 {checked} 条，可自行调整后提交。"
            )

        def fail(exc: Exception) -> None:
            self._loading_builtin = False
            self.progress.stop()
            messagebox.showerror("加载内置配置失败", str(exc))
            self.v_status.set("加载内置配置失败")

        def worker() -> None:
            try:
                root_dir = self._prepare_profile_dir(name, profile)
                tasks = self._build_builtin_tasks(profile, root_dir, max_photos)
                all_files, _tree = scan_folder(root_dir)
                valid_set = {str(p) for p in all_files}
                items_text = self._builtin_items_text(profile, name)
                self.root.after(0, lambda: finish(root_dir, tasks, valid_set, items_text))
            except Exception as exc:
                self.root.after(0, lambda e=exc: fail(e))

        threading.Thread(target=worker, daemon=True).start()

    # ---------------- 历史记录（analysis_history.json） ----------------
    def _load_history(self) -> list[dict[str, Any]]:
        try:
            if ANALYSIS_HISTORY_PATH.is_file():
                data = json.loads(ANALYSIS_HISTORY_PATH.read_text(encoding="utf-8"))
                if isinstance(data, list):
                    return [r for r in data if isinstance(r, dict)]
        except Exception:
            pass
        return []

    def _write_history(self, records: list[dict[str, Any]]) -> bool:
        try:
            ANALYSIS_HISTORY_PATH.parent.mkdir(parents=True, exist_ok=True)
            tmp = ANALYSIS_HISTORY_PATH.with_suffix(".json.tmp")
            tmp.write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")
            tmp.replace(ANALYSIS_HISTORY_PATH)
            self._history_records = records
            return True
        except Exception as exc:
            messagebox.showwarning("保存历史失败", f"无法写入历史文件：\n{ANALYSIS_HISTORY_PATH}\n{exc}")
            return False

    def _save_history_record(
        self,
        source: str,
        label: str,
        proof_dir: str,
        tasks: list[dict[str, Any]],
        raw: str = "",
        items_text: str = "",
    ) -> None:
        records = self._load_history()
        now = datetime.now()
        record: dict[str, Any] = {
            "id": now.strftime("%Y%m%d%H%M%S%f"),
            "time": now.strftime("%Y-%m-%d %H:%M:%S"),
            "source": source,
            "label": label,
            "proof_dir": proof_dir,
            "task_count": len(tasks),
            "tasks": copy.deepcopy(tasks),
            "raw": str(raw or "")[:30000],
            "items_text": str(items_text or "")[:30000],
            "max_photos": int(self.v_max_photos.get() or 1),
            "teacher": self.v_teacher.get().strip(),
            "parent": self.v_parent.get().strip(),
            "community": self.v_community.get().strip(),
            "class_name": self.v_class.get().strip(),
        }
        records.append(record)
        if len(records) > 100:
            records = records[-100:]
        self._write_history(records)

    def _save_current_to_history(self) -> None:
        if not self.tasks:
            messagebox.showinfo("无数据", "当前没有可保存的任务清单。")
            return
        if self._last_profile_name:
            source = "builtin"
            label = f"内置配置 · {self._last_profile_name}"
        else:
            source = "manual"
            label = f"手动保存 · {datetime.now().strftime('%m-%d %H:%M')}"
        self._save_history_record(
            source=source,
            label=label,
            proof_dir=self.v_proof_dir.get().strip(),
            tasks=self.tasks,
            items_text=self.txt_items.get("1.0", "end").strip(),
        )
        self._refresh_history_window()
        self.v_status.set(f"已保存当前 {len(self.tasks)} 条结果到历史记录。")

    def _open_history_window(self) -> None:
        if self._history_window is not None and self._history_window.winfo_exists():
            self._history_window.deiconify()
            self._history_window.lift()
            self._refresh_history_window()
            return
        win = tk.Toplevel(self.root)
        win.title("分析历史记录")
        win.geometry("1080x680")
        win.configure(bg=COLORS["bg"])
        self._history_window = win
        wrap = tk.Frame(win, bg=COLORS["bg"])
        wrap.pack(fill="both", expand=True, padx=12, pady=10)
        top = tk.Frame(wrap, bg=COLORS["bg"])
        top.pack(fill="both", expand=True)
        cols = ("time", "source", "count", "label")
        self._history_tree = ttk.Treeview(top, columns=cols, show="headings", selectmode="browse")
        for key, text, width in (
            ("time", "时间", 150),
            ("source", "来源", 90),
            ("count", "条数", 60),
            ("label", "名称", 620),
        ):
            self._history_tree.heading(key, text=text)
            self._history_tree.column(key, width=width, anchor="w" if key == "label" else "center")
        hsb = ttk.Scrollbar(top, orient="vertical", command=self._history_tree.yview)
        self._history_tree.configure(yscrollcommand=hsb.set)
        self._history_tree.pack(side="left", fill="both", expand=True)
        hsb.pack(side="right", fill="y")
        self._history_tree.bind("<<TreeviewSelect>>", lambda _e: self._preview_history_selection())
        ttk.Label(wrap, text="预览所选记录（不会改动当前工作区，点「恢复到工作区」才会载入）", style="Muted.TLabel").pack(
            anchor="w", pady=(8, 2)
        )
        self._history_preview = scrolledtext.ScrolledText(
            wrap,
            height=14,
            font=(FONT_FAMILY, 9),
            bg=COLORS["card"],
            fg=COLORS["text"],
            relief="flat",
            highlightbackground=COLORS["border"],
            highlightthickness=1,
            padx=8,
            pady=6,
        )
        self._history_preview.pack(fill="x")
        self._history_preview.configure(state="disabled")
        bar = tk.Frame(wrap, bg=COLORS["bg"])
        bar.pack(fill="x", pady=(8, 0))
        ttk.Button(bar, text="恢复到工作区", style="Primary.TButton", command=self._restore_selected_history).pack(side="left")
        ttk.Button(bar, text="删除所选记录", style="Danger.TButton", command=self._delete_selected_history).pack(
            side="left", padx=(8, 0)
        )
        ttk.Button(bar, text="刷新", style="Ghost.TButton", command=self._refresh_history_window).pack(side="left", padx=(8, 0))
        ttk.Button(bar, text="关闭", style="Ghost.TButton", command=win.destroy).pack(side="right")
        self._refresh_history_window()

    def _set_history_preview(self, text: str) -> None:
        preview = getattr(self, "_history_preview", None)
        if preview is None:
            return
        try:
            preview.configure(state="normal")
            preview.delete("1.0", "end")
            preview.insert("1.0", text)
            preview.configure(state="disabled")
        except tk.TclError:
            pass

    def _selected_history_index(self) -> int | None:
        tree = self._history_tree
        if tree is None:
            return None
        try:
            if not tree.winfo_exists():
                return None
            sel = tree.selection()
        except tk.TclError:
            return None
        if not sel or not str(sel[0]).isdigit():
            return None
        return int(sel[0])

    def _refresh_history_window(self) -> None:
        tree = self._history_tree
        if tree is None or self._history_window is None:
            return
        try:
            if not self._history_window.winfo_exists():
                return
        except tk.TclError:
            return
        source_names = {"builtin": "内置配置", "ai": "AI 分析", "manual": "手动保存"}
        records = self._load_history()
        self._history_records = records
        for row in tree.get_children():
            tree.delete(row)
        for idx in range(len(records) - 1, -1, -1):
            r = records[idx]
            tree.insert(
                "",
                "end",
                iid=str(idx),
                values=(
                    r.get("time", ""),
                    source_names.get(str(r.get("source") or ""), str(r.get("source") or "")),
                    r.get("task_count", len(r.get("tasks") or [])),
                    r.get("label", ""),
                ),
            )
        if records:
            first = str(len(records) - 1)
            if tree.exists(first):
                tree.selection_set(first)
                tree.see(first)
                self._preview_history_selection()
        else:
            self._set_history_preview("暂无历史记录。加载内置配置或点击「AI 自动分析」后会自动保存到这里。")

    def _preview_history_selection(self) -> None:
        idx = self._selected_history_index()
        if idx is None:
            return
        records = self._load_history()
        if not (0 <= idx < len(records)):
            return
        r = records[idx]
        lines = [
            f"时间：{r.get('time', '')}",
            f"来源：{r.get('source', '')}    名称：{r.get('label', '')}",
            f"证明目录：{r.get('proof_dir', '')}",
            f"条目数：{len(r.get('tasks') or [])}",
            "",
        ]
        for i, t in enumerate(r.get("tasks") or [], start=1):
            mark = "☑" if t.get("selected", True) else "☐"
            lines.append(
                f"{mark} {i}. [{t.get('event_category_name', '')}] {t.get('event_name', '')}"
                f" | {t.get('date', '')} | {t.get('location', '')}"
                f" | 证明人：{t.get('certifier', '')} | 附件 {len(t.get('files') or [])} 张"
            )
        if r.get("items_text"):
            lines += ["", "【清单文本】", str(r["items_text"])[:3000]]
        if r.get("raw"):
            lines += ["", "【大模型原始输出（截断）】", str(r["raw"])[:3000]]
        self._set_history_preview("\n".join(lines))

    def _restore_selected_history(self) -> None:
        idx = self._selected_history_index()
        if idx is None:
            messagebox.showinfo("未选择", "请先在历史列表中选择一条记录。")
            return
        records = self._load_history()
        if not (0 <= idx < len(records)):
            self._refresh_history_window()
            return
        r = records[idx]
        tasks = copy.deepcopy(r.get("tasks") or [])
        if not tasks:
            messagebox.showinfo("空记录", "这条历史记录没有条目。")
            return
        for t in tasks:
            t.setdefault("selected", True)
        self.tasks = tasks
        proof_dir = str(r.get("proof_dir") or "").strip()
        self.v_proof_dir.set(proof_dir)
        if proof_dir and Path(proof_dir).is_dir():
            all_files, _tree = scan_folder(Path(proof_dir))
            self.valid_file_set = {str(p) for p in all_files}
        else:
            self.valid_file_set = {
                f for t in tasks for f in (t.get("files") or []) if Path(str(f)).exists()
            }
        try:
            photos = int(r.get("max_photos") or 0)
            if photos > 0:
                self.v_max_photos.set(photos)
        except (TypeError, ValueError):
            pass
        for var, key in (
            (self.v_teacher, "teacher"),
            (self.v_parent, "parent"),
            (self.v_community, "community"),
            (self.v_class, "class_name"),
        ):
            val = str(r.get(key) or "").strip()
            if val:
                var.set(val)
        items_text = str(r.get("items_text") or "")
        self.txt_items.delete("1.0", "end")
        if items_text:
            self.txt_items.insert("1.0", items_text)
        self._last_profile_name = (
            str(r.get("label") or "").replace("内置配置 · ", "") if r.get("source") == "builtin" else ""
        )
        self._refresh_tree()
        self.v_status.set(f"已从历史记录恢复 {len(tasks)} 条（{r.get('time', '')}）：{r.get('label', '')}")

    def _delete_selected_history(self) -> None:
        idx = self._selected_history_index()
        if idx is None:
            messagebox.showinfo("未选择", "请先在历史列表中选择一条记录。")
            return
        records = self._load_history()
        if not (0 <= idx < len(records)):
            self._refresh_history_window()
            return
        r = records[idx]
        if not messagebox.askyesno(
            "删除历史", f"确定删除这条历史记录？\n{r.get('time', '')}  {r.get('label', '')}"
        ):
            return
        records.pop(idx)
        if self._write_history(records):
            self._refresh_history_window()
            self.v_status.set("已删除一条历史记录。")

    def _start_ai_analyze(self) -> None:
        proof_dir = Path(self.v_proof_dir.get().strip())
        if not proof_dir.is_dir():
            messagebox.showwarning("路径无效", "请先选择有效的证明材料总文件夹。")
            return

        api_key = self.v_llm_key.get().strip()
        if not api_key:
            messagebox.showwarning("未绑定大模型", "请先在左侧「大模型 API 配置」填写 API Key。")
            self._switch_page("llm")
            return

        list_file = self.v_list_file.get().strip()
        pasted = self.txt_items.get("1.0", "end").strip()
        if not list_file and not pasted:
            messagebox.showwarning("缺少提交项", "请选择清单文件，或在文本框中粘贴需要提交的活动清单。")
            return

        self.v_status.set("正在扫描文件夹并调用大模型分析...")
        self.progress.start(12)
        base_url = self.v_llm_url.get().strip().rstrip("/")
        model = self.v_llm_model.get().strip()
        max_photos = int(self.v_max_photos.get())
        extra = self.v_extra_req.get().strip()

        def worker() -> None:
            try:
                items_text = pasted
                if list_file:
                    items_text = read_document_text(Path(list_file)) + ("\n\n" + pasted if pasted else "")
                all_files, file_tree = scan_folder(proof_dir)
                valid_set = {str(p) for p in all_files}

                user_prompt = (
                    f"【每项活动最多上传照片数量】{max_photos} 张\n"
                    f"【用户补充要求】{extra or '无'}\n\n"
                    f"【所需提交项描述】\n{items_text}\n\n"
                    f"【本地证明材料文件清单】\n{file_tree}\n\n"
                    "请严格按照系统提示输出 JSON 对象。"
                )
                resp = requests.post(
                    f"{base_url}/chat/completions",
                    headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"},
                    json={
                        "model": model,
                        "temperature": 0.1,
                        "messages": [
                            {"role": "system", "content": SYSTEM_PROMPT},
                            {"role": "user", "content": user_prompt},
                        ],
                    },
                    timeout=120,
                )
                if resp.status_code >= 400:
                    raise RuntimeError(f"HTTP {resp.status_code}: {resp.text[:300]}")
                content = resp.json()["choices"][0]["message"]["content"]
                parsed = extract_json_object(content)
                tasks = parsed.get("tasks") or []

                # 校验文件存在性与重复 MD5
                for t in tasks:
                    verified = []
                    seen: dict[str, str] = {}
                    dups = []
                    for f in t.get("files") or []:
                        p = Path(f)
                        if str(p) in valid_set or p.exists():
                            md5 = hashlib.md5(p.read_bytes()).hexdigest()
                            if md5 in seen:
                                dups.append(f"{p.name}={seen[md5]}")
                            else:
                                seen[md5] = p.name
                            verified.append(str(p))
                    t["files"] = verified
                    if dups:
                        t["note"] = (t.get("note", "") + f" 重复图:{','.join(dups)}").strip()
                    cname = str(t.get("event_category_name") or "").strip()
                    if cname in KNOWN_EVENT_CATEGORIES:
                        r_id, s_id, e_id = KNOWN_EVENT_CATEGORIES[cname]
                        t["root_category_id"] = t.get("root_category_id") or r_id
                        t["category_id"] = t.get("category_id") or s_id
                        t["event_category_id"] = t.get("event_category_id") or e_id
                    elif cname in self.captured_categories:
                        t["event_category_id"] = t.get("event_category_id") or self.captured_categories[cname]["event_category_id"]
                    rule = CATEGORY_FORM_RULES.get(cname, {})
                    if rule.get("achievement_library_id") is not None:
                        # 军训心得先放原文；提交/预览时会用 AI 重新精简改写
                        ach_src = str(t.get("achievement") or "").strip() or str(rule.get("default_achievement") or "").strip()
                        t["achievement"] = ach_src
                        t["achievement_source"] = ach_src
                    t["selected"] = True

                def finish() -> None:
                    self.valid_file_set = valid_set
                    self.tasks = tasks
                    self._last_profile_name = ""
                    self._apply_dynamic_info(silent=True)
                    self._refresh_tree()
                    label = Path(list_file).name if list_file else "粘贴清单"
                    self._save_history_record(
                        source="ai",
                        label=f"AI 分析 · {label}（{len(tasks)} 条）",
                        proof_dir=str(proof_dir),
                        tasks=tasks,
                        raw=content,
                        items_text=items_text,
                    )
                    self._refresh_history_window()
                    self.v_status.set(f"分析完成：共生成 {len(tasks)} 条活动记录，已自动保存到历史记录，请核对后上传。")

                self.root.after(0, finish)
            except Exception as exc:
                self.root.after(0, lambda e=exc: messagebox.showerror("AI 分析失败", str(e)))
                self.root.after(0, lambda: self.v_status.set("AI 分析失败"))
            finally:
                self.root.after(0, self.progress.stop)

        threading.Thread(target=worker, daemon=True).start()

    def _apply_dynamic_info(self, silent: bool = False) -> None:
        teacher = self.v_teacher.get().strip()
        parent = self.v_parent.get().strip()
        community = self.v_community.get().strip()
        cls_name = self.v_class.get().strip()

        for t in self.tasks:
            cert = str(t.get("certifier") or "")
            loc = str(t.get("location") or "")
            if teacher and ("班主任" in cert or not cert):
                t["certifier"] = teacher
            if parent and "家长" in cert:
                t["certifier"] = parent
            if community and "小区" in loc:
                t["location"] = loc.replace("XXX小区", community).replace("xxx小区", community)
            if cls_name and ("XX" in loc or "xx" in loc):
                t["location"] = re.sub(r"高[一二三][（(]\s*[Xx]+\s*[)）]班", cls_name, loc)
        self._refresh_tree()
        if not silent:
            self.v_status.set("已将班主任/家长/小区/班级信息批量应用到当前清单。")

    def _refresh_tree(self) -> None:
        for row in self.tree.get_children():
            self.tree.delete(row)
        for i, t in enumerate(self.tasks, start=1):
            self.tree.insert(
                "",
                "end",
                iid=str(i - 1),
                values=(
                    self._check_mark(t),
                    i,
                    t.get("event_category_name", ""),
                    t.get("event_name", ""),
                    t.get("date", ""),
                    t.get("total_time", ""),
                    t.get("count", 1),
                    t.get("certifier", ""),
                    t.get("organization", ""),
                    f"{len(t.get('files') or [])}张",
                    t.get("note", ""),
                ),
            )

    def _remove_selected_tasks(self) -> None:
        selected = sorted((int(iid) for iid in self.tree.selection()), reverse=True)
        if not selected:
            return
        for idx in selected:
            self.tasks.pop(idx)
        self._refresh_tree()
        self.v_status.set(f"已移除 {len(selected)} 项，当前剩余 {len(self.tasks)} 项。")

    def _export_tasks_json(self) -> None:
        if not self.tasks:
            messagebox.showinfo("无数据", "当前没有可导出的任务清单。")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".json",
            initialfile="ai_tasks.json",
            filetypes=[("JSON 文件", "*.json")],
        )
        if path:
            Path(path).write_text(json.dumps(self.tasks, ensure_ascii=False, indent=2), encoding="utf-8")
            self.v_status.set(f"已导出到 {path}")

    # ---------------- 上传执行 ----------------
    def _start_upload(self, dry_run: bool) -> None:
        if not self.tasks:
            messagebox.showinfo("无任务", "请先加载内置提交配置，或进行 AI 分析生成任务清单。")
            return
        checked = [t for t in self.tasks if t.get("selected", True)]
        if not checked:
            messagebox.showinfo("未勾选项目", "请在表格第一列「选」勾选要提交的项目。")
            return
        missing_cat = [
            str(t.get("event_name") or "") for t in checked if not str(t.get("event_category_id") or "").strip()
        ]
        if missing_cat:
            shown = "\n".join(f"· {n}" for n in missing_cat[:8])
            more = "\n……" if len(missing_cat) > 8 else ""
            messagebox.showerror(
                "缺少分类 ID",
                "以下已勾选项目还没有活动分类 ID，无法提交：\n"
                f"{shown}{more}\n\n"
                "请先在浏览器里手动打开一次这类活动并保存，让「账号与自动抓参」捕获分类 ID 后再提交；"
                "或者取消勾选这些项目。",
            )
            return
        placeholder_tokens = (
            "班主任姓名",
            "家长姓名",
            "证明人姓名",
            "志愿服务具体时间",
            "志愿服务地点名称",
            "志愿服务机构名称",
            "XXX小区",
            "XX小区",
            "高一（XX）班",
            "高一(XX)班",
            "高二（XX）班",
            "高二(XX)班",
            "XX班",
        )
        if not dry_run:
            unfilled = []
            for t in checked:
                blob = " ".join(
                    str(t.get(k) or "")
                    for k in ("event_name", "date", "location", "organization", "certifier", "note")
                )
                if any(tok in blob for tok in placeholder_tokens):
                    unfilled.append(str(t.get("event_name") or ""))
            if unfilled:
                shown = "\n".join(f"· {n}" for n in unfilled[:8])
                more = "\n……" if len(unfilled) > 8 else ""
                if not messagebox.askyesno(
                    "仍有待填写内容",
                    "以下已勾选项目还含有占位内容（如 班主任姓名 / 家长姓名 / XXX小区 / 地点时间）：\n"
                    f"{shown}{more}\n\n"
                    "可以先在上方「动态补充信息」填好班主任/家长/小区/班级，再点「批量应用到清单」。"
                    "仍要按当前内容提交吗？",
                ):
                    return
        cfg = self._collect_profile()
        missing = [k for k in ("cookie", "token", "user_id", "school_id", "system_id") if not cfg.get(k)]
        if not dry_run and missing:
            messagebox.showwarning("缺少账号参数", f"以下必填项为空：{', '.join(missing)}\n请先在「账号与自动抓参」补全。")
            self._switch_page("account")
            return
        # 防止拿另一个年级的登录态提交：正式提交前核对学段参数是否与所选内置配置一致。
        profile_name = self.v_builtin_profile.get().strip()
        expected = (BUILTIN_PROFILES.get(profile_name) or {}).get("expected_params") or {}
        if not dry_run and expected:
            actual = {
                "term_id": cfg.get("term_id"),
                "year_id": cfg.get("year_id"),
                "grade_id": cfg.get("grade_id"),
                "grade": cfg.get("grade"),
            }
            labels = {"term_id": "termID", "year_id": "yearID", "grade_id": "gradeID", "grade": "Grade"}
            mismatches = [
                f"{labels[k]}：当前 {actual.get(k)}，应为 {expected[k]}"
                for k in ("term_id", "year_id", "grade_id", "grade")
                if str(actual.get(k)) != str(expected[k])
            ]
            if mismatches:
                if not messagebox.askyesno(
                    "学段参数与内置配置不一致",
                    f"当前保存的账号参数与「{profile_name}」不一致：\n"
                    + "\n".join(f"· {line}" for line in mismatches)
                    + "\n\n请先在「账号与自动抓参」用对应年级的账号重新抓参并保存。\n确定仍按当前参数继续提交吗？",
                    default=messagebox.NO,
                ):
                    self.v_status.set("已取消提交：学段参数与内置配置不一致，请重新抓参保存。")
                    return
        achievement_checked = [
            t
            for t in checked
            if CATEGORY_FORM_RULES.get(str(t.get("event_category_name") or "").strip(), {}).get("achievement_library_id") is not None
        ]
        llm_cfg = dict(cfg.get("llm") or {})
        llm_ready = all(str(llm_cfg.get(k) or "").strip() for k in ("base_url", "api_key", "model"))
        if achievement_checked and not llm_ready:
            messagebox.showwarning(
                "需要大模型配置",
                "已勾选需要填写「成果呈现形式」的军训项目：每次上传/预览前都会用 AI 重写成果并精简字数。\n"
                "请先在左侧「大模型 API 配置」填好 Base URL、API Key 和模型名称。",
            )
            self._switch_page("llm")
            return
        if not dry_run:
            if not messagebox.askyesno("确认上传", f"即将正式上传并提交公示 {len(checked)} 条活动记录（已勾选），确定继续？"):
                return

        self.v_status.set("Dry-run 预览中..." if dry_run else "正在批量上传中，请稍候...")
        self.progress.start(12)
        tasks_snapshot = checked

        def worker() -> None:
            session = requests.Session()
            session.headers.update(
                {
                    "Cookie": cfg["cookie"],
                    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/130.0.0.0 Safari/537.36",
                    "Referer": f"{BASE_URL}/newsocial/index.html",
                }
            )
            ok = 0
            logs = []
            for idx, task in enumerate(tasks_snapshot, start=1):
                try:
                    cname_now = str(task.get("event_category_name") or "").strip()
                    rule_now = CATEGORY_FORM_RULES.get(cname_now, {})
                    if rule_now.get("achievement_library_id") is not None:
                        # 每次提交/预览都用 AI 从原文重新精简改写，避免越改越短
                        source_text = str(
                            task.get("achievement_source")
                            or rule_now.get("default_achievement")
                            or task.get("achievement")
                            or ""
                        ).strip()
                        new_achievement = rewrite_achievement_text(llm_cfg, source_text, str(task.get("event_name") or ""))
                        task["achievement"] = new_achievement
                        logs.append(f"[{idx}] AI 成果已重写（{len(new_achievement)}字）：{new_achievement}")
                    uploaded = []
                    for raw_path in task.get("files") or []:
                        p = Path(raw_path)
                        ts_ms = int(time.time() * 1000)
                        today = datetime.now().strftime("%Y/%m/%d")
                        rel = f"/s3/hqjl-nzy/forever/public/{today}/socialserv/{cfg['school_id']}/{cfg['user_id']}/event/{ts_ms}/{p.name}"
                        put_url = f"{BASE_URL}/s3/hqjl-nzy/forever/public/{today}/socialserv/{cfg['school_id']}/{cfg['user_id']}/event/{ts_ms}/{urllib.parse.quote(p.name)}"
                        if not dry_run:
                            r = session.put(put_url, data=p.read_bytes(), headers={"Content-Type": guess_content_type(p)}, timeout=60)
                            r.raise_for_status()
                            time.sleep(0.3)
                        uploaded.append({"fileUrl": rel, "uploadType": 3})

                    payload = build_payload(cfg, task, uploaded)
                    if dry_run:
                        logs.append(f"[{idx}] DRY-RUN {task['event_name']}\n{json.dumps(payload, ensure_ascii=False, indent=2)}")
                    else:
                        ts_ms = int(time.time() * 1000)
                        url = f"{BASE_URL}/socialserv/srest/social/{cfg['region_id']}/{cfg['school_id']}/student/event/saveEventRecord?t={ts_ms}"
                        r = session.post(url, json=payload, timeout=30)
                        r.raise_for_status()
                        data = r.json()
                        if data.get("code") != 0 or data.get("status") != "success":
                            raise RuntimeError(json.dumps(data, ensure_ascii=False))
                        hid = (data.get("result") or {}).get("eventHolderID")
                        logs.append(f"[{idx}] 成功: {task['event_name']} (ID={hid})")
                        time.sleep(1.5)
                    ok += 1
                except Exception as exc:
                    logs.append(f"[{idx}] 失败: {task.get('event_name')} -> {exc}")

            def show_result() -> None:
                self.progress.stop()
                title = "Dry-run 预览完成" if dry_run else f"上传完成：{ok}/{len(tasks_snapshot)} 成功"
                self.v_status.set(title)
                win = tk.Toplevel(self.root)
                win.title(title)
                win.geometry("760x500")
                txt = scrolledtext.ScrolledText(win, font=(FONT_FAMILY, 9), padx=10, pady=10)
                txt.pack(fill="both", expand=True)
                txt.insert("1.0", "\n\n".join(logs))
                txt.configure(state="disabled")

            self.root.after(0, show_result)

        threading.Thread(target=worker, daemon=True).start()


def _self_check() -> None:
    """--self-check：不弹窗，检查打包环境中路径、依赖和 Playwright 是否可用。"""
    lines = [
        f"APP_DIR={APP_DIR}",
        f"RESOURCE_DIR={RESOURCE_DIR}",
        f"frozen={getattr(sys, 'frozen', False)}",
    ]
    for pname, profile in BUILTIN_PROFILES.items():
        lines.append(f"bundled_archive[{pname}]={(RESOURCE_PROFILES_DIR / profile['archive']).is_file()}")
    for mod_name in ("playwright", "requests", "pypdf", "openpyxl", "docx"):
        try:
            __import__(mod_name)
            lines.append(f"import {mod_name}=ok")
        except Exception as exc:
            lines.append(f"import {mod_name}=FAIL {exc!r}")
    try:
        dummy = ZspjGuiApp.__new__(ZspjGuiApp)
        for pname, profile in BUILTIN_PROFILES.items():
            extracted = dummy._prepare_profile_dir(pname, profile)
            count = sum(1 for p in extracted.rglob("*") if p.is_file())
            photos = sum(1 for p in extracted.rglob("*") if p.is_file() and p.suffix.lower() in {".jpg", ".jpeg", ".png", ".bmp", ".webp"})
            lines.append(f"profile_extract[{pname}]=ok dir={extracted} files={count} photos={photos}")
            if pname == "兰州二中高二":
                lines.append(f"profile[{pname}] dorm_photos={any(extracted.rglob('宿舍劳动1.jpg'))}")
            if pname == "兰州二中高一":
                lines.append(f"profile[{pname}] military_photos={len(list(extracted.rglob('军训*.jpg')))}")
    except Exception as exc:
        lines.append(f"profile_extract=FAIL {exc!r}")
    try:
        from playwright.sync_api import sync_playwright

        with sync_playwright() as p:
            browser = p.chromium.launch(channel="msedge", headless=True)
            lines.append(f"playwright msedge=ok version={browser.version}")
            browser.close()
    except Exception as exc:
        lines.append(f"playwright msedge=FAIL {exc!r}")
    out = APP_DIR / "self_check.txt"
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> None:
    if "--self-check" in sys.argv:
        _self_check()
        return
    enable_dpi_awareness()
    root = tk.Tk()
    ZspjGuiApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
