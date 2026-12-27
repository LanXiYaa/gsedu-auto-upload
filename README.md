# 综素自动上传 · 甘肃省综合素质评价辅助工具

面向甘肃省综合素质评价系统（`gaokao.gsedu.cn`）的桌面辅助工具：可见浏览器自动抓取登录参数、AI 分析活动与证明材料、勾选后批量上传提交，并把每次分析结果存进历史记录。

> **本仓库是脱敏后的源码仓库。** 出于隐私与文件体积原因，以下文件**没有**也不可能包含在仓库里：
> - `user_profile.json`、`config.json`：含你的登录 Cookie / token / API Key，已被 `.gitignore` 排除；
> - `analysis_history.json`、`tasks*.json`：含个人分析结果；
> - `browser_profile/`：登录态浏览器资料；
> - `profiles/`：内置配置的照片压缩包与解压后的学生照片；
> - `dist/`：打包好的 exe（约 280 MB，超过 GitHub 单文件限制，且内嵌上述照片）。
>
> 可直接下载的 Windows 可执行文件见 **[Releases · v1.0.0](https://github.com/LanXiYaa/gsedu-auto-upload/releases/tag/v1.0.0)**：
> [`ZongsuAutoUpload-v1.0.0.exe`](https://github.com/LanXiYaa/gsedu-auto-upload/releases/download/v1.0.0/ZongsuAutoUpload-v1.0.0.exe)（约 283 MB）。
> 新版 exe 已把两套内置配置压缩包嵌入程序内部；仓库仍只放源码。

## 功能

- **图形界面**（`upload_zspj_gui.py`，Tkinter + ttk）
  - 「账号与自动抓参」：用 Playwright 以可见、已隐藏自动化指纹的方式打开浏览器；登录后自动读取 `sessionStorage` 并监听 `saveEventRecord` 请求，持续更新 Cookie / token / UserID / SchoolID / SystemID / 学段与分类参数，会保存全部参数。
  - 「大模型 API 配置」：任意 OpenAI 兼容的 `/chat/completions` 接口。
  - 「智能分析与上传」：选择证明材料文件夹与清单，AI 自动匹配照片并解析参数；加载内置提交配置后可直接在表格里勾选项目；支持双击「附件」增删/排序照片、导出 JSON、Dry-run 预览、一键上传并提交公示。
  - 「历史记录」：每次 AI 分析或加载内置配置都会追加保存，可预览、恢复、删除（最多 100 条）。
  - 「使用与取参教程」：内置详细的抓参与配置说明。
- **命令行版**（`upload_zspj_ai.py`）与 **交互版**（`upload_zspj_interactive.py`）、**纯上传脚本**（`upload_zspj.py`）。

> 说明：源码中保留了「兰州二中高二 / 兰州二中高一」两套内置配置的元数据（活动条目、分类 ID、照片匹配规则等），这样打包时把 `profiles/兰州二中高二.zip`、`profiles/兰州二中高一.zip` 放到脚本旁即可使用。**仓库不提供这两个压缩包**；没有压缩包时依然可以使用「AI 自动分析」流程，或换成你自己的配置。

## 快速开始

环境：Windows 10/11，Python 3.9+。

```powershell
pip install -r requirements.txt
playwright install msedge    # 若本机已装 Edge/Chrome 可省略
python upload_zspj_gui.py
```

命令行版本：

```powershell
python upload_zspj_ai.py
```

更详细的抓参、API Key、内置配置与打包说明见 [README_教程.md](README_教程.md)。

## 打包 exe

先把 `profiles\兰州二中高二.zip`、`profiles\兰州二中高一.zip` 放到脚本目录，再执行：

```powershell
python -m PyInstaller --noconfirm --clean --onefile --windowed --name "综素自动上传" `
  --add-data "profiles\兰州二中高二.zip;profiles" `
  --add-data "profiles\兰州二中高一.zip;profiles" upload_zspj_gui.py
```

自检：`dist\综素自动上传.exe --self-check`，会在 exe 旁写入 `self_check.txt`。

## 目录

| 文件 | 说明 |
| --- | --- |
| `upload_zspj_gui.py` | 图形版主程序（推荐） |
| `upload_zspj_ai.py` | 命令行 AI 分析版 |
| `upload_zspj_interactive.py` | 交互式命令行版 |
| `upload_zspj.py` | 基础上传脚本 |
| `综素自动上传.spec` | PyInstaller 打包配置 |
| `README_教程.md` | 完整使用与取参教程 |
| `tasks.example.json` | 任务清单示例 |

## 注意

- 所有登录凭证只保存在本机程序目录的 `user_profile.json` 中；本仓库不包含任何真实 Cookie、token 或 API Key。
- 请遵守所在学校与平台的规章制度，仅提交本人真实、合规的材料；工具不会绕过平台的身份与内容审核。
