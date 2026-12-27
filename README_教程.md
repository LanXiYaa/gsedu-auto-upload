# 综合素质评价 AI 智能批量上传工具 — 使用与取参教程

## 1. 环境准备

需要安装 Python 3.9+ 和 `requests`：

```powershell
pip install requests
```

> 可选：如果想直接拖入 `.pdf` / `.xlsx` / `.docx` 清单文件让 AI 自动读取，可额外安装：
> ```powershell
> pip install pypdf openpyxl python-docx
> ```
> 不安装也可以选择「直接在终端粘贴文字」。

## 2. 启动程序

```powershell
python upload_zspj_ai.py
```

主菜单功能：
- `1`：开始 AI 智能分析并上传活动
- `2`：配置 / 更新账号基础数据（含 Cookie / Token）
- `3`：绑定 / 更换大模型 API Key（OpenAI 兼容格式）
- `h`：在终端内随时查看参数获取教程

首次运行后，程序会询问是否将配置保存到本地 `user_profile.json`，下次启动免重复输入。

---

## 3. 如何获取账号基础参数

1. 用 Chrome 或 Edge 登录 [甘肃省综合素质评价系统](https://gaokao.gsedu.cn/newsocial/index.html)。
2. 按 `F12` 打开开发者工具，切换到 **Network（网络）** 标签。
3. 在 **Filter（筛选）** 中输入 `saveEventRecord`，并勾选 **Keep log（保留日志）**。
4. 在网页上任意手动提交一次活动（或点一次暂存），列表里会出现 `saveEventRecord?t=...`。
5. 点开这条请求：
   - **Headers（标头）→ Request Headers**：复制 `Cookie` 后面的**整串内容**。
   - **Payload（载荷）→ View source**：分别复制以下字段：
     - `token`
     - `UserID`
     - `SchoolID`
     - `SystemID`
     - （可选核对）`Grade`、`termID`、`termType`、`yearID`、`EducationStage`

### 已内置的活动类型（`eventCategoryID`）
目前脚本已内置全部五类（2026-12-25 抓包校准，2026-12-26 补充军训 ID）：
- 思想品德 → 党团活动：`919119187080511488`（学科 12）
- 思想品德 → 社团活动：`919119394446901248`（学科 13）
- 思想品德 → 志愿服务：`919119754016194560`（学科 13）
- 劳动与社会实践 → 日常生活劳动：`931545079874453504`（学科 13；`rootCategory` `919118377042968579`、`category` `919118377076523008`；表单无「次数」、带「成果呈现形式」=1）
- 劳动与社会实践 → 军训：`931547766846259200`（`eventCategoryName` 写「军训」，学科 12；`rootCategory`、`category` 同日常生活劳动；表单无「次数」、带「成果呈现形式」文字心得，每次上传/预览前由 AI 重写精简）

以后如需新增其他活动类型，在网页点开对应表单并抓一次 `saveEventRecord` 的 `Payload`，记下：
- `eventCategoryID`、`eventCategoryName`
- `eventFields` 中 `libraryID: 2`（`rootCategory`）与 `libraryID: 3`（`category`）
- 各类的学科值（`libraryID: 11`）及字段增删

---

## 4. 如何绑定大模型 API Key（OpenAI 兼容格式）

任选一个支持 OpenAI `/chat/completions` 接口的平台填入即可：

| 平台 | Base URL | 推荐模型 (`model`) |
| --- | --- | --- |
| OpenAI | `https://api.openai.com/v1` | `gpt-4o-mini` |
| DeepSeek | `https://api.deepseek.com/v1` | `deepseek-chat` |
| 硅基流动 | `https://api.siliconflow.cn/v1` | `Qwen/Qwen2.5-7B-Instruct` |
| 通义千问 | `https://dashscope.aliyuncs.com/compatible-mode/v1` | `qwen-plus` |
| 本地 Ollama | `http://localhost:11434/v1` | 本地已拉取模型名（API Key 任意填） |

---

## 5. 一键上传流程

1. 拖入**证明材料总文件夹**（程序会递归扫描所有图片/文档）。
2. 提供**所需提交项清单**（拖入文件或直接粘贴文字）。
3. 输入每项最多上传几张照片，以及补充要求（例如：`只上传党团活动，排除开学典礼和学生干部大会`）。
4. AI 自动匹配照片并解析每项活动的全部参数。
5. 程序自动检测并询问缺失信息：**班主任姓名 / 家长姓名 / 小区名称 / 班级 / 志愿服务地点机构证明人**。
6. 核对预览清单后：
   - `y`：一键上传并提交公示
   - `e`：排除部分编号
   - `s`：导出本次分析结果为 JSON
   - `d`：仅预览请求体，不实际上传

> [!CAUTION]
> **隐私与安全提醒**
> - `user_profile.json` 包含你的登录凭证（`Cookie` / `token`）和 API Key，**绝对不要发给他人或上传到网盘/GitHub**。
> - 分享工具时，只需分享 `upload_zspj_ai.py` 和 `README_教程.md` 这两个文件。
> - `Cookie` 过期后重新抓包，启动程序选 `2 → 1` 仅更新 `Cookie` 与 `Token` 即可。

---

## 6. 图形版：内置配置（高一 / 高二）与历史记录（upload_zspj_gui.py）

```powershell
pip install requests playwright
python upload_zspj_gui.py
```

- **内置提交配置「兰州二中高二」与「兰州二中高一」**：在「智能分析与上传」顶部选择后点【加载配置】。
  首次加载会解压随程序附带的 `profiles\兰州二中高二.zip`（105 MB，20 条活动）或
  `profiles\兰州二中高一.zip`（123 MB，22 条活动，含军训）到 `profiles\<名称>\`，
  自动按活动名称匹配照片（每项取 `每项最多照片数` 张），列出 PDF 里全部活动条目。
  高一压缩包里只打包了 138 张照片和 2 个 PDF，没有把 `高一.json` 和指导视频打进去。
- **自行勾选提交**：表格第一列「选」里 ☑/☐ 可直接点击切换，选中行按空格可批量切换。
  **双击某行的「附件」列**可以打开照片弹窗：点【添加照片 / 材料...】选择自己电脑里的图片或证明文件，
  也可删除选中项、上移/下移调整上传顺序，弹窗里还能勾选「保存后勾选此项」。
  没有照片、或备注写了「仅限…」「服务证明…」的项目默认不勾选（避免误交），
  其余材料齐全的项目默认勾选（高二 20 条默认勾选 13 条；高一 22 条默认勾选 14 条），
  可自行调整后点【一键上传并提交公示】——只提交已勾选条目。
  内置分类 ID（均已内置，无需额外抓参）：党团活动 `919119187080511488`、
  社团活动 `919119394446901248`、志愿服务 `919119754016194560`、
  日常生活劳动 `931545079874453504`、军训 `931547766846259200`
  （后两者 root `919118377042968579` / category `919118377076523008`）。
  学科：党团活动、军训发 12，其余三类发 13；日常生活劳动不发「次数」、多发「成果呈现形式」=1，
  军训同样不发「次数」，「成果呈现形式」是一段文字心得。
  **军训的成果文字每次点上传或 Dry-run 预览时都会调用已配置的大模型重新改写、精简到约 30 字内**
  （每次措辞不同；始终以原文重写，不会越改越短）；未配置大模型时会提示并跳到「大模型 API 配置」。
  军训照片 `军训1~6.jpg` 已随高一配置内置，默认取前 2 张；九一八活动会自动跳过与 1 号重复的
  `爱国主义教育2.jpg`；运动会优先取「运动会1/2.jpg」而不是「星光夜」。
  学生个人信息（UserID、SchoolID、SystemID、token 等）从「账号与抓参」实时读取，不写死在配置里。
  提交高一前请先用高一账号登录并点【启动浏览器并抓参】保存参数（termID=1、yearID=101、
  Grade/gradeID=1012026）；若当前保存的学段参数与所选内置配置不一致，正式提交前会弹窗提醒并默认取消。
  「学生在校生活劳动」已内嵌 2 张宿舍劳动照片（宿舍劳动1/2.jpg），可在表格里双击附件替换。
- **历史记录**：每次【AI 自动分析】和【加载配置】都会自动追加到程序目录的
  `analysis_history.json`（最多保留 100 条），也可点【保存当前结果】手动存档。
  点【历史记录】可预览、恢复到工作区或删除旧记录；历史里同时保存了清单原文、
  大模型原始输出和动态补充信息（班主任/家长/小区/班级）。
- 注意：`profiles\兰州二中高二.zip` 和 `profiles\兰州二中高一.zip` 要和程序放在一起；源码里没把图片直接写成
  字符串（实测会让 Python 启动慢 9–15 秒），而是首次加载时自动解压并缓存。

---

## 7. 打包成 exe（单文件）

- 已打包产物：`dist\综素自动上传.exe`（约 280 MB），已内嵌 `profiles\兰州二中高二.zip`、`profiles\兰州二中高一.zip`、Playwright 驱动、requests、pypdf、openpyxl、python-docx，电脑上不用装 Python。
- 直接双击运行即可。首次加载「兰州二中高二」或「兰州二中高一」会在 exe 旁边自动解压出对应 `profiles\<名称>\`；
  `user_profile.json`、`analysis_history.json`、`browser_profile` 也都保存在 exe 同级目录，
  所以请先把 exe 放到**可写**的文件夹再运行（不要放在只读目录或压缩包预览里）。
- 重新打包命令（在脚本目录执行）：

```powershell
python -m pip install pyinstaller requests playwright pypdf openpyxl python-docx
python -m PyInstaller --noconfirm --clean --onefile --windowed --name "综素自动上传" --add-data "profiles\兰州二中高二.zip;profiles" --add-data "profiles\兰州二中高一.zip;profiles" upload_zspj_gui.py
```

- 自检：在命令行运行 `综素自动上传.exe --self-check`，会在 exe 旁生成 `self_check.txt`，
  检查两个内嵌压缩包、可选依赖、Playwright 启动 Edge 与两套内置配置解压是否正常。
