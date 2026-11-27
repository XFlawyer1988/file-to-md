# file-to-md

把本地常见文档统一转换为 Markdown 的小工具，转换引擎为 **MinerU**。所有产物与临时文件均限定在工作区内。

## 1. 目录结构

```
<工作区>/
├── file-to-md/
│   ├── 开始按钮.bat        双击入口：选择文件（可多选）
│   ├── 选择文件夹.bat      双击入口：选择整个文件夹（含子文件夹）
│   ├── launch.bat          两个入口共用的纯 ASCII 启动逻辑（定位 Python 并转调界面层）
│   ├── launcher_ui.py      启动界面：系统对话框、中文提示、退出码回传
│   ├── file_to_md.py       主脚本（仅依赖 Python 标准库）
│   ├── requirements.txt
│   └── README.md
├── output/
│   └── markdown/           转换结果（默认输出目录）
│       ├── 案例摘要.md
│       └── assets/<名称>/   MinerU 输出了图片目录时，图片搬到这里
└── .tmp/file-to-md/        运行期临时目录（成功即清理，--keep-temp 保留）
```

## 2. 支持的输入

| 类别 | 扩展名 | 处理路径 |
| --- | --- | --- |
| PDF | `.pdf` | MinerU 直读（含扫描件 OCR） |
| 图片 | `.png .jpg .jpeg .bmp .tif .tiff .webp` | MinerU 直读 |
| Excel | `.xlsx .xls` | LibreOffice 转 PDF → MinerU |
| Word | `.docx .doc` | LibreOffice 转 PDF → MinerU |
| PPT | `.pptx .ppt` | LibreOffice 转 PDF → MinerU |

缺少 LibreOffice 时，Office 类文件可用 `--native-fallback` 走纯 Python 提取（xlsx 表格、docx 段落与表格）。该路径不经过 MinerU，结果会在“转换路径”中标注为“原生提取”。

## 3. 环境准备

```bash
# 转换引擎（必需）
pip install -U "mineru[core]"

# 可选：Office → PDF 依赖系统安装 LibreOffice
#   https://www.libreoffice.org/download/

# 可选：原生兜底所需
pip install openpyxl python-docx
```

建议用安装 MinerU 的同一解释器运行脚本，避免 `pip` 与 `python` 指向不同环境。

## 4. MinerU 命令行形态适配

MinerU 各版本 CLI 不兼容，脚本启动时自动探测并选择：

| 形态 | 触发条件 | 使用命令 |
| --- | --- | --- |
| `kit`（首选） | 存在 `mineru-kit` | `mineru-kit parse <文件> -o <目录> -f markdown` |
| `classic` | `mineru --help` 含 `-p` / `-o` | `mineru -p <文件> -o <目录> -b pipeline` |
| `server` | 4.x 但无 `mineru-kit` | `mineru parse <文件> -o <文件.md>`（自动拉起本地 server） |

`--dry-run` 会打印实际识别到的形态与版本。

## 5. 用法

```bash
# 单文件
python file_to_md.py "D:/案件/材料/保险合同.pdf"

# 多文件混合
python file_to_md.py 合同.pdf 票据.jpg 台账.xlsx

# 整个文件夹（含所有子文件夹，默认即递归）
python file_to_md.py "D:/01-工作材料/2026年材料"

# 只处理第一层，不进入子文件夹
python file_to_md.py "D:/案件/材料" --no-recursive

# 扫描件强制走 OCR；输出已存在时另存副本
python file_to_md.py 扫描件.pdf --ocr-mode ocr --if-exists rename

# 只看计划不执行（会列出「源文件 → 目标 Markdown」的对应关系）
python file_to_md.py 材料 --dry-run

# 机器可读输出
python file_to_md.py 材料.pdf --json
```

### 文件夹转换后的输出结构

传入文件夹时，输出目录会**原样保留输入的目录层级**：以输入文件夹本身的名称为根，子文件夹逐层对应，文件名只把扩展名换成 `.md`。空文件夹不产生输出。

```
输入                                    输出（output/markdown/）
D:/01-工作材料/2026年材料/              →  2026年材料/
├── 民事答辩状.pdf                      →  ├── 民事答辩状.md
├── 证据/                               →  ├── 证据/
│   ├── 证据清单.xlsx                   →  │   ├── 证据清单.md
│   └── 附件/费用表.pdf                 →  │   └── 附件/费用表.md
└── 往来函件/                           →  └── 往来函件/
    └── 催告函.pdf                      →      └── 催告函.md
```

同时传入多个文件夹时，各自在输出根下建立同名子树，互不覆盖。若希望全部平铺到输出根（旧行为），加 `--flat`。

## 6. 双击启动（Windows）

`开始按钮.bat` 是本工具的双击入口，与 `file_to_md.py` 放在同一目录即可：

| 操作 | 效果 |
| --- | --- |
| 双击 `开始按钮.bat` | 弹出 Windows 系统文件选择框，选中文件（可 Ctrl 多选）后自动开始转换 |
| 双击 `选择文件夹.bat` | 弹出系统文件夹选择框，选中后递归转换其中所有材料并保留目录结构 |
| 把文件/文件夹拖到任一入口图标上 | 直接以拖入的路径作为参数运行，跳过对话框 |
| `开始按钮.bat --manual` | 不弹对话框，改为粘贴路径后回车 |

文件选择框由 `comdlg32!GetOpenFileNameW` 提供，文件夹选择框由 `shell32!SHBrowseForFolderW` 提供，均为系统原生对话框。文件筛选栏已按支持格式分组（PDF / 图片 / Word / Excel / PowerPoint / 所有文件），默认打开桌面目录。全程鼠标点选，无需键盘输入。两个入口共用 `launch.bat`（纯 ASCII）里的定位逻辑，中文界面统一由 `launcher_ui.py` 输出。

启动器自动完成的工作：

1. **定位工作目录**：用 `%~dp0` 取自身所在目录并 `cd /d` 切换，路径含中文或空格都不受影响；
2. **定位 Python**：依次尝试 `.venv\Scripts\python.exe` → `D:\.workbuddy\...\envs\default\Scripts\python.exe` → `python` → `py`，并校验版本 ≥ 3.10；命中 D 盘环境时把其 `Scripts` 目录临时加入 `PATH`，保证 `mineru-kit` 能被主脚本发现；
3. **传入默认参数**：批处理顶部 `set "FM_DEFAULT_ARGS=--native-fallback"`，可在该行增删参数（如改成 `--if-exists rename`）；`launcher_ui.py` 会去重后附加到命令行。直接运行 `launcher_ui.py` 时使用同一默认值，把该变量设为空字符串则不附加任何参数；
4. **保留窗口**：结束后等待回车，便于查看“产出”路径与报错信息；退出码与主脚本一致（0 成功 / 1 部分失败 / 2 失败）。

界面文字由 `launcher_ui.py` 输出，`开始按钮.bat` 自身保持纯 ASCII，避免 cmd 在中文代码页下解析多字节批处理文件出现错位。若双击后无反应，通常是没有关联 `.bat` 文件类型，可在命令行执行 `cmd /c "开始按钮.bat"` 验证；若系统对话框异常，会在控制台提示并自动退回到粘贴路径模式。

## 7. 参数

| 参数 | 说明 | 默认 |
| --- | --- | --- |
| `inputs` | 一个或多个文件/目录 | 必填 |
| `-o, --out-dir` | 输出目录，必须位于工作区内 | `<工作区>/output/markdown` |
| `--if-exists` | 目标同名文件已存在时：`skip` / `overwrite` / `rename` | `skip` |
| `--front-matter` | 在 MD 头部写入 `source`、`converted_at` 等 YAML 元信息 | 关 |
| `--keep-temp` | 保留临时目录与 MinerU 日志（排错用） | 关 |
| `--tier` | 4.x 解析档位：`flash` / `basic` / `standard` / `advanced` | 由 MinerU 决定 |
| `--ocr-mode` | 4.x 文本获取方式：`auto` / `txt` / `ocr` | `auto` |
| `--pages` | 页范围，如 `1-5,8`（4.x） | 全部 |
| `--chunk-pages` | PDF 每 N 页一段转换后合并，降低内存峰值 | `0`（不分段，内存不足时自动按 5 页重试） |
| `--exclude` | 跳过指定名称的子文件夹，可重复 | — |
| `--keep-inline-images` | 保留 base64 内嵌图片（默认抽成 assets/ 独立文件） | 关 |
| `-b, --backend` | 解析后端（仅 `classic`） | 由 MinerU 决定 |
| `-l, --lang` | OCR 语言（仅 `classic`） | 由 MinerU 决定 |
| `-d, --device` | 推理设备：`cpu` / `auto` / `gpu` | `cpu`（最省内存） |
| `--formula` / `--no-formula` | 公式解析开关（仅 `classic`） | MinerU 默认 |
| `--table` / `--no-table` | 表格解析开关（仅 `classic`） | MinerU 默认 |
| `-e, --source` | 模型来源（仅 `classic`） | MinerU 默认 |
| `--mineru-cmd` | 指定 MinerU 可执行文件 | 自动查找 |
| `--mineru-arg` | 透传额外参数，可重复 | — |
| `--mineru-home` | MinerU 工作目录（模型与缓存），即 `MINERU_HOME` | `~/.mineru` |
| `--allow-telemetry` | 允许 MinerU 上报遥测 | 关（默认禁用） |
| `--mem-min-free` | 开始每个文件前要求的最小可用物理内存（GB） | `3.0` |
| `--mem-floor` | 转换中可用内存跌破此值即终止 MinerU（GB） | `1.2` |
| `--mem-wait` | 内存不足时最多等待秒数 | `60` |
| `--mem-interval` | 内存采样间隔秒数 | `2.0` |
| `--max-mem-gb` | 给 MinerU 进程设硬性内存上限（GB），0 为不限 | `0` |
| `--no-mem-guard` | 关闭内存保护（不建议） | 关 |
| `--mem-report` | 只打印当前内存状况后退出 | — |
| `--flat` | 不还原目录结构，全部平铺到输出根 | 关 |
| `-r, --recursive` | 输入为目录时递归处理子文件夹 | 开 |
| `--no-recursive` | 只处理目录第一层文件 | — |
| `--timeout` | 单文件超时秒数 | 1800 |
| `--soffice` | LibreOffice 路径 | 自动查找 |
| `--native-fallback` | 无 LibreOffice 时用纯 Python 提取 | 关 |
| `--dry-run` | 仅打印计划 | 关 |
| `--json` | JSON 格式输出结果 | 关 |
| `-q, --quiet` | 减少过程日志 | 关 |

## 8. 内存保护与串行执行

MinerU 4.x 的本地解析会在进程内加载视觉语言模型（VLM）与版面/OCR 模型，是内存消耗的主要来源。实测（16 GB 内存机器，基线占用约 72%）：

| 模式 | 起始可用内存 | 最低可用内存 | 结果 |
| --- | --- | --- | --- |
| 默认 GPU（核显 DirectML） | 4.4 GB | 跌破 1.2 GB 仍继续上涨 | 已触发看门狗终止；不设保护时会拖入大量换页，表现为整机卡死 |
| 强制 CPU | 4.4 GB | 2.3 GB | 正常完成，约 48～85 秒/单页 |

核显的“GPU”显存由系统内存共享，模型会在内存中多留一份副本，因此默认改为 CPU 推理：速度差异有限，但内存占用约减半。

脚本内置三层保护（默认开启）：

1. **前置闸门**：开始每个文件前检查可用物理内存，低于 `--mem-min-free`（默认 3.0 GB）先等待最多 `--mem-wait` 秒；仍不达标则放弃该文件，并在结果中说明原因。
2. **运行时看门狗**：转换过程中每 `--mem-interval` 秒（默认 2 秒）采样一次，可用内存跌破 `--mem-floor`（默认 1.2 GB）立即终止 MinerU 子进程，避免系统进入换页卡死；日志会记录“解析期间最低可用内存”。
3. **可选硬上限**：`--max-mem-gb` 通过 Windows 作业对象（Job Object）为 MinerU 设置进程内存上限，超限由系统直接拒绝分配，属最后一道兜底。默认 0（不限制）。

内存保护触发时会**终止整批任务**，剩余文件标记为“跳过”，避免对每个文件重复等待。

**串行执行**：无论传入多少个文件，脚本始终逐个调用 MinerU，一个结束才启动下一个；日志会打印“执行方式：串行”与“第 n/N 个”。MinerU 本身不再并行，也不会同时驻留多个模型实例。

使用建议：

```bash
python file_to_md.py 材料.pdf --mem-report      # 先看内存是否够
python file_to_md.py 材料.pdf --max-mem-gb 4    # 硬上限兜底
python file_to_md.py 材料.pdf -d auto           # 有独立显卡时可试 GPU
```

经验值：单文件解析建议预留 **3 GB 以上**可用内存；若同时开着浏览器、微信等程序，先关闭部分再转换。

## 9. 行为约定

- **路径边界**：`-o` 若解析到工作区之外，直接报错退出；临时文件写在 `<工作区>/.tmp/file-to-md/`，单文件处理完毕即删除；MinerU 子进程的工作目录也限定在临时目录内。
- **目录结构还原**：输入为文件夹时，输出按「输入文件夹名 + 内部相对路径」逐层对应；不同文件夹的同名文件因此不会互相覆盖（如 `A/答辩状.pdf` → `A/答辩状.md`，`B/答辩状.pdf` → `B/答辩状.md`）。输入的文件本身仍直接落在输出根。
- **自动跳过产物目录**：若输入的文件夹恰好包含 `output/` 或 `.tmp/`（例如误把整个工作区传进去），这两处会被排除，避免把已生成的 Markdown 再转一遍。
- **大文件自动分段**：PDF 页数多时单次加载会撑爆内存。若一次解析因内存不足被中止，脚本会自动按 5 页一段重试并合并；也可用 `--chunk-pages N` 主动指定段大小。实测 53 页扫描件按 6 页分段，峰值只需约 2 GB 进程内存。
- **内嵌图片抽取**：MinerU 对部分带图 PDF 会把图片写成 base64 data URI，单个 md 可膨胀到数 MB。默认抽成 `assets/<文件名>/img_00x.jpg` 并改写链接，md 体积回到正常量级；需要保留原样时加 `--keep-inline-images`。
- **在线服务不启用**：脚本从不传 `--remote`，全部走本地推理，文件不出本机。
- **遥测默认关闭**：运行时注入 `MINERU_TELEMETRY_DISABLED=1`，如需上报用 `--allow-telemetry`。
- **模型缓存**：首次运行会下载模型到 `MINERU_HOME`（默认 `~/.mineru/models`，约 1.4 GB）。这是运行时缓存而非转换结果；如需固定到特定目录，用 `--mineru-home`。
- **重名处理**：同名不同源的输入，按 `--if-exists` 决定跳过、覆盖或加 `_2` 后缀另存。
- **图片资源**：MinerU 若输出 `images/` 目录，会搬到 `output/markdown/assets/<名称>/` 并同步改写 MD 内链接（4.x 常见为整页图文解析，通常不产出图片目录）。
- **退出码**：`0` 全部成功；`1` 部分失败；`2` 参数错误、无可转换文件或全部失败。
- **可重复执行**：默认 `--if-exists skip`，重复运行不会覆盖既有成果；需要刷新时显式加 `--if-exists overwrite`。

## 10. 常见问题

**提示“未检测到可用的 MinerU 命令行”**
说明 `mineru` / `mineru-kit` 不在当前 PATH。先确认安装与当前解释器一致，或用 `--mineru-cmd` 指定可执行文件完整路径。

**转换很慢**
首次运行需加载并初始化本地 VLM 模型，CPU 环境下单页约需 1～3 分钟，之后单文件仍有模型加载开销；批量处理建议一次传入多个文件，或适当放大 `--timeout`。

**MinerU 退出码非 0 / 超时**
脚本会打印日志尾部。加 `--keep-temp` 保留 `.tmp/file-to-md/job-*/mineru.log` 查看完整报错。

**Office 文件报“需要 LibreOffice”**
安装 LibreOffice，或改用 `--native-fallback`（仅提取文字与表格，不做版面还原）。

**扫描件识别不准**
显式指定 `--ocr-mode ocr`；`auto` 模式下 MinerU 会自行判断文本层是否存在。

**转换时电脑变卡、风扇狂转，甚至卡死**
这是物理内存被耗尽后大量换页导致。先运行 `--mem-report` 看可用内存；不足时关闭浏览器等程序，再用 `--max-mem-gb` 设一个硬上限。默认已启用 CPU 推理与内存看门狗，若曾被改过 `-d auto`，改回 `-d cpu`。
