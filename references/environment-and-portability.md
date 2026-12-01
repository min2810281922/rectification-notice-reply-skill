# 运行环境与跨电脑部署

目标：把本 Skill 目录整个拷到另一台电脑，按本文装好环境后，能让 `scripts/build_case.py` 正确出表。本文写给 AI 代理和操作者，按节执行即可。

## 1. 最小运行环境

| 项 | 要求 | 备注 |
|---|---|---|
| 操作系统 | Windows / macOS / Linux 均可 | 生成 DOCX 不依赖任何操作系统专有功能 |
| Python | 3.9+（推荐 3.10~3.13） | 3.8 未测；3.13 已验证 |
| 依赖 | `python-docx>=1.1.0`（硬）；`Pillow>=10.0`（强烈建议） | python-docx 读写模板必需；Pillow 负责照片按 EXIF 转正、裁纯白边、压缩，缺失时降级为原图插入并打 WARN（手机竖拍会躺倒、DOCX 大十几倍） |
| 中文字体 | 系统装"宋体 / SimSun"、"黑体 / SimHei"或等效中文字体 | **只影响打开文件时显示**，不影响生成；缺字体时 Word/WPS 会替换为系统中文字体，版式基本保持 |
| 磁盘 | 包体约 0.5MB，模板与参考 PDF 均在包内 | 无需联网、无需在线服务 |

安装（在 Skill 根目录执行）：

```bash
python --version                       # 确认 3.9+
python -m pip install -r requirements.txt
python scripts/doctor.py               # 环境自检，全绿即可用
```

`doctor.py` 检查：Python 版本、python-docx 版本、Pillow（照片预处理）、内置模板是否齐全、可写目录、字体提示。任何一项失败都会打印明确原因；Pillow 缺失只提示不阻断。

## 2. 目录结构（拷贝时保持相对关系）

```
<skill 根目录>（名字随装法而定，本机为 ~/.workbuddy/skills/safety-hazard-rectification-reply/，
               zip 包解开后是 整改单及其回复 V1.2/；SKILL.md 的 name 才是展示名，含版本号）
├── SKILL.md                          # 技能入口：规则、流程、踩坑清单（先读）
├── requirements.txt                  # 依赖
├── assets/                           # 版式层：空白 DOCX 模板，永远不要改
│   ├── common/   case.example.json（回复单）、case.notice.example.json（通知单）
│   ├── guangdong/  GDAQ30308/30309、GD-B-215/216 + 附页模板
│   └── hunan/      监理2015-3/4 + 附页模板
├── references/                       # 规则细节
│   ├── data-model.md                 # case.json 字段与校验（写 JSON 前必读）
│   ├── workflow-details.md           # 字段映射、措辞、照片规则
│   ├── phrasing-library.md           # 按问题类型的整改句式（写整改描述前读）
│   ├── province-form-cards.md        # 各省表式栏目卡片
│   ├── provincial-forms.md           # 版本背景（备查）
│   ├── pitfalls.md                   # 踩坑全集 50 条，开头有「必读 8 条」
│   └── environment-and-portability.md# 本文
└── scripts/
    ├── build_case.py                 # 填充主程序（form 必填，无兜底表式）
    ├── doctor.py                     # 环境自检（含路径死链与体积闸）
    ├── verify_output.py              # 出稿校验（踩坑 16/17/24/30/32/34-37 的自动化，含 --notice 模式）
    ├── preview_check.py              # 一条命令导 PDF + 逐页 PNG（需 Word + pywin32 + pypdfium2）
    ├── regress.py                    # 十分支回归；改脚本后必跑，pack.py 打包前自动跑
    └── pack.py                       # 打交付包，排除缓存与项目档案，回归不过拒绝打包
```

**关键**：`build_case.py` 用 `os.path.dirname(__file__)` 反推 Skill 根目录去找 `assets/`，所以整个目录可以放在任意路径、任意盘符，**但不要只拷 `build_case.py` 一个文件**。

## 3. 标准调用

```bash
# 在任意工作目录执行，脚本路径写绝对路径
python <skill目录>/scripts/build_case.py <case.json 绝对路径> <输出目录绝对路径>

# 例
python scripts/build_case.py work/case_58.json C:/Users/me/Desktop
```

- `case.json` 里的照片路径：写绝对路径，或写**相对 case.json 所在目录**的相对路径（脚本自动解析，见 `main()`）；
- 输出文件名取 `case.json` 的 `out_name`，命令行第二个参数只指定目录；
- 退出码：`0` 成功、`1` 参数不足、`2` 校验失败（看 `ERROR` 行）。

## 4. 可选能力：导出 PDF 做视觉检查

交付物是 DOCX。出稿前建议导出 PDF 渲染成图逐页看一眼（踩坑 16），这一步**可选、且不是交付内容**。

**首选：一条命令（Windows + 装了 Word）**。先 `python -m pip install pywin32 pypdfium2`（均免费开源，装一次永久生效），再跑：

```bash
python scripts/preview_check.py "<docx 绝对路径>"
```

它自动导 PDF、渲染逐页 PNG，打印 Word/PDF 两边页数和图片路径（约 5 秒）；两边页数不一致会 WARN。PDF/PNG 是中间产物，看完即删。不要自己手写 COM 脚本——那正是踩坑 50 的来源。

没有 Word 时按系统选一种：

- **跨平台**：先装 `python -m pip install pypdfium2 Pillow`，再用 LibreOffice `soffice --headless --convert-to pdf` 导 PDF，用 pypdfium2 渲染 PNG 检查；
- **什么都没有**：跳过视觉检查，至少跑 `verify_output.py` 做结构校验（见第 6 节）。

下方 6 行写法只作手工兜底/诊断用，正常出稿直接用 `preview_check.py`。

**最短可复制的写法（2026-11-30 实测）**：把下面 6 行一次性贴进 PowerShell 工具，不要加 `try/catch`、不要加 `$ErrorActionPreference='Stop'`、不要中途写日志文件——这套组合一旦某步失败就会**整个脚本静默退出（exit 1、一行输出都没有）**，看起来像"Word 崩了"，实际上异常信息被吞掉了。要诊断就分段跑：

```powershell
$w = New-Object -ComObject Word.Application
$d = $w.Documents.Open("<docx 绝对路径>", $false, $true)
$d.ExportAsFixedFormat("<pdf 绝对路径>", 17)
$d.Close(0)
$w.Quit()
Test-Path "<pdf 绝对路径>"
```

- **中文路径不是问题**：目录名、文件名带中文（`output\通知单-XXX-××项目\监理通知单（XXX）…docx`）实测可正常打开与导出；目标放 `.workbuddy\tmp\` 也正常。**不要为了"避开中文"或"避开隐藏目录"多做一次复制**，那是白费一步。
- **偶发失败先查僵尸进程**：本机曾累积 5 个无窗口 `WINWORD.EXE`，此时 COM 调用可能卡住不返回。先 `Get-Process WINWORD | Where-Object {-not $_.MainWindowTitle} | Stop-Process`（**只杀无窗口的**，用户正在编辑的 Word 窗口标题非空，不能动），再重跑一次。
- **导完立刻渲染**：`pypdfium2` 读 PDF、`page.render(scale=150/72)` 出 PNG 再看图；PDF 与 PNG 都是中间产物，**看完即删**，不进交付。

## 5. .doc 原单回填的额外要求（仅 `form: "inline-original"`）

`python-docx` 读不了 `.doc`（Word 97-2003 二进制）。只有"原单回填"分支会把 `.doc` 转 `.docx`，按优先级：

1. **LibreOffice**（免费、跨平台）：安装后 `soffice` 在 PATH 里即可，脚本自动调用；
2. **Windows + Microsoft Word**：自动走 PowerShell COM；
3. 两者都没有 → 脚本**明确报错并停止**，提示先把 `.doc` 另存为 `.docx`。

其余所有分支（统表模板生成）即使输入通知单是 `.doc`/PDF/截图都不受影响——因为只从里面**读内容**，不拿它当模板。

## 6. 出稿自检（`verify_output.py`）

把踩坑 16 落地成可执行检查：

```bash
python scripts/verify_output.py <生成的.docx>
```

逐项核对并打印 PASS/FAIL：

1. 表头编号在右上角、正文与通知单编号一致，一单一回复；
2. 全文无"整改前未留存／需要说明的情况／附件：相关说明资料／本附页作为整改／照片用 A4 纸彩色打印"等模板提示或废弃注文残留；
3. 主表正文**条条一致地缩进两字**（条目悬挂缩进、说明段首行缩进，见踩坑 17/34），两端对齐、数字用 Times New Roman，行高按行数估算、无模板大空白；**回复单的缩进是"条条一致且不超过两字"，不是"必须无缩进"**（老规则已改，见踩坑 34）；
4. 附页每行单元格垂直居中、照片行高按页均分动态算（同页同类等高）；描述行：回复单 `atLeast 1.1cm`，通知单 `atLeast 1.3cm`（"问题描述："标签与问题原文同段，不拆两行）；
5. 每组照片格有图且组内不跨页（`cantSplit`）；
6. 没有整改前照片的组 `gridSpan=2` 合并为单栏；
7. 脚本 PASS 后仍要用 Word 打开或导 PDF 逐页目检：编号不在中间、正文前无空格、字体居中、表格无过大留白（踩坑 24）。**再换一个渲染器看一遍页数**（预览面板、WPS 或 LibreOffice）——Word 装得下不代表别的渲染器装得下，常见表现是"某页只剩一个（续）页眉、下面全空"（踩坑 40）；页数按"主表页数＋附页表格数"核对（附页每页最多 2 组，描述长时会自动变成 1 组，⌈组数/2⌉ 只是下限，见踩坑 43）。目检用的 PDF 和渲染出的 png 是中间产物，检查完即删，**不进交付**；交付只给一份 DOCX。
8. **WPS 本机已装（per-user，路径 `%LOCALAPPDATA%\Kingsoft\WPS Office\<版本>\office6\wps.exe`）**：`wps.exe "<docx 绝对路径>"` 可直接打开；**WPS 状态栏不显示"第 X 页 / 共 N 页"**（那是 Word 的写法，2026-11-30 用户实测反馈"状态栏没有这句话"），WPS 的页码框只显示 `1/3` 这种"当前页/总页"数字，且在**页面视图**下才出现：左下角数字框 = 当前页/总页，点它弹"定位"；也可以在**视图 → 缩略图**左侧数页，或 Ctrl+P 打印预览看底部"共 N 页"，或 Ctrl+End 跳到文末看页码是否等于预期页数。**注意三点**：① 本机安全策略禁止从 PowerShell/Python 实例化 `KWPS.Application`（提示 "COM object instantiation can run arbitrary code"），所以 **WPS 不能像 Word 那样脚本导 PDF**，WPS 目检只能人工看或截图，不要写自动化的 WPS 导出脚本；② WPS 安装会顺带加一台虚拟打印机"导出为WPS PDF"，不影响默认打印机；③ 装完会**自动升级并在同目录留下多个版本共存**（2026-11-30 实测装的是 12.1.0.24657，几分钟后自动升到 12.1.0.29690），`doctor.py` 按版本号倒序取最新那个，判断可用即可；WPS 打开文件会在同目录留 `~$<文件名>.docx` 锁文件，属正常现象（看到它就说明 WPS 正开着这份文件），交付打包前记得剔掉。
9. **Word 导 PDF 的坑（2026-11-30 更正）**：此前记过"`ExportAsFixedFormat` 目标别放 `.workbuddy\tmp\` 这类隐藏目录，会让 WINWORD 崩"，**这条归因是错的，已作废**——同日复测在 `.workbuddy\tmp\` 下、在中文名与中文目录下导出均成功。真实原因有两类：① **脚本写法**：`try/catch` + `$ErrorActionPreference='Stop'` + 脚本中途 `Set-Content` 的组合，一旦某步异常就整套静默退出（exit 1、零输出），把真正的报错吞掉了——诊断时分段跑，别包 try/catch（完整写法见第 4 节）；② **残留进程**：本机同时挂 5 个无窗口 `WINWORD.EXE` 时 COM 调 `Documents.Open` 会卡住不返回，先 `Get-Process WINWORD | Where-Object {-not $_.MainWindowTitle} | Stop-Process`（只杀无窗口的，别动用户开着的窗口）再重试。**教训：偶发失败不许直接下"某路径有毒"的结论，做对照实验（换一个变量、其余不变）复现两次再写进文档，否则会把用户和后来的自己一起带偏。**

**通知单（`output: notice`）另加**：① "致"=施工单位（不是监理）；② 编号在右上角、与用户给的逐字一致；③ 整改期限=用户给的或发文日期+3 天、表述"截止××日前"；④ 问题照片附页为三行单栏（表头／问题照片／问题描述），无整改前后对照、无底部注文；⑤ 签章/签收栏留空；⑥ 借版式改已删官方表号；⑦ 内容区段前距只在末段（"现要求贵司…"）留 22 磅当空行，其余段为 0，且正文里不得出现空段落；⑧ 表底"注：本表一式三份"仍在第 1 页、没被挤成孤行。

任何 FAIL 都要回去改 `case.json` 或脚本，不要带病交付。

## 7. 换电脑后常见故障

| 现象 | 原因 | 处理 |
|---|---|---|
| `ModuleNotFoundError: docx` | 没装 python-docx | `python -m pip install -r requirements.txt` |
| `模板不存在：…/assets/...` | 只拷了脚本没拷 assets，或目录结构被改 | 整包拷贝，保持 `scripts/` 与 `assets/` 同级 |
| 生成的 DOCX 中文全是方框 | 本机无中文字体（多见于极简 Linux） | 装宋体/黑体或 `fonts-noto-cjk`；文件本身没问题 |
| `原单是 .doc 旧格式…` 报错 | inline-original 分支且无转换工具 | 另存为 .docx，或装 LibreOffice |
| 编号跑到表头中间 | 换了自制模板，制表位不是两个 | 只改 JSON 不换模板；必须用包内 `assets/hunan/` 模板 |
| 页数突然变多、脚注单独一页 | 正文条目多、行高压太大 | 已在脚本按行数估算行高；若仍溢出，降 `reply.note_font` 到 9 |
| 某页只剩「（续）」页眉、下面全空 | 该页内容贴满版心，别的渲染器比 Word 多算一点行高，整组被推到下一页 | 脚本已留 2.6cm 安全池；若手改过行高，恢复默认或把照片行再收 0.5cm |
| 图片贴线或溢框 | 照片超 8.2cm | 脚本自动等比缩放；手工插图时限宽 8.2cm |
| 输出目录不存在 | 命令行目录没建 | 脚本会自动 `os.makedirs`，或手动建 |
| 文件名乱码 | 终端编码问题 | 文件本身 UTF-8 正常，用资源管理器看 |

## 8. 部署自检清单（换电脑后逐项打勾）

- [ ] `python scripts/doctor.py` 全绿
- [ ] `python scripts/build_case.py assets/common/case.example.json <临时目录>` 能出 DOCX（示例照片路径要替换为真实图片，或先用无照片的小 case）
- [ ] 用第 6 节 `verify_output.py` 校验通过
- [ ] 打开生成的 DOCX，确认表格线、下划线、签章栏空白都在
- [ ] 确认表号与省份/类别对应（广东安全 GDAQ30309、广东质量 GD-B-216、湖南 监理2015-4）

## 9. 只有 WPS、电脑配置低（如 i5 六代 / 4GB）怎么部署

**核心事实：生成 DOCX 不依赖 Word，也不依赖 WPS。** `build_case.py` 只用 Python + `python-docx` + `Pillow`，i5 六代足够（出稿 1~2 秒，12 组照片压图也就十几秒）。WPS 只负责**打开成品、人工数页数**。

**最小安装（别多装）**：Python 3.9+（Win10/11），`python -m pip install python-docx Pillow`，WPS。
- 不用装 Word、`pywin32`、`pypdfium2`、`LibreOffice`——只有要自动导 PDF/渲染 PNG 或处理 `.doc` 底稿时才需要。
- **Win7 装不上新版 Python**：不要在 Win7 上出单。用 Win10/11 机器生成 DOCX，拷到旧机用 WPS 打开即可。
- 离线机器：联网机先 `pip download python-docx Pillow -d wheels`，把 `wheels` 和 skill 包一起拷过去，再 `pip install --no-index --find-links wheels python-docx Pillow`。两边 Python 位数必须一致（`python -c "import platform; print(platform.architecture())"`）。
- 整包 0.5MB，必须**整目录拷**（`build_case.py` 靠相对路径找 `assets/`）；不要只拷一个脚本。

**目检的替代做法**（`preview_check.py` 靠 Word COM，只有 WPS 时不可用）：
1. 用 WPS 自带「输出为 PDF」或装 WPS 时附带的「导出为WPS PDF」虚拟打印机导 PDF，直接在 WPS 里翻页看；
2. WPS 状态栏左下角只显示 `1/3` 这种「当前页/总页」（不是 Word 的「第 1 页 / 共 3 页」），必须切到**页面视图**才出现；也可 Ctrl+P 打印预览或缩略图视图数页；
3. 要 PNG 就把 PDF 拷到有 Word 的机器跑 `preview_check.py`，或在低配机只装 `pypdfium2` 单独渲染；
4. LibreOffice 免费但体积大，仅当这台机器要长期批量出单、或要处理 `.doc` 原单回填时才值得装。

**低配机上的两条纪律**：
- **`verify_output.py` 不能省**（纯 Python，任何机器都能跑）——没有 Word 目检时，它是结构上的主闸门；页数仍要在 WPS 里人工看一眼。
- **别在 WPS 里改完另存覆盖成品**：WPS 重新保存可能让版式漂移；要改就改数据重出。WPS 打开时生成的 `~$` 锁文件属正常，别删、别打包。

**另外两件不随电脑走的事**：① 打包排除了 `projects/*.json`，换机后没有项目记忆，每次要给全工程名称/监理/施工；确需带过去就单独拷该 JSON，但里面有真实单位名称，注意别外传。② 表式红线不因电脑变化——先确认工程所在省和签发方；没有内置样表的省份要让对方提供本省统表，绝不因为“对方电脑上没模板”就自编一张。
