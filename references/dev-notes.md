# 开发备忘（改脚本 / 调版式时才读）

> 本文件只给**维护脚本的人**看。用 skill 出单的模型不需要读这里——排版参数、行高算法、函数名、Word XML 细节全在这里，`SKILL.md` 只留操作规则。
> 动 `build_case.py` / `verify_output.py` / 模板之前通读；改完必跑 `python scripts/regress.py`（十分支）与 `python scripts/doctor.py`。

## 1. 三层架构与不变量

| 层 | 载体 | 职责 | 不许做什么 |
|---|---|---|---|
| 版式层 | `assets/<省>/...空白模板.docx` | 字号、行高、线宽、表号、签章栏锁死 | 不在脚本里画线、算坐标 |
| 数据层 | 一份 `case.json` | 工程/通知单/逐条内容/照片路径 | 不放版式参数（行高、缩进、字号） |
| 填充层 | `scripts/build_case.py` | 读 JSON → 校验 → 填模板 → 生成附页 | 不新增栏目、不改模板版式 |

不变量：模板永远不动；JSON 只带变量；脚本只把变量放进固定位置。把 line width / cm / EMU 写进 JSON 等于自写排版引擎，必然丢掉"和原件一模一样"。

## 2. 模板清单（一律复制填表，不从零画）

| 用途 | 路径 |
|---|---|
| 广东安全通知单 GDAQ30308 | `assets/guangdong/GDAQ30308-安全隐患整改通知-空白模板.docx` |
| 广东安全回复单 GDAQ30309 | `assets/guangdong/GDAQ30309-安全隐患整改通知回复-空白模板.docx` |
| 广东质量通知单 GD-B-215 | `assets/guangdong/GD-B-215-监理通知单-空白模板.docx` |
| 广东质量回复单 GD-B-216 | `assets/guangdong/GD-B-216-监理通知回复单-空白模板.docx` |
| 湖南通知单 监理2015-3 | `assets/hunan/监理2015-3-监理通知单-空白模板.docx` |
| 湖南回复单 监理2015-4 | `assets/hunan/监理2015-4-监理通知回复单-空白模板.docx` |
| 附页（两省共用同一份） | `assets/hunan/整改照片对照表-附页模板.docx` |

全部无水印、无页码。湖南内置样表不分安全/质量。施2020-10/11/12/13 只对应竣工预验收/竣工验收质量问题，本技能不内置、不输出。

## 3. 分支 → 函数对照

回复单（`output` 缺省）：`guangdong-safety` → `build_reply_gd_safety`；`guangdong-quality` → `build_reply_gd_quality`；`hunan-2015-4` → `build_reply_hunan`；`hunan-2015-4-adapted` → `build_reply_hunan_adapted`；`inline-original` → 原单回填（需 `notice.source`）。

通知单（`output: notice`）：`guangdong-safety-notice` → `build_notice_gd_safety`；`guangdong-quality-notice` → 走官方样式；`hunan-notice` → `build_notice_hunan`；`notice-adapted` → 借版式改；`inline-notice` → 原单回填（需 `notice.source`）。

附页：`build_annex_hunan`（回复单三行双栏）、`build_annex_notice`（通知单三行单栏）。编号前缀去重统一走 `_no_with_prefix(prefix, no)`——编号已含表号则不重复前缀（三处调用：`_fill_notice_head`、`build_reply_gd_safety`、`_build_reply_official_style`）；新增填表处必须复用，别再硬拼表号（踩坑 #47）。

## 4. 照片与附页的行高算法（最容易改坏）

- **预处理**：EXIF 转正 → 裁整行纯白边 → 长边 1800px / JPEG q88。绕开会出竖拍躺倒、超格推页（#38）。Pillow 缺失时降级原图并 WARN。
- **宽度**：双栏格 8.2cm（8cm 会贴到 8.3cm 列宽边线），单栏 16.2cm。同页同类等高，一格两张并排等高，单元格垂直居中。
- **两套页高预算，不能合并**（#40、#46）：`_annex_budget`（2.6cm 安全池）只管**分组**——单组最小占地＝表头 1.0＋描述估行＋照片下限 5＋余量 0.2，累加不超可用高；`_annex_fill_budget`（1.5cm）才管**照片最终高度**。用 2.6 定高 → 页底空 4cm、用户说"没占满"；用 1.5 分组 → 整组翻页成空白页。`_PAGE_SAFE_FILL=1.5`、`_PHOTO_DPI_FLOOR=120` 与 `verify_output.py` 的上限同口径，改一处必须同步另一处。
- **单组页放宽**：该页只剩 1 组时照片可放到 20cm；末页只剩 1 组的下半页留白属正常，不裁图、不改跨栏（#44）。
- **描述行**：`atLeast 1.1cm`（模板预设 2.3cm 会贴顶留白，必须压小由内容撑开）；通知单描述行 1.3cm。
- **插入锚点**：body 末尾 `w:sectPr`，不能用"注："段落定位（#39）。换页用 `pageBreakBefore` 空段落，不要 `w:br type="page"`（#41）。标题与信息行 `keep_with_next`（#42）。行设 `cantSplit`，一组不拆两页。
- **页数按实际分组数核对**，⌈组数/2⌉ 只是下限；描述写长时自动 1 组/页（#43）。

## 5. 正文排版实现

- `_fill_cell_lines(cell, lines, ...)`：逐段写单元格，`indent_chars` 首行缩进、`hanging` 悬挂、`line_pt` 固定行距、`justify` 两端对齐、`base_left` 基准缩进。
- **悬挂缩进按编号实际字宽算**（2026-12-01 修）：数字半角 0.5 字、顿号全角 1 字——`1、`=1.5 字、`10、`=2 字。固定 2 字会让 `1、` 回行偏右、`10、` 回行偏左。
- 字号字体：正文五号（10.5pt）宋体，数字/西文 Times New Roman（`rFonts ascii/hAnsi + eastAsia`）；固定行距 `Pt(22)` + `WD_LINE_SPACING.EXACTLY`；条目分号收尾由 `_notice_items_text` 规整。
- 广东 GDAQ30308 明细区没有"内容："标签、期限句已印在表内 → 条目用**首行缩进两字**（不是悬挂），只填日期，不追加"现要求贵司…"（否则与官方期限句重复）。
- 版式依据：广东安全 GDAQ30308/30309 = 2021 版统一用表书页 388/389（网传 GDAQ4309/4310 为新表系误判，官方目录无此表号）；广东质量 GD-B-215/216 = 2024 版第 61/62 页；湖南 2015-3/4 = 湘质监统编往来文函用表（2020 版全册无监理表，无替代表）。考证与渠道见 `references/provincial-forms.md`。

## 6. 校验器落地项（`verify_output.py`）

两种模式规则不同：加 `--notice` 查条目缩进、段前距、表号行编号、附页三行单栏与组序；回复单模式查逐条缩进一致且 ≤两字。两者都查：编号逐字一致、照片插入尺寸（高 ≤20.2 / 宽 ≤16.2cm，防越格）、照片行高 ≥5cm、EXIF 已转正、附页单页高度 ≤ 版心−信息行−1.5cm、致送对象、签章栏留空。没传编号打 WARN（编号核对会被静默跳过）。

回复单语义弱校验：附页左"隐患问题描述"与右"整改情况描述"至少有共同中文片段（2~4 字，剔除通用词），命中不到只 WARN——结构校验查不出"第 3 条描述答的是第 5 条"，硬判会误杀同义改写。

输出 `[PASS]/[FAIL]` 逐条列、`[WARN]` 统一带前缀。退出码 0 通过 / 1 有 FAIL（不交付）。

## 7. 改代码的安全流程

1. 改前 `python scripts/regress.py` 留基线；
2. 改 `build_case.py` / `verify_output.py` / 模板；
3. 改后**必跑**十分支回归（照片用 Pillow 现生成，不依赖外部素材）；`--src 底稿.docx` 才跑两条原单回填分支，`--keep 目录` 保留产物供目检；
4. 跑 `python scripts/doctor.py`（环境、模板、路径死链、SKILL.md 体积闸）；
5. 打包 `python scripts/pack.py`：自动跑回归，不过就拒绝出包；排除 `projects/*.json` 与缓存。

历史回归抓到过四类真缺陷：横图内边距漏进预算（#45）、两套预算混用（#46）、表号重复（#47）、回归从不传编号导致"编号核对"从未执行（#48）。教训：绿色回归要问"每条检查真的跑到了吗"。踩坑全文见 `references/pitfalls.md`，按编号查。
