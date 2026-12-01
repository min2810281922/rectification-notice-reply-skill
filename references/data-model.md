# case.json 数据模型

`scripts/build_case.py` 只认这一份数据，版式全部来自模板。改内容只改 JSON，不动代码。

## 骨架

```json
{
  "form": "hunan-2015-4",
  "project": "××项目（××标段）",
  "out_name": "58-监理通知回复单（××）",
  "out_dir": "",
  "notice": {
    "no": "SCHY2026 0058",
    "date": "2026年6月21日",
    "title": "监理工程师通知单",
    "issuer": "××工程监理咨询有限公司",
    "to": "悟空消防工程有限公司",
    "items": ["通知单第1条原文", "第2条原文"]
  },
  "reply": {
    "no": "SCHY2026 0058",  // 默认取 notice.no，不要另编 001
    "to": "××工程监理咨询有限公司",
    "contractor": "悟空消防工程有限公司",
    "subcontractor": "悟空消防工程有限公司（消防分包）",
    "date": "",
    "items_font": 10,
    "items_spacing": 1.12,
    "body": "可省略；省略时按通知编号自动生成标准正文句",
    "items": [
      {
        "no": 1,
        "from": 1,
        "text": "通道内堆料及临时设施已清除，路面找平后浇筑混凝土硬化，转弯半径复核，消防车通道全线贯通。"
      }
    ],
    "annex": [
      {
        "no": "1",
        "from": 1,
        "issue": "1-1 通道内堆料、临时设施占用消防车通道（通知单第1条）",
        "text": "通道清障后浇筑混凝土硬化，全线贯通，转弯半径复核合格",
        "photos": {"before": ["crops/01b.jpg"], "after": ["crops/01a.jpg"]}
      },
      {
        "no": "2-1",
        "from": 2,
        "issue": "2-1 消防水池进水管接口渗漏（通知单第2条）",
        "text": "进水管接口渗漏处理完毕，注水检查无渗水",
        "photos": {"before": [], "after": ["crops/02a.jpg"]}
      }
    ]
  }
}
```

## 通知单模式（output: notice）

写"下发的通知单"时用这套，`reply` 整个对象不需要。`output` 缺省为 `reply`（出回复单），写通知单必须显式 `"output": "notice"`。

```json
{
  "output": "notice",
  "form": "guangdong-safety-notice",
  "category": "safety",
  "project": "××市××区××二期建设工程",
  "notice": {
    "no": "GDAQ30308 2026 007",
    "date": "2026年11月28日",
    "deadline_days": 3,
    "to": "××建筑工程有限公司××二期项目部",
    "reason": "检查事由（GD-B-215/监理2015-3 用）",
    "items": [
      {"no":"1", "text":"三层东侧临边未设防护栏杆", "photos":{"before":["p1.png"]}},
      {"no":"2", "text":"临时电缆拖地未架空", "photos":{"before":["p2.png"]}}
    ]
  },
  "out_name": "安全隐患整改通知（GDAQ30308 2026 007）"
}
```

> **`out_name` 原样使用，不自动替换编号**：写 `"监理通知单（编号）"` 就真的生成名为"监理通知单（编号）.docx"的文件，脚本不会把"（编号）"换成实际编号。要么把编号手写进 `out_name`（如上例），要么省略让脚本用默认名。**文件名须与表式匹配**：广东安全表是《安全隐患整改通知》，不要叫"监理通知单"。

| 字段 | 必填 | 说明 |
|---|---|---|
| `output` | 通知单必填 | 写 `"notice"` 出通知单；缺省/其它值出回复单 |
| `form`（通知单） | 是 | `guangdong-safety-notice`（GDAQ30308）/ `guangdong-quality-notice`（GD-B-215）/ `hunan-notice`（监理2015-3）/ `notice-adapted`（借官方版式改，删表号、改标题；建设单位/政府下发走这条）/ `inline-notice`（内部单回填，以 `notice.source` 为底稿，**仅限项目部/技术部下发**） |
| `notice.issuer` | 建议 | 签发单位全称。决定表式与用语：含"监理"→只能出省统表，用 `inline-notice` 直接报错；建设单位/政府→`notice-adapted` 并改签署栏、注文、复查去向 |
| `notice.issuer_type` | 否 | 显式指定签发方类型：`supervisor` / `owner` / `gov` / `internal`。单位名称里看不出身份时（如"××投资有限公司"）用它兜底 |
| `notice.no` | 否 | 通知单编号，写表头右上角；没给留手填横线并 WARN |
| `notice.date` | 否 | 发文日期 `2026年11月28日` |
| `notice.deadline` | 否 | 整改期限精确日期；不给则按 `date + deadline_days`（默认 3 天）算，写成"截止××日前"；都没给表内留横线 |
| `notice.deadline_days` | 否 | 缺省期限天数，默认 3 |
| `notice.to` | 否 | 致：**施工单位/施工项目经理部**（不是监理！），缺省用模板默认对象 |
| `notice.reason` | 否 | 事由，GD-B-215/监理2015-3 填"事由："区；安全类 GDAQ30308 无此栏 |
| `notice.title` | 否 | `notice-adapted` / `inline-notice` 的标题；前者默认按 category 取"安全隐患整改通知单"/"整改通知单"，后者默认沿用原单标题 |
| `notice.source` | `inline-notice` 必填 | 作为底稿的内部整改单（.docx；.doc 需 LibreOffice 或 Word 转换）。相对路径按 case.json 所在目录解析 |
| `notice.note` | 否 | 覆盖底稿"备注"栏固定文字。`inline-notice` 只服务内部下发，"反馈项目部/项目部留底"本就正确，不再提示；要换口径就整段写这里 |
| `notice.intro` | 否 | `inline-notice` 的整改内容导语，默认"经检查发现存在如下质量问题／安全问题：" |
| `notice.inline_labels` | 否 | 底稿标签不同名时逐栏指定：`project` / `to` / `content` / `no`，如 `{"content": ["存在问题"]}`。找不到栏会 ERROR 并列出底稿现有标签 |
| `notice.items[].text` | 是 | 逐条问题描述，明细区/内容栏逐条写 |
| `notice.items[].photos.before` | 否 | 现场问题照片（通知单只有问题照片，无整改后照片）；附页三行单栏 |
| `notice.no_annex` | 否 | `true` = 不出问题照片附页 |

通知单校验：只需 `project` + `notice`；`notice.items` 非空且每条 `text` 非空；照片文件必须真实存在；编号/致/期限缺失只 WARN 不阻断；`inline-notice` 另需 `notice.source` 存在。通知单附页固定三行单栏（表头／问题照片／问题描述），底部无注文。

## 两层条目：items 管主表，annex 管附页（仅回复单模式）

- `items`：**严格按通知单逐条对应**，一条通知一条整改内容，写"做法 + 结果 + 自检结论"，不照抄原件里已有的回复。湖南 2015-4、广东 GDAQ30309 / GD-B-216 主表都没有逐条栏，`items` 可留空，逐条内容全部写在 `annex[].text`（主表"附："的条数按 `annex` 组数计）。
- `annex`：按照片实际分组，可把一条通知拆成多个子项（`no` 写 `"2-1"` 字符串），`issue` 标明对应通知单第几条及具体子问题。省略 `annex` 时附页沿用 `items`（主表条目自带 `photos` 的旧写法仍可用）。

## 字段

| 字段 | 必填 | 说明 |
|---|---|---|
| `form` | 是 | 输出表式，由 SKILL.md 第 1 节三级决策树（**地址 → 来源 → 类别**）决定，不由通知单表号决定：`guangdong-safety` = 广东 GDAQ30309《安全隐患整改通知回复》空表填充 + 三行制附页（广东 + 监理下发 + 安全）；`guangdong-quality` = 广东 GD-B-216《监理通知回复单》（2024 版）空表填充 + 三行制附页（广东 + 监理下发 + 质量；表号行填编号、附件行用官方"附："）；`hunan-2015-4` = 湖南《监理通知回复单》+ 湖南附页（湖南 + 监理下发，内置样表没分安全/质量，一律用这张、不问类别）；`inline-original` = 内部表原单回填（以 `notice.source` 为底稿，项目部/技术部下发的内部整改单用，与类别无关）；`hunan-2015-4-adapted` = 借 2015-4 版式但删表号、改标题、改致送与签收人（外省 + 监理下发 + 无样表、用户同意自制时用）；`form` 必填，缺省或未知表式脚本直接报错（已删除自编双签通用兜底模板）。**注意：内部表不再按"湖南质量"归类，一律看签发方走 `inline-original`** |
| `category` | 否 | `safety`（默认）/ `quality`。`quality` 时湖南附页标题自动改"质量问题整改情况对照表"、描述标签改"质量问题描述" |
| `notice.source` | `inline-original` 必填 | 原整改单文件路径（.doc / .docx 均可；.doc 会先借本机 Word 转 docx，不覆盖原件） |
| `notice.no_label` | 否 | 回复单附页信息行的标签，默认"通知编号"；`notice.no` 为空而 `notice.date` 有时，脚本自动写"通知日期：<日期>"。通知单（`--notice`）附页固定写"通知编号"，不读此字段 |
| `project` | 是 | 工程名称，主表与附页页眉、附页标题行都用它，逐字照通知单 |
| `out_name` | 否 | 输出文件名（不含扩展名）；默认"监理工程师通知回复单" |
| `out_dir` | 否 | 输出目录；命令行第二参数优先 |
| `notice.no` / `notice.date` | 是 | 通知编号、签发日期，正文引句要用 |
| `notice.issuer` | 是 | 项目监理机构全称（回复单"致"的对象） |
| `notice.items` | 否 | 通知单逐条问题原文，用于附页的"对应通知单问题"小字 |
| `reply.no` | 是 | 回复单编号，**默认取 `notice.no`（通知单原编号），保证通知单与回复单编号对应**，不要另编 001；只有内部无编号整改单（`hunan-2015-4-adapted`）可留空，编号栏画下划线由项目部手填 |
| （编号写法） | — | 两种写法都支持：`GDAQ30309 2026 014`（含表号）或 `014`（纯序号）；脚本按表号前缀自动去重，别手工在 JSON 里再拼一遍表号 |
| `reply.to` | 是 | 致送单位；`hunan-2015-4-adapted` 下必须是**原整改单的发文单位**（要求整改、负责复查的一方），写成**工程名称全称＋“部”**（工程名称已含“项目”二字，如“隆回辰北世家工程项目部”，不得重复成“项目项目部”），缺省取 `notice.issuer`，绝不能填被整改的劳务单位 |
| `reply.title` | 否 | `hunan-2015-4-adapted` 标题，默认按 `category` 取"质量问题整改回复单"或"安全隐患整改回复单" |
| `reply.labels` | 否 | `hunan-2015-4-adapted` 措辞覆盖：`to_suffix`（默认空，不再挂"（发文单位）"） / `body_no_lead`（**默认不替换**，有编号时保留"编号为"；无编号只有日期由脚本自动处理，只有要换成别的说法时才显式写） / `body_word / sign_left / sign_left_person / sign_right / sign_right_person / note_label / footnote` |
| `reply.contractor` | 是 | 施工单位（盖章栏） |
| `reply.date` | 否 | 回复日期；**留空即待签**，脚本不会替你填 |
| `reply.items_font` / `items_spacing` | 否 | 主表整改内容字号（默认 10.5pt）与行距倍数（默认 1.35）。条目多、要挤进一页时降到 10pt / 1.12 |
| `reply.body` | 否 | 正文句；省略时自动套"我方接到编号为 X 的监理工程师通知单后……请予以复查" |
| `reply.no_annex` | 否 | `true` = 完全不出附页（仅用于连整改后照片都没有的情况）。**只有整改后照片、没有整改前问题时不要设 true**：附页照出，逐条按有无 `photos.before` 决定是左右对照还是合并为单栏（只放整改后照片＋描述），脚本已逐条处理，不会再留"整改前未留存"空栏 |
| `reply.note` | 湖南必填 | 湖南 2015-4 主表正文（逐条整改情况直接写，正文在附件行之前；模板提示"需要说明的情况："不写进成品，`hunan-2015-4-adapted` 例外——它按 `labels.note_label` 加自己的"整改情况说明："前缀）。≤12 行、9.5pt，超长会压到签字行。`hunan-2015-4-adapted` 下省略时用 `reply.result` 各段拼接 |
| `reply.note_font` / `note_spacing` | 否 | 主表正文的字号（默认 9.5pt）与行距（默认 1.15）；正文区行高按 `字号/28.35×行距×行数` 自动估算，不要再套模板预设的大空白行 |
| `reply.title` | 否 | 仅 `hunan-2015-4-adapted` 用：自定义标题，缺省按 `category` 取"质量问题整改回复单"/"安全隐患整改回复单" |
| `reply.result` | `inline-original` 必填 | 原单"整改结果"栏的逐条文字（数组，每项一段）。签名行由脚本保留、留空待签 |
| `reply.result_font` / `result_spacing` | 否 | 整改结果字号（默认 10.5）与行距（默认 1.35） |
| `reply.trim_blank` | 否 | 原单"整改内容"栏尾部要收掉的空段数（默认 4）。不收会把"备注"栏顶到第二页，一般 9 左右才贴回一页 |
| `items[].no` | 是 | 整改内容序号，按顺序排 |
| `items[].from` | 否 | 对应 `notice.items` 的第几条（1 起） |
| `items[].text` | 是 | 整改内容正文，写在主表"整改内容"区；不照抄原件已有回复 |
| `annex[].no` | 是 | 附页子项编号，可写 `1`、`2-1`、`8-2` |
| `annex[].issue` | 建议填 | "隐患问题描述／问题描述"左格：通知单原话（可加子编号，如"2-2 未装止水挡板（通知单第2条）"）。不填时按 `from` 取 `notice.items` 第 N 条原文；连 `from` 都没有才退到 `text`（会写成整改内容，尽量别走到这一步） |
| `annex[].text` | 是 | "整改情况描述"右格（合并单栏时写在"整改情况描述："后）：做法＋结果＋验收结论。三行制不再把它当标题用 |
| `annex[].src_note` | 否 | **已废弃**：两段式附页"标题下小字"的遗留字段，脚本不读取；对应通知单第几条请写进 `issue` |
| `annex[].photos.before` | 否 | 整改前照片；**缺失时该条附页自动合并为单栏，只放整改后照片＋描述，不再留空照片格、不写"未留存"** |
| `annex[].photos.after` | 是 | 整改后照片 |
| `photos.*` | — | 相对路径按 JSON 所在目录解析，也可写绝对路径 |

**上表是本脚本读取的全部键，未列出的键一律不读、不会出现在成品里**（2026-11-30 清理：原表里的 `reply.subcontractor` 就是这种死字段——三张回复单模板都没有"分包"栏位，用户填了也白填，已删）。写 `case.json` 前对照本表，别凭直觉加字段；确需新栏位，先确认模板里有那一格，再改脚本 + 补本表。

> **项目档案（`projects/<项目简称>.json`）不是 case.json**：字段同名是为了一眼映射（`project`/`supervisor`/`contractor`/`province` 等），但它只存跨单不变的工程信息——**不含编号、日期、整改内容、照片**。规则见 `SKILL.md` 的「项目记忆」。

## 校验规则（不过则拒绝出表）

1. 顶层字段：**回复单**要 `project` + `notice` + `reply` 三个齐全；**通知单**（`output: notice`）只要 `project` + `notice`，`reply` 不参与校验（写了也忽略）。
2. `form` 必填，且必须属于该模式的分支集合：回复单 `guangdong-safety` / `guangdong-quality` / `hunan-2015-4` / `hunan-2015-4-adapted` / `inline-original`；通知单 `guangdong-safety-notice` / `guangdong-quality-notice` / `hunan-notice` / `notice-adapted` / `inline-notice`。缺失或跨模式混用一律 ERROR。
3. 回复单：`notice.no/issuer/to`、`reply.no/to/contractor` 非空。`inline-original` 例外：允许无编号、无监理机构，但 `notice.source` 必须存在、`reply.result` 非空。
4. 回复单：`reply.date` 若填写，必须是 `2026年7月7日` 这种格式。
5. 回复单：`reply.items` 非空（**例外**：`hunan-2015-4` / `hunan-2015-4-adapted` / `inline-original` / `guangdong-safety` / `guangdong-quality` 主表没有逐条栏，`items` 可为空，逐条内容写 `annex[].text`）；每条 `text` 非空；`no` 不得重复；`annex`（有则）同样校验编号是否重复。
6. 回复单：`annex`（无则 `items`）每条至少 1 张整改后照片，且文件必须真实存在。
7. 回复单：每条通知单问题都应被某个 `from` 引用到，否则给出"第 N 条未被引用"的提醒（不阻断，因为可能是有意合并）。
8. 通知单：`notice.items` 至少 1 条、每条 `text` 非空；`photos.before` 可为空（照片格留空、不写占位文字；缺照片须在开工前问用户是否继续出稿）；`photos.before` 给了就必须真实存在。
9. 通知单：`form` 与 `category` 必须一致——广东安全表 `guangdong-safety-notice` 配 `category: safety`，广东质量表 `guangdong-quality-notice` 配 `category: quality`。`form` 决定表式、`category` 决定措辞与附页标题，填反直接 ERROR（湖南 `hunan-notice`、借版式改、内部单不分安全质量，不受此限）。

输出分两种：`ERROR` 阻断出表，`WARN` 只提示。任何一条 ERROR 都不要"先出一版看看"，改正数据再跑。

## 照片规则

- 每格最多并排 2 张；超过 2 张只取前 2 张，多图请先拼图。
- 并排两张按**等高**缩放，总宽超限再等比缩小，避免一高一矮。
- 照片按原图比例缩放，不拉伸、不裁画面内容；插入前脚本自动做三件事（踩坑 38）：按 EXIF 转正（解决手机竖拍躺倒）、裁掉整行/整列纯白边（单边最多 30%，画面内的过曝天空不会误裁）、长边压到 1800px 重存 JPEG（手机原图 3~5MB → 约 240KB）。三行制附页左右两栏成品**宽 8.2cm**（再大就压到 8.3cm 列宽的边线），**高度按页均分动态算**：竖图约 9~11cm、横图约 5~6cm（受栏宽限制）；合并成一栏时（该条无整改前照片、通知单问题附页）宽 16.2cm、高约 9~10cm；**该页只剩 1 组时上限放宽到 20cm**（页底只留约 4cm，避免半页空白）。注意这只在单栏（通知单附页、无整改前照片的组）有效；**双栏模式下竖图最高约 11cm**（8.2cm 栏宽锁死），总组数为奇数时末页只剩 1 组会空出半页，属物理限制，不要靠裁切画面去凑。**同一页同类照片等高**，一横一竖各自撑满一个方向。广东与湖南同一尺寸——广东自 2026-11 起也走三行制，旧稿"广东版 7.6 × 7.9cm"已作废。
- 附页每页最多 2 组，按页高动态分组（描述长时自动只放 1 组，见 SKILL 踩坑 43），组内不跨页；第 2 页起页眉带工程名称与通知编号（续）。
- 照片建议按 `通知编号-条目号-前/后.jpg` 命名（如 `0058-03-前.jpg`），便于追溯与替换。

## 常见报错

| 提示 | 原因 | 处理 |
|---|---|---|
| `照片不存在：…` | 相对路径没按 JSON 目录算，或文件名带空格/中文括号 | 改成绝对路径或核对文件名 |
| `第 N 条没有整改后照片` | `after` 为空 | 补照片；确实没有就先用"整改中"照片并说明 |
| `整改内容编号重复` | 手改 JSON 时复制粘贴没改 `no` | 顺序重编 |
| `通知单 case.json 缺少/未知 form` | 通知单模式用了回复单的 form（如 `hunan-2015-4`） | 换成 `*-notice` 系列：`guangdong-safety-notice` / `guangdong-quality-notice` / `hunan-notice` / `notice-adapted` / `inline-notice` |
| 附页照片一半是白块 | 图片本身是空白占位图 | 换成真实照片 |
| `底稿里找不到这些栏：项目名称、整改内容…` | `inline-notice` 底稿的栏目名与默认标签不同 | 按报错里"底稿现有标签"用 `notice.inline_labels` 指定，或改底稿标签 |
| `底稿"备注"沿用原单口径（提到项目部）` | 原单是项目部口径，监理下发不合适 | 写 `notice.note` 覆盖备注文字 |
