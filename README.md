# 整改单及其回复 V1.2

基于 `python-docx` 的监理整改通知单 / 回复单生成技能。把项目所在地现行统表的空白 DOCX 模板锁在 `assets/`，数据放 `case.json`，脚本填充并校验，输出单一 DOCX。

## 能做什么

- **整改回复单**：依据下发的整改通知单 + 现场整改照片，生成对应统表回复单。广东安全 `GDAQ30309`、广东质量 `GD-B-216`、湖南 `监理2015-4`。
- **整改通知单**：依据问题描述 + 现场照片，从零写一份下发通知单。广东安全 `GDAQ30308`、广东质量 `GD-B-215`、湖南 `监理2015-3`。
- 其他省份需要用户提供本省在用样表；提供前不会自编兜底表式。

## 目录结构

```
SKILL.md                     模型操作规则（选表总表 + 两套完整流程）
references/                  数据模型、措辞库、踩坑全集、开发笔记、决定记录、环境部署
scripts/
  build_case.py              主程序：读 case.json → 填表 → 输出 DOCX
  verify_output.py           出稿结构校验
  doctor.py                  环境自检
  regress.py                 十分支回归
  preview_check.py           一条命令目检（需 Word + pywin32）
  pack.py                    打包（含回归闸，排除项目档案）
assets/                      广东/湖南空白统表模板 + 附页模板 + JSON 骨架
projects/                    本机项目档案（仅 README，实际档案不随包分发）
```

## 快速开始

```bash
python -m pip install -r requirements.txt
python scripts/doctor.py                      # 环境自检
python scripts/build_case.py case.json out/   # 出稿
python scripts/verify_output.py out/xxx.docx <编号> [--notice]
```

`case.json` 的结构见 `references/data-model.md`，示例在 `assets/common/`。

## 使用约定

- **一次只交付一份 DOCX**；PDF / PNG 只是目检中间产物，核完即删。
- **表式红线**：只用 `assets/` 中锁定的统表，表式不确定就报错，不自编。
- **签名盖章栏一律留空**，不代签不代盖。
- 方案、参数、期限没有依据就写“按设计图纸 / 方案要求”，不编数字。

## 隐私

本项目档案（工程名称、监理/施工单位）只存本机 `projects/*.json`，打包时自动排除；编号、日期、期限、内容、照片、签署人、分包单位一律不入库。

## 许可与模板来源

代码可自由使用与修改。内置 DOCX 模板按各省官方统表栏目复刻，仅供工程资料编制参考；实际报审请以项目所在地主管部门发布的最新版用表为准。参考样表 PDF 只作对照，不用于输出。
