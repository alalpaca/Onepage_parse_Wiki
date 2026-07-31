# One Page_WH202_ CG HMI报警“STA#1 OUTSIDE  TABLE VACUUM  ALARM” lssue report

- **Author**: N
- **Date**: 2023/05/18
- **Source**: One Page L202STA1 OUTSIDETABLEVACUUMALARM.pptx

## Summary

| Field | Value |
|-------|-------|
| line | WH202 |
| area | CUT |
| problem_summary | CG HMI报警“STA#1 OUTSIDE  TABLE VACUUM  ALARM” lssue report |
| status | Close |
| category | DT / Loss |
| direction | null |

## Situation Description

2023/05/19               2:30-2:52   DT:22min
2:41 L202 CG 正常生产时HMI报警“STA#1 OUTSIDE  TABLE VACUUM  ALARM”, 查看发现OUT Table真空主气管弯头脱落漏气
改善前，塑料弯头，易老化
改善后，为铝制金属弯头

## Actions

刘涛    叶改   宋文斌
1. 手动将机台上的玻璃传走，LTT后进入设备； 
2. 检查OUT Table真空主气管无异常；——NG 刘涛  叶改  宋文斌
3. 手动测试OUT Table 吸真空，发现弯头从中间断开漏气； ——NG 刘涛  叶改  宋文斌
4. 重新更换新的金属气管弯头后； 手动测试OUT Table 吸真空正常； ——OK刘涛  叶改  宋文斌
5. 解除LTT，将机台ready，正常跑线——OK刘涛  叶改  宋文斌
6. 设备正常运行无报警

## Hypothesis / Root Cause

1. 怀疑OUT Table真空主气管随着机构的UP/DOWN，导致弯头受力疲劳从中间断开漏气

## Follow Up

1. 利用OPM时间检查其它的Table真空主气管接头——蔡之化2023/5/30
2. 改善真空主气管的固定方式，避免弯头长期随着机构的UP/DOWN产生疲劳断裂——蔡之化2023/6/30

## Images

![situation_images](<images/One Page L202STA1 OUTSIDETABLEVACUUMALARM_situation_images.png>)

**图片内容描述 (VLM):**

1. 图片1（左上小图）：HMI/报警记录界面截图，可见多条报警记录，其中包含“STA#1 OUTSIDE TABLE VACUUM ALARM”。
2. 图片2（左下大图）：设备内部/OUT Table附近区域照片，红色圆圈标出真空主气管弯头/接头位置，表现为接头处异常（疑似脱落/漏气点）。
3. 图片3（右侧上方小图）：手持白色塑料弯头特写，红色箭头指向弯头部位，旁边标注“改善前，塑料弯头，易老化”。
4. 图片4（右侧下方小图）：更换后的弯头/接头在设备上安装状态特写，绿色箭头指向金属弯头，旁边标注“改善后，为铝制金属弯头”。

---
*VLM Verification: has_issues (confidence: 72%)*

**Issues found:**
- metadata.problem_summary 中 “lssue report” 首字母应为大写 I：图片为 “Issue report”。
- situation_description 存在内容不准确/缺失：提取为“查看发现OUT Table真空主气管弯头脱落漏气”，但页面原文为“查看发现OUT Table真空主气管弯头脱落漏气”（一致）且该句应完整保留（你当前提取的 situation_description 已包含，但末尾又追加了“改善前/改善后...”说明，来源于图片标注，属于补充信息；建议在 situation_description 中分段明确标注文字来源）。
- title 中同样出现 “lssue report” 拼写错误：图片页眉为 “Issue report”。
- author 与 date 在图片页面中未见对应字段（页面仅含页脚与版式信息），当前提取的 author="N"、date="2023/05/18" 缺乏图片依据，疑似误提取/字段来源不明。