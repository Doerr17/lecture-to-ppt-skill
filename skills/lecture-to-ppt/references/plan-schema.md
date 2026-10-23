# 计划文件与脚本接口

读取 [assets/example/deck_plan.json](../assets/example/deck_plan.json) 可看到完整可运行例子，连同讲稿及配图随 skill 一起安装。路径相对于计划 JSON 所在目录；不需要固定 Windows 路径。生成器只承担排版，agent 负责内容规划和查证。

## 顶层字段（schema_version = 1）

- `source_units`：`intake.py` 生成的来源 JSON 路径。
- `slide_language`：`en`（英文）或 `zh`（中文），省略时默认英文。agent 按此字段撰写并检查所有可见内容；生成器不自动翻译。备注仍保留原文，另需译稿时使用 `notes_extra`。
- `author`、`date`：用户信息，可省略；日期用实际报告日期。`logo` 可选，只有用户授权的机构图路径。
- `sections`：顺序数组，元素 `id,title,description`；每章在正文中连续出现。
- `slides`：最终物理页序。元素的通用字段为 `id,kind,title,section,source_ids,refs`；封面/目录不需要 section；自动生成的目录/文献页可无 source_ids。
- `omitted`：`[{source_id,reason}]`，逐项说明原文省略理由，默认空。
- `shared_source_reasons`：确需在两页备注引用同一段原文时，`{"P0001":"具体复用原因"}`；默认不重复分配。
- `references`：每条 `id,number,short,full,locator,status`。number 全局唯一，short 为页脚，full 为末页，locator 为 DOI/URL/明确本地文档定位。verified 状态还需 `checked_on,verification_note`。
- `assets`：每条 `id,file,sha256,ref_id,panel,caption,origin,usage_basis,retrieved_on`；远程素材还要保存 `source_url`。图修改记录放 `modifications`，实际图片已裁剪则在该字段说明。
- `claims`：关键外部事实，元素 `id,slide_id,claim,ref_id,locator,support,status`。不用为常识性转场制造文献；所有重要研究数值和效果主张应列入。该表用于语义核查，不是自动事实验证。

`notes_extra` 可添加转场和编辑说明，自动在备注原文后以 `[Editorial notes]` 分隔。不能用它取代原文单元。`supplement_reason` 允许有来源依据的补充内容页不绑定原讲稿，并说明新增理由。`repeat_reason` 记录有意的跨页总结复用，供语义审查读取。

## kind 专用字段

| kind | 专用字段 |
|---|---|
| cover | subtitle；姓名/日期取顶层 |
| outline | outline_sections 可选，列本目录页承载的章节 ID；不写则全选，最多 5 个 |
| bullets | bullets 字符串数组；subtitle 可选 |
| figure | bullets、asset_id、caption 可选；图片 ref_id 必须在该页 refs 中 |
| flow | nodes 与 edges，见下 |
| table | columns 标题数组、rows 二维数组；column_widths 总和 11.5 英寸；font_size 默认 14，最小 12 |
| cards | cards=[{title,body}]，1–4 张原稿 card-light 色卡；takeaway 沿用 discussion 横框，不与 4 张卡片同页 |
| references | groups=[{title,ref_ids}]，最多两组；font_size 默认 12，最小 10；内容多时显式拆多页 |

## 原生流程图

```json
{
  "nodes": [
    {"id":"a", "label":"Input", "detail":"Preserve the source", "box":[0.9,2.3,3.2,1.8]},
    {"id":"b", "label":"Review", "detail":"Check meaning", "box":[5.0,2.3,3.2,1.8]}
  ],
  "edges": [
    {"id":"a-b", "from":"a", "to":"b", "points":[[4.1,3.2],[5.0,3.2]]}
  ]
}
```

box 是 x,y,w,h，points 是折线路径；只有最后一段有箭头。节点可指定 `style`：`flow-light`、`flow-dark`、`card-light`、`card-dark`、`card-neutral`；这些预设直接来自参考 PPT。默认 card-light，兼容旧计划中的 emphasis=true 映射为 card-dark，不生成新样式。起终点落在对应节点边界，路径避开文字和其他节点；label 需要 label_box。自动检查节点 ID、端点、箭头、实际连接线方向及形状属性，但避障和语义仍须逐页视觉核查。

## 计划和绘图边界

数据不满足密度/结构规则时脚本报错，不自动删除正文或缩小字体。必要时修改计划拆页，目录和页码会随最终页序更新。脚本不支持的特殊布局可以用本地扩展生成，保留上述来源、命名和检查契约；不能把整页转成一张图片绕过可编辑性。

校验脚本输出 `structure, render, semantic_review, evidence_review, visual_review`，后 3 项保持 `requires_agent_review`，直到 agent 在交付审查报告中提供实际核查记录。未核实文献显示 warning，不能因为程序退出码为 0 就报告科研内容全部核实。
