# Lecture to PPT — QMH 紫金学术风格

将一份完整讲稿或逐页备注制作成可编辑 PowerPoint。样式来自用户提供的 `20261022_sequence_function_pre_QMH.pptx`，并修正模板中不适合继承的页码、密度和重复内容问题。面向任意报告主题，不固定为蛋白质工程。

- 白底 16:9、微软雅黑、紫色标题、金色强调；直接复用原稿的色块、色卡和流程框属性，保留原填充与圆角，不增加阴影或立体突出效果。
- 普通页标题文字与左侧紫色竖条中线对齐，并检查实际渲染后的中线误差。
- 固定封面、目录、文字页、图文页、流程图、表格、卡片与文献页的规则。
- 完整讲稿按语义拆页；保留原文位置，页面提炼要点，对应完整原文进入备注。
- 文献与图片保留 DOI/URL、Figure/Panel、具体证据位置、核实状态及改动记录。
- 自动生成目录页码，检查讲稿覆盖、引用、原生对象及实际 PowerPoint 渲染。

入口：[SKILL.md](skills/lecture-to-ppt/SKILL.md) · [完整样式规范](skills/lecture-to-ppt/references/style-guide.md) · [9 页预览](examples/style-preview.pptx) · [验证记录](examples/validation.md)

![样式预览](examples/contact-sheet.png)

## 使用

将仓库中的 `skills/lecture-to-ppt` 文件夹安装到本机 Codex 的 skills 目录，随后在新的会话中调用：

```text
使用 $lecture-to-ppt，根据这份完整讲稿生成 PPT。
沿用 QMH 紫金风格，英文页面、中文备注，报告约 20 分钟。
请自行拆页、提炼要点、检索所需文献配图，最后完成内容和版式审查。
```

页面可选中文或英文，例如“用这个 skill 生成中文版 PPT”或“生成英文 PPT，保留中文原文备注”。标题、正文和图表标签统一使用选定语言；备注默认保留输入原文。语言、时长、页数和机构标识均可由用户覆盖。用户无需制作 JSON；JSON 是 agent 为保证溯源和可重复生成而维护的中间文件。

安装 Python 依赖：

```text
python -m pip install -r skills/lecture-to-ppt/requirements.txt
```

重新生成随包示例（在仓库根目录执行）：

```text
python skills/lecture-to-ppt/scripts/build_deck.py skills/lecture-to-ppt/assets/example/deck_plan.json work/preview.pptx
python skills/lecture-to-ppt/scripts/check_deck.py skills/lecture-to-ppt/assets/example/deck_plan.json work/preview.pptx --report work/check.json
powershell -NoProfile -ExecutionPolicy Bypass -File skills/lecture-to-ppt/scripts/render_powerpoint.ps1 -Pptx work/preview.pptx -OutputDir work/render
python skills/lecture-to-ppt/scripts/check_deck.py skills/lecture-to-ppt/assets/example/deck_plan.json work/preview.pptx --render-report work/render/render_report.json --report work/final-check.json
python -X utf8 -m unittest discover -s tests -v
```

Windows PowerPoint 用于真实渲染。没有此引擎时，可由 agent 使用已安装的其他引擎并记录限制；仅通过静态检查不能宣布无溢出。科学结论和文献内容必须由 agent 对照原文审查，脚本不自动证明正确性。

## 文件边界

skill 本身自包含，包含可运行样例和必要配图，不依赖本机其他自定义 skill。仓库没有打包原 PPT 的全部讲稿或实验配图，仅保留样式取样信息和一张目录页示例。示例用于展示样式与工作流程，不是文献综述成果。默认不继承清华标识、原作者姓名或日期；用户需要相应标识时提供并指定即可。

此仓库按用户要求保存为 **private**。未来生成演示文稿本身不包含上传或公开发布授权。
