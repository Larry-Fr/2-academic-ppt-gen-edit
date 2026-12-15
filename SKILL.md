---
name: academic-ppt-gen-edit
description: 从论文、研究材料和 PowerPoint 模板生成学术汇报，或定向编辑起始稿。保留母版、可编辑表格、讲者备注和逐页证据，验证真实 PDF 与 PNG 导出。适用于组会、答辩、评审与汇报改版。
---

# 学术 PPT 生成与编辑

## 先确定听众要做的判断
阅读 /input/case.json、task.md 和实际材料，逐项确认听众、语言、时长、页数、必答问题、保留页及输出契约。题面指定文件名和字段优先。中间文件放 /app/work，交付放 /app/output。
运行 `python3 /skills/weekly-skill/scripts/ppt_tool.py inspect --input /input --work /app/work`。按需读 inspect_report.json 的 sources、template_info.layout_index、starting_deck_baseline。索引只用于定位，务必回读原文和图表。
用 pdftotext -layout 按页提取，双栏或表格用 pdfplumber 核对坐标。扫描件尝试可用 OCR，并核对关键符号。未能辨认与原文未报告须分开记录。

## 用证据组织页面
- 先回答听众最关心的问题。按研究缺口、方法为何有效、关键实验、适用边界组织主线。页数紧时合并重复结果，保留能改变结论的机制、最强可比基线、消融或反例。
- 标题表达可核验的主张。每个关键结论就近标明论文页码和图表号，备注解释读图顺序、比较条件、局限及下一页的联系。按时长分配讲解，避免照读正文。
- 先核对行列归属、数据集、样本量、指标方向、单位、误差和精度。不同设置不直接排名，推导值列出公式和操作数。相关性不写成因果。
- 数表用原生 add_table，保留表头与单位，突出最有解释力的行列。仅凭原始数据重绘图表。机制图或曲线用 PDF 页坐标裁出原图，等比缩放并保留坐标轴、图例、子图标号与必要图注。缺图不画占位图，不从像素猜数。

## 在真实模板或起始稿上工作
用 python-pptx 直接打开输入副本。按 slide_masters[m].slide_layouts[l] 与占位符 idx 选版式，沿用主题、页脚、字号层级。用可编辑文本、表格与形状，避免整页截图。按内容区测边界，空间不足先删重复信息，避免压小字号。
生成时清理示范内容，保留母版。编辑时只动指定页和对象，保留其他页顺序、隐藏状态、备注、图像和动画关系。逐页记录改前、改后、理由和来源。另存新稿，尽早保存可恢复版本。

## 交付与复核
1. 写入可编辑 PPTX 和 result.json。无指定契约时按 FORMAT.md，初稿先写 status 为 partial、rendering 为 {}，记录待校验项。自定义契约按原字段、类型和分支填写，保留 case_id。
2. 运行 `python3 /skills/weekly-skill/scripts/ppt_tool.py audit --input /input --output /app/output --work /app/work --sync-rendering`。默认格式自动同步本次实测预览。自定义契约只读，按 audit_report.json 的 render 填入允许的字段，核对实际路径。
3. 处理错误，按需核查警告。核对 PDF 文本、可见页数、图文边界、备注与证据。仅修改稿件后重新导出，最多修复两轮。工具不替你判科学结论或宣称目视检查。
4. 对照原任务逐项检查成品和 JSON，移除已解决的限制，再写最终状态。要求全部满足才可 success。必需项缺失或未验证则 partial 并写明影响范围。无可用交付才 failed。单案目标 45 次请求、600 秒以内。
