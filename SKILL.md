---
name: academic-ppt-gen-edit
description: 从论文、研究材料和真实模板生成学术汇报，或局部编辑起始稿。交付可编辑 PPTX、讲者备注、逐页证据、修改记录及真实 PDF/PNG 预览。
---

# 学术 PPT 生成与编辑

读 /input/case.json、task.md 与实际材料，锁定听众要作的判断、语言、时长、页序、必答问题和输出契约。指定文件名、母版及保留范围优先。草稿放 /app/work，成品放 /app/output。
运行 `python3 /skills/weekly-skill/scripts/ppt_tool.py inspect --input /input --work /app/work`。按需查 inspect_report.json 的 sources、template_info.layout_index、starting_deck_baseline。可从 /app/work 下 text_cache 指向的 JSON 读取 [正文,页数]，用换页符定位，页码不清时回查 PDF。双栏或密表按坐标核对，扫描件尝试 OCR，区分未辨认、未报告和明确未测试。

## 按任务取舍
- 定向编辑沿用原叙事、术语与素材。只核对改动涉及的证据和跨页引用，只改授权对象与备注。保留其他页顺序、隐藏状态、图像、动画关系和页脚。逐页记录改前、改后、理由和来源。未授权页如有连带矛盾，在交付说明中指出。
- 新稿围绕听众要做的决定取舍内容。给出改变判断的对照、代价或反例，说明结论适用范围。
- 页数紧时先留会改变判断的证据，如消融、反例或性能代价。合并重复指标。标题用最有解释力的一组原值和适用条件直接回答问题，页内就近标页码和图表号。备注讲读图顺序、可比性、局限和下一页的联系，适配时长。

## 让关键证据可复核
每个比较绑定对象、对照、同一工况、指标方向和原值精度。核对行列、样本量、误差、单位及显著性对应的具体比较。不同设置不排名，相关不推因果，派生值附算式。
需要从论文抄表、纠正旧表或定位图注时，在成稿脚本中按需调用。简单文字任务跳过。
```python
import sys
sys.path.insert(0, "/skills/weekly-skill/scripts")
from evidence import lookup
hit = lookup("/input/paper.pdf", "Table 2", work="/app/work")  # 换成实际路径与图表号，可选 page=PDF页序
```
核对 candidates 的 page、caption、context。status 为 located 且有 header、rows 时，按表头和条件选行，用同一份数据填原生表、计算差值、写证据，避免重抄。空格依原样保留，核实跨行组名、勾选列与单位。review 仅给候选，unavailable 时回原文，图注不能证明原图存在。
数表用 add_table，保留行列名与单位。仅有原始数据才重绘。密集多联图选能支撑标题的子图，记录页码、图号和面板。等比裁图留边，保留轴、图例、色标、比例尺及必要对照。关键信息容不下就拆页或换证据。缺图引用文字证据并披露缺失，不猜数或补假图。
用 python-pptx 打开模板或起始稿副本，按 slide_masters[m].slide_layouts[l] 和占位符 idx 沿用版式。新稿移除示范内容。正文、表格和形状保留可编辑性，守住内容区和字体层级。拥挤先删重复信息。尽早另存可恢复版本。

## 交付
1. 写入 PPTX 和 result.json，保留 case_id。自定义契约按原字段、分支和类型交付。缺省时参照 FORMAT.md，初稿用 partial 和空 rendering 对象。
2. 运行 `python3 /skills/weekly-skill/scripts/ppt_tool.py audit --input /input --output /app/output --work /app/work --sync-rendering`。默认格式自动同步实测预览，自定义契约仅读取 audit_report.json 的 render 并回填允许的字段。
3. 核对可见页数、PDF 文字、边界、备注和证据。修复错误，按需查警告。仅改稿后重新导出，最多修复两轮。不得声称未做过的目视复核。
4. 删除已解决的限制。要求满足才标 success，实质缺项用 partial 并说明影响，无可用交付才 failed。单案目标 45 次请求、600 秒以内。
