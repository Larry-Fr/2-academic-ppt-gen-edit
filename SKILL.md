---
name: academic-ppt-gen-edit
description: 面向学术 PPT 从零生成与基于起始稿定向编辑的轻量化工作流：读取论文 PDF/材料、母版模板与可选 starting_deck，产出保母版可编辑 .pptx、页级证据映射、逐页变更记录、真实 PDF/PNG 预览与合规 result.json。适用于学术汇报、组会/答辩/评审 PPT 生成、局部改写、换受众与图表证据核验。
---

# 学术 PPT 生成与编辑（轻量化外骨骼工作流）

## 前置约定与禁止行为
- 执行前必读同目录 `FORMAT.md`；临时文件放 `/app/work`，最终产物放 `/app/output/`（优先遵循 `/input/case.json` 指定路径）。
- **禁止行为**：禁止整段搬运论文摘要；禁止缺图或位图不可取数时画假曲线/假数据；禁止覆盖模板母版或误改未点名保留页；禁止脑补未报告数值或将相关性拔高为因果；禁止跳过渲染校验谎报 `success`。

## 步骤 1：探底与真实源材料建档
- **交付要求**：运行 `python3 <skill_dir>/scripts/ppt_tool.py inspect --input /input --work /app/work`，获取 `case_id`、受众/时长/页数上限、动态 `output_contract` 必填键、PDF 页数与 `Fig./Table` 锚点、模板母版 Layout 与缺字体清单，以及（如有）`starting_deck` 逐页基线。
- **事实边界**：真实读取源 PDF（优先 `pdftotext -layout`/`pdfplumber`/`pypdf` 提正文与表格，`pdfimages`/`pdftoppm` 裁原图，扫描件降级 OCR）；无 `starting_deck` 判 `generate`，有则判 `edit`。
- **异常处理**：原文未报告指标或缺失图件立即登记至 `uncertainty`，绝不凭标签猜数据。

## 步骤 2：双模态保母版成稿与证据映射
- **交付要求**：
  - `generate` 模式：按“问题→方法→关键证据→局限/结论”建页，沿用模板母版与真实 Layout；每页 1 个核心主张 + 3~5 条精简要点 + 演讲备注 + `evidence_map` 四要素（对象/对照组 + 原值原单位 + 条件限定词 + 原文页/图/表定位）。
  - `edit` 模式：基于 `starting_deck` 原地修改，未点名保留页保持原样（`preserved: true`），严守页数上限并按目标受众改写，逐页写入 `change_records`（改前/改后/原因）。
- **事实边界**：原图直接裁剪插入（`original_cropped`），仅存在原始数据表时重绘（`redrawn_from_table`）；保留原文数值精度与单位，绝不按印象取整。
- **异常处理**：缺图/位图不可取数标 `missing_or_unextractable` + `needs_review`；未报告指标页面写 `未报告`；缺字体或槽位不足记入 `uncertainty`。

## 步骤 3：确定性渲染审计与定向修复（≤2 轮）
- **交付要求**：落盘 `/app/output/slides.pptx` 与 `/app/output/result.json` 后运行 `python3 <skill_dir>/scripts/ppt_tool.py audit --input /input --output /app/output --work /app/work`。
- **事实边界**：脚本自动尝试 LibreOffice→PDF、`pdftoppm`→PNG 并校验三方页数一致、`.pptx` 可打开、`case_id` 与全部 `output_contract` 顶层字段齐全、保留页未损与软告警清单。
- **异常处理**：仅退出码非 0（致命 `[ERROR]`）时修复并重跑，**最多 2 轮**；`[WARN]` 仅作软提示不硬拦；2 轮后仍受限或渲染工具缺失时，诚实标 `status: "partial"` 并将原因写入 `uncertainty` 与 `limits` 立刻落盘。

## 步骤 4：聚焦语义复核与预算收口
- **交付要求**：交付前快速核对 4 类高发错位：① 主体与对照组归属；② 比较方向（升/降、优/劣）；③ 限定词强度（相关性/样本量/局限性）；④ 受众口吻与保留页一致性。
- **事实边界**：确认 `result.json` 各字段自洽；尽早保存可用版本，单案控制在 ≤45 次请求、≤600 秒内完成。
