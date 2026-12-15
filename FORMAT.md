# 默认交付格式

原题另有 output_contract 时逐项遵守，包括嵌套类型、选定分支、额外字段限制与文件名。inspect 仅列出可静态识别的顶层必填键，不能代替完整契约核对。开放契约补充下述信息，封闭契约使用其允许的字段承载。

默认在 /app/output 放 slides.pptx、result.json、preview/preview.pdf 和逐页 preview/slide-01.png 等。路径相对该目录。工作日志、审计报告和草稿留在 /app/work。

## result.json

- case_id 原值，mode 为 generate 或 edit，status 为 success、partial 或 failed。
- deck 记录文件名、总页数、听众、时长、模板与逐页标题和叙事角色。说明隐藏页与可见页。讲者备注直接写入演示稿。
- evidence_map 按页列核心主张及其来源文件、印刷页码或 PDF 页序、章节与图表编号、支持主张的原文短句或表格行列。每张图注明引用原图 original_cropped 或依据数据重绘 redrawn_from_table。标明派生值计算方法。纯导航页注明用途。
- change_records 逐项包含页码、对象、改前、改后、原因与证据定位。生成模式可用空数组。sources 列实际使用材料及版本。uncertainty 和 limits 分别记录待核实事项及其对使用的影响，没有则为空数组。
- rendering 初始为 {}，运行 audit --sync-rendering 后填入实测字段。可补充实际渲染命令与字体检查结果。checked 仅表示本次导出文件和页数检查通过，不能证明视觉正确。未检测字体时写未知。

## 判定示例

若必答问题均有依据、模板与保留页符合要求、稿件可编辑且预览校验通过，可写 `"status": "success"`。原文没有报告某指标时如实说明。允许直接引用的原图无法取数，或字体回退经核实不影响要求时，披露限制即可。

若要求提供的图确实缺失，注明 missing_or_unextractable、受影响页和替代证据。必需字体缺失且影响版式、预览缺失或页数不符等实质缺项使用 partial。渲染失败时 pdf_path 为 null，png_paths 为空数组，checked 为 false。不要沿用上次的预览。
