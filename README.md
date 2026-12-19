# 学术 PPT 生成与编辑 v6

## 好任务

一场组会可能只有几分钟。听众要知道方法解决了什么、和谁比较、证据是否足以支持结论，以及结果在哪些条件下失效。讲者还需要在会前替换数据或调整顺序。本作品把可编辑页面、讲者备注、来源定位和修改记录放进同一套交付流程，支持新建汇报和定向修改旧稿。

## 好作品

Agent 读取实际材料并使用原生 PowerPoint 对象成稿。工具提供模板与证据索引、页序与备注检查、渲染和结果核对。按题目给定的页数、时长和听众取舍内容，默认格式见 [FORMAT.md](FORMAT.md)，执行流程见 [SKILL.md](SKILL.md)。

### 运行环境

平台安装目录为 /skills/weekly-skill。脚本使用 Python 3.10 及以上标准库。自行复现可使用 Python 3.12，在虚拟环境执行 `python -m pip install python-pptx==1.0.2 Pillow pypdf pdfplumber`。成稿使用 python-pptx，Pillow 可加强 PNG 校验。Linux 上通过发行版软件包安装 libreoffice-impress、poppler-utils、fontconfig 和材料所需字体，确认 soffice、pdftoppm、pdftotext、fc-list 在 PATH。源模板、起始稿、数据和图片来自当次授权输入，无需作者的本地文件。扫描件可能需要额外 OCR。

### 最小调用示例（虚构输入与示意输出）

在 /input 放入 template.pptx、paper.pdf、task.md 及以下 case.json。示例任务为面向同组研究者的两分钟方法比较，要求讲清对照条件和局限。

```json
{"case_id":"demo","audience":"组会","time_minutes":2,"max_slides":3,"template":"template.pptx"}
```

加载 Skill 后让 Agent 根据上述材料制作汇报。先运行第一条命令。Agent 按报告中的真实版式创建问题页、可编辑比较表页和边界页，填写证据及备注，保存 slides.pptx 和 result.json，再运行第二条命令。

```sh
python3 /skills/weekly-skill/scripts/ppt_tool.py inspect --input /input --work /app/work
python3 /skills/weekly-skill/scripts/ppt_tool.py audit --input /input --work /app/work --output /app/output --sync-rendering
```

示意输出为 /app/output 下的可编辑稿、result.json、preview/preview.pdf 和三张逐页 PNG。若三页均可见且完整导出，rendering 片段示例为 `{"checked":true,"page_counts":{"pptx":3,"pdf":3,"png":3}}`。自定义契约由 Agent 依据 audit_report.json 回填允许的字段。保存输入版本、运行命令和修改记录，交付前保留上一版至工作目录，回滚时恢复同版稿件和 JSON 并重新渲染。

## 好效果

本地同一份合成 PDF 运行一次 inspect 和两次 audit，v4 提取正文 3 次，v5 只提取 1 次。内容变化或缓存损坏时重新解析。数值按完整数值和单位比对，允许单位前留空，保留小数精度。数值出现过仍需核对其所属行列。预览始终按本次成稿导出。

原 14 项回归全部通过。新增 6 项同输入测试，v4 通过 3 项，v5 通过 6 项。另用同一代理模型按相同任务起草关键页，匿名评审认为 v5 和无 Skill 组整体接近。v5 指出了误差类型和显著性归属不明，无 Skill 组的标题更直观。这次比较只覆盖两组合成材料的文字草稿，不能推算官方 DeepSeek 的分数或速度。

## 复用与局限

新任务换用独立工作目录。inspect 报告中的 text_cache 指向工作目录内按 PDF 内容摘要命名的 JSON，内含正文和页数。敏感材料的缓存随工作目录管理，排除在交付件之外。正文提取环境变化时换用新目录。图表仍须核对原页。

本地自动化以模拟转换器测试导出接口，未实测 Linux 的 LibreOffice 与 Poppler 组合。保留页检查覆盖文字、备注、隐藏状态和嵌入图像，无法覆盖全部位置、样式和动画。页数一致不能证明科学结论正确或版式无误。

[本地回归与复现方法](tests/README.md)。比赛包仅含六个 Skill 文件，测试和开发记录独立保存。

## V6 可选证据定位

V6 保留短入口和原有 inspect、audit 命令，新增按需加载的 scripts/evidence.py。它从论文 PDF 缓存中定位图注和带坐标的简单表格，保留空单元格、单位和原始精度。复杂表头、扫描件和歧义符号会返回待复核上下文。成稿脚本可将同一组行数据复用到原生表格、讲稿和 evidence_map，减少重复抄录。