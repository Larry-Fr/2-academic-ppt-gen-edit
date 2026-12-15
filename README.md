# 学术 PPT 生成与编辑 v4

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

本地使用相同的合成输入运行 14 项定向回归，v3 通过 2 项，v4 通过 14 项。测试专门覆盖已知缺口与新增接口，包括封闭契约、可选字段、指定文件名、旧预览隔离、保留页换图与改备注、正常另存及历史回归。该结果只说明这些行为得到验证，不能推算官方分数或模型效率。

另用 PowerPoint 导出含可编辑表格、图片和备注的合成稿，PDF 文本保留表头及 94.6%。本地渲染接口回归使用模拟转换器，尚未实测 Linux 下的 LibreOffice 与 Poppler 组合。保护检查比较文字、备注、隐藏状态和嵌入图片，重新编码可能触发差异，无法覆盖全部动画与样式。页数一致也不能证明科学结论正确或排版无误。
