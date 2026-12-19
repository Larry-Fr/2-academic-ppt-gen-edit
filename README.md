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

### 按需查论文表格和图注

运行 inspect 后，按 SKILL.md 的示例从 scripts 导入 evidence.lookup。参数 ref 可用 Table 2、表 2、Fig. 2 或图 2。page 从 PDF 第 1 页开始计数。结果只供成稿脚本使用，无须添加交付字段。

单层表头、有水平分隔线且能确认表注时，候选项可含 header、rows 和 bbox。每格保留字符串精度和原有空位。表内分组、表注中的单位和空白含义须结合原文判断。选行后复用同一份数据更新表格、讲稿和证据。图注定位仅返回文字与页序，不提取或验证原图。

坐标识别使用可选的 pdfplumber，本地验证版本为 0.11.9。缺库、复杂表头、不可辨符号或歧义引用可能仅返回上下文。无可靠文本时按原材料核对，无法确认则说明限制。不要用全文数字命中代替行列比对。

## 好效果

本地用同一代理模型分别在无 Skill、v5、v6 三种条件下各完成四个精简任务，统一用 Windows 上的 LibreOffice 和 Poppler 渲染。三个条件都正确呈现了两篇论文的 18 个共同数值单元格。无 Skill 和 v5 的成稿代码手填了这些数值，v6 从原表取值。仅改两份测试副本中各一处数据，重跑原成稿代码并刷新证据后，v6 两份稿件的表格、备注差值与证据都同步更新，另两组保留旧值。

这次收益体现在减少手抄和数据变化后的重做。三组首次制作分别使用 10、11、13 次本地工具调用，未观察到首次提速。每组只跑一次，任务经缩短，没有官方 DeepSeek 评测结果。本次发布的仓库目录包含 v6 的六个 Skill 文本资源。

## 复用与局限

新任务换用独立工作目录。inspect 报告中的 text_cache 指向工作目录内按 PDF 内容摘要命名的 JSON，内含正文和页数。敏感材料的缓存随工作目录管理，排除在交付件之外。正文提取环境变化时换用新目录。图表仍须核对原页。

本地自动化以模拟转换器测试导出接口，未实测 Linux 的 LibreOffice 与 Poppler 组合。保留页检查覆盖文字、备注、隐藏状态和嵌入图像，无法覆盖全部位置、样式和动画。页数一致不能证明科学结论正确或版式无误。

[公开测试与复现方法](tests/README.md)。比赛包只含六个 Skill 文件，测试和开发轨迹单独保存。
