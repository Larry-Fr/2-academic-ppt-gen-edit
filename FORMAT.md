# 输出契约与证据映射规范（FORMAT）

本文件规定 `/app/output/` 下的交付清单、动态 `output_contract` 兼容规则、`result.json` 字段定义以及异常/不确定性诚实标注规则。

---

## 一、交付目录与产物清单（`/app/output/`）

1. **可编辑演示文件**：`slides.pptx`（若 `/input/case.json` 指定了输出文件名，则以指定路径为准）。
2. **真实导出预览**：`preview/preview.pdf` 及逐页 `preview/slide-01.png`、`slide-02.png` ...
   - 仅当真实执行 LibreOffice / `pdftoppm` 渲染成功时填写路径；若渲染失败或环境缺少渲染器，必须置 `pdf_path: null`、`png_paths: []`、`checked: false`，并在 `uncertainty` 与 `limits` 中如实记录，**严禁伪造**。
3. **主契约文件**：`/app/output/result.json`（自包含全部核心结构，按需可同步落盘 `evidence_map.json`、`change_log.json`）。

---

## 二、动态 `output_contract` 兼容规则

1. 读取 `/input/case.json` 的 `case_id`、任务约束（`audience`、`time_minutes`、`max_slides`），以及 `output_contract`（兼容 `result_schema` / `expected_output` / `contract` 键名）。
2. **双模态自动判定**：若 `/input/case.json` 未显式指定 `mode`，检测到 `starting_deck`（或已有 `.pptx` 起始稿）自动判为 `edit`，否则判为 `generate`。
3. `/app/output/result.json` 必须包含 `case_id` 与 `output_contract` 声明的**全部顶层字段**。对于原文或输入未提供、无法从运行产物派生的契约字段，置 `null` 或 `"未报告"` 并写入 `uncertainty`，严禁为凑字段而编造取值。

---

## 三、`result.json` 标准字段定义

| 字段 | 类型 | 必填 | 说明与约束 |
| :--- | :--- | :---: | :--- |
| `case_id` | `string` | 是 | 与 `/input/case.json` 一致 |
| `mode` | `string` | 是 | 枚举：`"generate"` \| `"edit"` |
| `status` | `string` | 是 | 枚举：`"success"` \| `"partial"` \| `"failed"`（严禁使用自造状态词） |
| `deck` | `object` | 是 | 含 `title`, `audience`, `time_minutes`, `max_slides`, `slide_count_actual`, `main_line`, `template_used`, `starting_deck_used`, `slides[]` |
| `deck.slides[]` | `array<object>` | 是 | 每页含 `index`, `role`, `layout`, `title`, `claim`, `bullets[]`, `figures[]`, `notes`, `preserved`（`boolean`） |
| `evidence_map` | `array<object>` | 是 | 页级证据映射（字段见下） |
| `rendering` | `object` | 是 | 含 `pptx_path`, `pdf_path`, `png_paths[]`, `page_counts`（`pptx`/`pdf`/`png`）, `font_check`（`required_fonts[]`/`missing_fonts[]`）, `renderer_cmd`, `checked` |
| `change_records` | `array<object>` | 是 | 逐页变更与版本记录（字段见下） |
| `sources` | `array<string>` | 是 | 实际读取的原始输入文件路径清单 |
| `uncertainty` | `array<object>` | 是 | 异常/缺项/降级记录（无异常时为 `[]`）；每条含 `item`, `status`（`"missing"` \| `"needs_review"` \| `"degraded"`）, `reason`, `impact` |
| `limits` | `array<string>` | 是 | 局限性与未完成项说明（无局限时为 `[]`） |

### `status` 严格判定条件
- `"success"`：仅当 `.pptx` 可正常打开、页数满足上限、真实渲染生成 `PDF + PNG` 且 `pptx/pdf/png` 三方页数一致、无致命硬伤且无未解决阻塞项时使用。
- `"partial"`：凡存在缺图、位图不可取数、字体缺失、渲染器不可用或页数/排版经 2 轮修复仍存隐患时，必须标 `"partial"` 并写明 `uncertainty` 与 `limits`。
- `"failed"`：无法产出可打开的演示文件或核心契约严重缺失时使用。

### `evidence_map[]` 子字段规范
每条记录对应页面的一条核心主张或图表引用，必须包含：
- `slide_index` (`int`)、`claim` (`string`)
- `subject_and_control` (`string`)：主体对象与对照组（无对照组写 `"无对照组（未报告）"`）
- `value_and_unit` (`string`)：原始数值与单位（严禁按印象取整或擅自换算）
- `condition_qualifier` (`string`)：样本量、时间点、统计显著性或相关性/因果限定词
- `source_anchor` (`string`)：精确原文定位（如 `Section 3.2, Table 1, p.4`）
- `verbatim_quote` (`string`)：原文逐字短句锚点
- `figure_policy` (`string`)：枚举 `"original_cropped"` \| `"redrawn_from_table"` \| `"missing_or_unextractable"` \| `"none"`
- `verification_status` (`string`)：枚举 `"verified"` \| `"missing"` \| `"needs_review"`

### `change_records[]` 子字段规范
- `slide_index` (`int`)、`action` (`"preserved"` \| `"modified"` \| `"added"` \| `"removed"`)
- `what` (`string`)、`why` (`string`)、`before_summary` (`string`)、`after_summary` (`string`)

---

## 四、异常与不确定性标注铁律

1. **`verified`**：数值、单位、图号/表号及限定词均已与原文或数据表逐字/逐数核实一致。
2. **`missing`**：原文或材料未报告该指标/条件/图件时，页面与备注中直接写 `"未报告"`，并在 `uncertainty` 记录，**严禁根据常识推断补全**。
3. **`needs_review` / `degraded`**：遇到扫描件 OCR 模糊、原图为位图无法取数、模板指定字体缺失回退、渲染工具缺失或经 2 轮自动修复仍存在文本溢出风险时，保留原始状态并诚实落盘，严禁画假曲线或伪造渲染结果。

---

## 五、最小合法示例（⚠️ 虚构示例，非官方正式案例结果）

```json
{
  "case_id": "demo-edit-001",
  "mode": "edit",
  "status": "partial",
  "deck": {
    "title": "催化剂稳定性阶段汇报（评审精简版）",
    "audience": "项目评审专家",
    "time_minutes": 8,
    "max_slides": 5,
    "slide_count_actual": 4,
    "main_line": "保留背景→修正性能对比→补充表征图限制→收束结论",
    "template_used": "/input/template.pptx",
    "starting_deck_used": "/input/starting_deck.pptx",
    "slides": [
      {
        "index": 1,
        "role": "title",
        "layout": "Title Slide",
        "title": "催化剂稳定性阶段汇报",
        "claim": "开场明确汇报主题与研究范围",
        "bullets": [],
        "figures": [],
        "notes": "原样保留起始稿封面。",
        "preserved": true
      },
      {
        "index": 2,
        "role": "evidence",
        "layout": "Title and Content",
        "title": "活性与稳定性对比（修正版）",
        "claim": "样品 A 在 25°C 下过电位为 240 mV，显著低于对照组 B（310 mV），但 85°C 高温稳定性原文未报告。",
        "bullets": [
          "样品 A @10 mA/cm2 过电位 240 mV（对照组 B 为 310 mV，N=6）",
          "原文仅报告相关性（r=0.81, p=0.002），未验证因果机制",
          "85°C 高温长期稳定性：未报告"
        ],
        "figures": [],
        "notes": "向评审强调 240 mV vs 310 mV 的对照基准，如被问及 85°C 数据需明确说明原文未测。",
        "preserved": false
      }
    ]
  },
  "evidence_map": [
    {
      "slide_index": 2,
      "claim": "样品 A 过电位低于对照组 B",
      "subject_and_control": "样品 A vs 对照组 B",
      "value_and_unit": "240 mV vs 310 mV @10 mA/cm2",
      "condition_qualifier": "25°C, N=6; 相关性 r=0.81, p=0.002（未验证因果）",
      "source_anchor": "Section 3.1, Table 1, p.4",
      "verbatim_quote": "Sample A achieves 240 mV at 10 mA/cm2 compared to 310 mV for B (N=6).",
      "figure_policy": "none",
      "verification_status": "verified"
    }
  ],
  "rendering": {
    "pptx_path": "/app/output/slides.pptx",
    "pdf_path": "/app/output/preview/preview.pdf",
    "png_paths": [
      "/app/output/preview/slide-01.png",
      "/app/output/preview/slide-02.png"
    ],
    "page_counts": {"pptx": 2, "pdf": 2, "png": 2},
    "font_check": {"required_fonts": ["Arial"], "missing_fonts": []},
    "renderer_cmd": "soffice --headless --convert-to pdf + pdftoppm -png",
    "checked": true
  },
  "change_records": [
    {
      "slide_index": 1,
      "action": "preserved",
      "what": "保持原样",
      "why": "任务未要求修改封面页",
      "before_summary": "封面页原内容",
      "after_summary": "封面页原内容"
    },
    {
      "slide_index": 2,
      "action": "modified",
      "what": "修正数值单位并收紧因果表述，补充未报告提示",
      "why": "原稿误写为 24 mV 且夸大为因果证明",
      "before_summary": "24 mV，证明导致性能提升",
      "after_summary": "240 mV vs 310 mV，相关性 r=0.81 (p=0.002)，85°C 未报告"
    }
  ],
  "sources": ["/input/case.json", "/input/paper.pdf", "/input/starting_deck.pptx"],
  "uncertainty": [
    {
      "item": "85°C 高温长期稳定性数据",
      "status": "missing",
      "reason": "源论文与数据表均未测试或报告 85°C 工况",
      "impact": "第 2 页以“未报告”标注，未做推断补全"
    }
  ],
  "limits": ["85°C 高温稳定性指标在源材料中缺失，需后续补测。"]
}
```
