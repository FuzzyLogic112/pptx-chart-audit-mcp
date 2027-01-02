# pptx-chart-audit-mcp

![pptx-chart-audit-mcp 封面预览](assets/readme-banner.png)

本地运行的 **stdio MCP Server**，用于对 PowerPoint（`.pptx`）原生图表与外部 Excel（`.xlsx`）源表执行**三方对账**（**PPT 图表缓存** ↔ **PPT 内嵌工作簿** ↔ **外部 Excel 源表**）和**回读验证的指定方向同步**。

> 所有操作均基于本地离线 OOXML 文件完成，无需上传文件、无需联网，也不依赖云端 API。

---

## 核心能力（v0.1.1）

首版提供三个 MCP 工具，覆盖「识别图表 → 三方对账 → 预览/执行同步并回读复核」完整闭环：

| MCP 工具 | 用途 | 关键输出 |
| --- | --- | --- |
| `list_charts` | 列出 PPTX 内的原生图表（及潜在的图片图表候选） | 页码、稳定 `chart_id`、图表类型、是否支持、系列与分类标签、同名冲突提示 |
| `audit_chart_values` | 接收 PPTX、XLSX、`chart_id` 和明确点位映射，逐点核对三方已保存数据 | 图表缓存值、内嵌工作簿值、外部源表值、源单元格、状态（`match` / `diff` / `unverifiable`）、差异原因与消歧建议 |
| `sync_chart_values` | 按指定方向或明确新值执行预览 / 同步 | 支持 `excel_to_ppt`、`ppt_to_excel`、`set_value`；默认预览/生成新文件；临时文件和最终输出路径均回读验证；覆盖模式自动备份并在中途失败时回滚 |

### 三种同步模式与安全守卫

1. **`excel_to_ppt`（Excel → PPT）**：以外部 Excel 源表为准，外科手术式更新 PPT 内嵌工作簿对应单元格与图表 XML `<c:numCache>` 缓存，保留图表样式、系列顺序、坐标轴与工作表格式。
2. **`ppt_to_excel`（PPT → Excel）**：以内嵌工作簿为准回写外部 Excel 指定单元格。若检测到 **PPT 图表缓存与内嵌工作簿存在内部冲突**，默认暂停并报告具体位置与两边数值，等待用户显式指定 `conflict_resolution`（`use_embedded` / `use_chart_cache`）或改用 `set_value` 提供新值。
3. **`set_value`（指定新值同步两边）**：例如「把第 1 页销量图的 6 月改成 130」，同步写入 PPT 图表缓存、PPT 内嵌工作簿与外部 Excel 对应单元格，相邻月份和样式保持原样。

**关键安全机制**：
- **公式守卫**：公式单元格作为**写入目标**时，立即暂停该项并报告精确文件/工作表/单元格/公式；作为**读取来源**时，读取文件已保存的结果并显式提示「未重新计算公式」（若公式无保存结果则返回 `unverifiable`）。
- **三方分类对齐与两阶段回读复核**：对账、预览（`dry_run=True`）、执行（`dry_run=False`）与回读均同时核对**图表分类缓存**、**内嵌工作簿分类范围**及**外部 Excel 映射分类行列**；遇到标签冲突（如图表缓存 5 月/6 月互换）、重复标签或分类引用不明时立即暂停写入并指明具体点位，显式传入 `category_index` 亦不可跳过冲突。写入临时文件与发布到最终输出路径后均同时回读确认分类、单元格坐标和数值，失败则回滚或清理本次生成的输出。
- **默认不覆盖 + 覆盖前备份 + 中途失败自动回滚**：默认生成 `*.synced.pptx` / `*.synced.xlsx`；拒绝已有目标、错误后缀、源/目标或双目标同文件。非覆盖模式通过同目录硬链接原子发布（如目标磁盘不支持硬链接，安全失败，不降级为覆盖）。显式指定 `overwrite=True` 时先创建带时间戳的 `.bak.*` 备份，若发布失败自动从备份恢复已替换文件并校验 SHA-256。
- **保护公式缓存、明确计算范围**：仅修改 XLSX 目标常量单元格 XML 与工作簿重算设置，其余成员内容保持不变。保留非目标公式和其上次保存结果；不在 MCP 内重算公式，相关公式的缓存可能已过期，须在 Excel 中重新计算（手动计算模式需用户触发）。同批次修改的工作簿若又用其公式缓存作为映射证据，则暂停。分类引用缺失或标签无法核实时一律暂停写入。

---

## 近似开源项目核查与复用说明

动手前已按开源优先原则核查 GitHub 上最接近的仓库与许可证：

| 项目 / 库 | 仓库链接 | 许可证 | 能力与差距分析 | 本项目复用范围 |
| --- | --- | --- | --- | --- |
| **python-pptx** | https://github.com/scanny/python-pptx | **MIT** | 成熟的 PPTX 读写库，支持遍历幻灯片、原生图表与内嵌工作簿部件；但高层 `chart.replace_data()` 会重建整个内嵌工作簿，可能丢失格式与无关工作表，且不含三方对账 | **直接作为核心依赖复用**：用于 PPTX 幻灯片/形状/图表遍历、内嵌工作簿部件定位，以及合成测试样例生成 |
| **powerpoint-data-extractor** | https://github.com/jamesyoung93/powerpoint-data-extractor | **未声明开源许可证（No License）** | 只读提取 PowerPoint 图表/表格/内嵌工作簿到 JSON/Databricks，不做外部 Excel 三方对账、不回写文件、非 MCP 服务 | **仅调研边界，未复制或引入任何源码**（因缺少开源许可证且无三方对账/编辑/MCP 能力） |
| **openpyxl** | https://foss.heptapod.net/openpyxl/openpyxl | **MIT** | 支持 `data_only=False`（读公式与样式保留写回）和 `data_only=True`（读已保存公式结果） | **直接作为核心依赖复用**：双模式读取外部/内嵌 `.xlsx`，并在保留单元格样式与无关公式的前提下只修改明确映射的常量单元格 |
| **lxml** | https://github.com/lxml/lxml | **BSD-3-Clause** | 精确、安全的 XML 解析与修改 | **直接作为核心依赖复用**：外科手术式读取并更新 `ppt/charts/chart*.xml` 中的 `<c:numCache>`，保留所有样式、图例、标题与未改动 ZIP 部件 |
| **MCP Python SDK (`mcp`)** | https://github.com/modelcontextprotocol/python-sdk | **MIT** | 官方 MCP 协议服务端与 stdio 客户端 SDK | **直接作为核心依赖复用**：构建本地 stdio MCP Server 及真实 MCP 客户端端到端测试 |
| **Office-PowerPoint-MCP-Server** | https://github.com/GongRzhe/Office-PowerPoint-MCP-Server | **MIT** | 通用 PPT 生成与编辑 MCP，不涉及图表缓存/内嵌表/外部源表三方对账与事务回滚 | 未复用（定位不同） |
| **point-receipt** / **chart-witness** | https://github.com/Masanori-Spec/point-receipt · https://github.com/ken768095737/chart-witness | **MIT** / **Apache-2.0** | 聚焦 PPTX 图表缓存与内嵌表之间的比对/修复（CLI），不支持外部 Excel 三方对账、双向同步、指定新值同步或 MCP 接入 | 未复用（供边界参考） |

**核心自研增量**：三方对账引擎（`audit_engine.py`）、Excel A1 一维范围/坐标解析与同名消歧（`a1_utils.py`）、保样式外科手术式 PPTX/XLSX 同步器、临时文件及发布后回读验证与覆盖失败自动回滚事务（`sync_engine.py`）、以及本地 stdio MCP 工具层（`server.py`）。

---

## 快速安装与运行

需要 **Python 3.10+**。

```bash
git clone https://github.com/FuzzyLogic112/pptx-chart-audit-mcp.git
cd pptx-chart-audit-mcp
pip install -e .
```

验证命令行入口：

```bash
pptx-chart-audit-mcp --version
# 或
python -m pptx_chart_audit_mcp --version
```

一键运行真实 MCP stdio 客户端端到端演示（使用仓库内置合成样例 `samples/`）：

```bash
python examples/run_mcp_demo.py
```

---

## 客户端接入示例

### Gemini CLI

在用户级 `~/.gemini/settings.json`（Windows 为 `%USERPROFILE%\.gemini\settings.json`）或项目级 `.gemini/settings.json` 中加入（示例见 [examples/gemini-cli-settings.json](examples/gemini-cli-settings.json)）：

> 提示：Gemini CLI 建议 server 别名使用连字符（如 `pptx-chart-audit`）而非下划线。

```json
{
  "mcpServers": {
    "pptx-chart-audit": {
      "command": "python",
      "args": ["-m", "pptx_chart_audit_mcp"]
    }
  }
}
```

配置保存后重启 `gemini`，在对话中执行 `/mcp` 即可看到 `list_charts`、`audit_chart_values`、`sync_chart_values`。

### OpenAI Codex CLI

方式一：通过命令注册：

```bash
codex mcp add pptx-chart-audit -- python -m pptx_chart_audit_mcp
```

方式二：直接编辑 `~/.codex/config.toml` 或项目根目录 `.codex/config.toml`（示例见 [examples/codex-config.toml](examples/codex-config.toml)）：

```toml
[mcp_servers.pptx_chart_audit]
command = "python"
args = ["-m", "pptx_chart_audit_mcp"]
```

配置完成后可用 `codex mcp list` 或会话内 `/mcp` 验证。

---

## 实测示例：发现差异 → 同步 → 回读验证

以下为通过真实 MCP Python 客户端（`mcp.ClientSession` + `stdio_client`）调用 `python -m pptx_chart_audit_mcp`，对合成样例 `samples/q2_sales_report.pptx` 与 `samples/q2_sales_source.xlsx` 执行的真实输出摘录（可通过 `python examples/run_mcp_demo.py` 完整复现）：

1. **`tools/list`**：返回 `["list_charts", "audit_chart_values", "sync_chart_values"]`
2. **`list_charts`**：识别第 1 页柱状图 `s1:shape3:chart1`（分类 `["4月", "5月", "6月"]`，系列 `["华东区", "华北区"]`）
3. **`audit_chart_values`（发现差异）**：

```json
{
  "chart_id": "s1:shape3:chart1",
  "summary": {
    "total_points": 2,
    "matched_count": 1,
    "diff_count": 1,
    "unverifiable_count": 0,
    "overall_status": "diff"
  },
  "points": [
    {
      "series": "华东区",
      "category": "4月",
      "status": "match",
      "chart_cache_value": 80,
      "embedded_workbook_value": 80,
      "external_excel_value": 80,
      "embedded_location": "Sheet1!B2",
      "external_location": "Sales!B2"
    },
    {
      "series": "华东区",
      "category": "6月",
      "status": "diff",
      "chart_cache_value": 100,
      "embedded_workbook_value": 120,
      "external_excel_value": 120,
      "embedded_location": "Sheet1!B4",
      "external_location": "Sales!B4",
      "ppt_internal_conflict": true,
      "diff_reasons": ["ppt_cache_differs_from_embedded_and_external"]
    }
  ]
}
```

4. **`sync_chart_values`（`mode="excel_to_ppt"`, `dry_run=false` 直接同步并内置临时文件回读复核）**：

```json
{
  "status": "synced",
  "mode": "excel_to_ppt",
  "dry_run": false,
  "overwrite": false,
  "output_pptx_path": "samples/q2_sales_report.synced.pptx",
  "applied_changes": [
    {
      "target": "ppt_chart_cache",
      "location": "ppt/charts/chart1.xml::series[0](华东区)::pt[2](6月)",
      "old_value": 100,
      "new_value": 120,
      "changed": true
    }
  ],
  "verification": {
    "verified": true,
    "basis": "saved_file_data_readback",
    "audit_overall_status": "match",
    "matched_count": 1,
    "diff_count": 0,
    "unverifiable_count": 0,
    "conclusion": "回读验证通过：1/1 个点位三处值均与预期一致。"
  }
}
```

5. **`audit_chart_values`（对发布后的输出文件二次独立回读复核）**：

```json
{
  "pptx_path": "samples/q2_sales_report.synced.pptx",
  "summary": {
    "total_points": 2,
    "matched_count": 2,
    "diff_count": 0,
    "unverifiable_count": 0,
    "overall_status": "match"
  },
  "points": [
    {
      "series": "华东区",
      "category": "4月",
      "status": "match",
      "chart_cache_value": 80,
      "embedded_workbook_value": 80,
      "external_excel_value": 80
    },
    {
      "series": "华东区",
      "category": "6月",
      "status": "match",
      "chart_cache_value": 120,
      "embedded_workbook_value": 120,
      "external_excel_value": 120,
      "ppt_internal_conflict": false
    }
  ]
}
```

---

## 合成样例与自动化测试

仓库 `samples/` 中仅包含由 [examples/generate_samples.py](examples/generate_samples.py) 生成的**纯合成虚构数据**，不含任何真实业务或隐私信息：

- `samples/q2_sales_report.pptx` + `samples/q2_sales_source.xlsx`：包含柱状图（4月/5月一致、6月图表缓存漂移为 100 vs 内嵌/外部均为 120）与折线图（PPT 为 240 vs 外部 Excel 旧值 210），以及公式汇总列 `Sales!D2:D4`。
- `samples/edge_cases/edge_cases.pptx` + `samples/edge_cases/edge_cases_source.xlsx`：包含同名系列（两个「销量」）、缺失 `<c:numCache>` 缓存、不支持的饼图、静态图片（模拟图片图表）、多工作表与无缓存公式单元格。

运行全部自动化测试（覆盖 6 大验收场景 + 真实 MCP stdio 客户端端到端测试）：

```bash
pip install -e ".[dev]"
pytest -v
```

### 验收记录

- **已保存文件数据验收（主验收口径）**：`pytest -v` 全部 **12 项基础验收**（另有文件完整性专项回归），覆盖三方一致、缓存漂移修复、PPT 回写 Excel、指定新值 130 同步三处且保样式与相邻月份、PPT 内部冲突/公式写入守卫/同名歧义/缺缓存/图片图表报告具体位置、覆盖模式中途写入失败自动备份回滚，以及真实 `mcp.ClientSession` + `stdio_client` 跑通 `tools/list` → 对账 → 同步 → 回读复核。
- **Microsoft PowerPoint 打开验证（附加实测记录）**：在 Windows 本机 Microsoft PowerPoint（Office 16）中通过 COM 只读打开 `set_value=130` 同步后的合成 PPTX，零修复提示、幻灯片数 `2`、主图表标题 `月度区域销量（柱状图）` 完整保留，系列 1 渲染数值确认为 `80, 95, 130`。

---

## 首版边界（v0.1.0）

- **传输方式**：本地 `stdio` MCP Server。
- **文件与图表范围**：未加密的 Transitional OOXML `.pptx`、`.xlsx`；原生柱状图 / 条形图（`barChart` / `bar3DChart`）与折线图（`lineChart` / `line3DChart`）。
- **只改明确映射的常量值**：保留图表样式、系列顺序、工作表格式和未涉及内容；公式写入目标暂停并报告位置；公式读取来源显式标注「读取的是文件已保存结果」。
- **无法验证的显式上报**：缓存缺失、图片图表（静态图）、饼图等非支持图表类型、外部链接图表、映射歧义或缺少已保存公式结果时，返回 `unverifiable` 并给出具体位置与建议。

## License

[MIT](LICENSE) © 2027 FuzzyLogic112
