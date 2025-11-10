# HSWordFlow 详析设计

## 1. 模块视图
| 模块 | 职责 | 依赖 |
| --- | --- | --- |
| `TaskPaneShell` | 初始化 Office.onReady、主题、全局状态、命令路由 | React, Office.js |
| `Navigation & Layout` | 频道切换（概览、表格、图像、段落、AI 痕迹、设置），展示整体状态 | Fluent UI, Zustand store |
| `Workflow Orchestrator` | 将扫描/预览/应用阶段抽象为状态机，调度各 Formatter | CommandBus, Rule Engine |
| `DocumentIntakeService` | 抽取 Word 文档结构，构造 `DocSnapshot` 中间模型 | Word.run, Range/Body/Table API |
| `Rule Engine` | 按类别执行检测规则输出 `Finding` | Rule Registry, Rule Context |
| `Formatter Suite` | 对应交叉引用、表格、图像、段落、AI 清理等的执行器 | BatchWordOperation, SnapshotSvc |
| `Snapshot & Undo Manager` | 包裹 Word.undoRecord、生成范围级备份 | Word JS 1.5 | 
| `Template/Profile Store` | 读写格式模板，管理用户配置 | OfficeRuntime.storage, JSON schema |
| `Diagnostics & Reporting` | 收集操作日志，支持导出 | Telemetry Adapter |

## 2. 数据模型
```ts
// 文档快照（前端内存）
interface DocSnapshot {
  id: string;
  metadata: { title: string; author?: string; wordCount: number; language: string };
  paragraphs: ParagraphNode[];
  tables: TableNode[];
  images: ImageNode[];
  fields: FieldNode[]; // 包括交叉引用、SEQ、TOC 等
}

interface FormattingRule {
  id: string;
  category: "reference" | "table" | "image" | "text" | "ai";
  severity: "info" | "warning" | "error";
  appliesTo(snapshot: DocSnapshot): Promise<Finding[]>;
  apply?(selection: SelectionDescriptor, options: RuleOptions): Promise<ChangeLogEntry[]>;
}

interface Finding {
  id: string;
  ruleId: string;
  target: SelectionDescriptor; // Word Range handle 或自定义引用
  summary: string;
  fixStrategy: { type: "auto" | "guided"; preview?: PreviewDiff };
}
```

## 3. 关键服务设计
### 3.1 Workflow Orchestrator
- **状态机**：`Idle → Scanning → Review → Applying → Success/Failure`，每个阶段触发 React store 更新。
- **命令管道**：使用 CommandBus（基于 RxJS Subject）串联：
  1. `ScanDocumentCommand` → `DocumentIntakeService.capture()` → `RuleEngine.evaluate()` → `FindingStore`。
  2. `ApplyFixesCommand`（带选中项）→ `FormatterSuite.execute()` → `ChangeLogStore`。
- **并发**：同一时间只允许一个 Word.run；Orchestrator 将命令排队并暴露进度条。

### 3.2 DocumentIntakeService
- **方法**：`capture(scope: SelectionScope): Promise<DocSnapshot>`。
- **实现**：
  - 通过 `context.document.body.getRange()`、`context.document.body.tables` 等 API 收集原始对象。
  - 使用 `load("values, style, font, alignment")` 预加载所需属性，减少 roundtrip。
  - 将对象映射为轻量 DTO（避免直接持有 Proxy 对象）。
  - 支持 `scope = selection | wholeDocument | customRange`。

### 3.3 Rule Engine
- **Registry**：`rules/index.ts` 动态导入，每条规则实现 `appliesTo`、`apply`（可选）
- **执行策略**：
  - 先按类别、优先级排序；
  - 对耗时操作（如搜索 AI 词）采用批处理 + 正则词典缓存；
  - 支持“仅检测/不自动修复”的规则。
- **示例规则**：
  - `REF_MISSING_TARGET`: 检查 Field.code 中的 `\* MERGEFORMAT` 是否关联对象仍存在。
  - `TABLE_HEADER_INCONSISTENT`: 比较表头字体、背景、对齐是否符合模板。
  - `AI_PHRASE_DETECTION`: 使用词典 + 模糊匹配识别 AI 常见句式。

### 3.4 Formatter Suite
| Formatter | 输入 | 输出 | 说明 |
| --- | --- | --- | --- |
| `ReferenceFormatter` | `Finding` 列表 | `ChangeLog` | 调用 `context.document.fields.getById(id).update()` 刷新域；对于纯文本，插入 `InsertCrossReference` 序列 |
| `TableFormatter` | TableNode, Template | ChangeLog | 统一字体、边框、列宽（根据 content width 算法），为缺失表名插入 caption |
| `ImageFormatter` | ImageNode, Template | ChangeLog | 调整尺寸、环绕方式、添加图名+交叉引用 |
| `DocumentFormatter` | ParagraphNode[], FormatProfile | ChangeLog | 应用样式（Heading n、Body Text），设置段前/段后、首行缩进 |
| `AiTraceCleaner` | ParagraphNode[], Settings | ChangeLog | 匹配关键短语 -> 替换/删除；清理文档属性/批注 |

### 3.5 Snapshot & Undo
- **轻量快照**：对即将修改的 Range 执行 `const backup = range.getText();`，必要时 `range.getHtml()`。
- **Word Undo**：使用 `context.document.application.createDocumentTaskPaneTask("HSWordFlow", async (context) => { ... })` 或 `context.document.application.createDocumentTaskAsync`（若版本支持）。
- **ChangeLog**：记录 `before/after` 摘要，供 UI 展示与导出。

## 4. 典型时序
### 4.1 批量格式化表格
1. 用户在 UI 中选择“表格”页签并点击“扫描”。
2. Orchestrator 发送 `ScanDocumentCommand`（scope=Tables）。
3. IntakeService 获取 `context.document.body.tables`，生成 `TableNode[]`。
4. TableRuleSet 运行：检测缺失表头、列宽不符、边框混乱 → 输出 `Findings`。
5. 用户勾选“全部修复” → Orchestrator 封装 `ApplyFixesCommand`。
6. `TableFormatter`：
   - `Word.run` 中包裹 `Word.undoRecord({ description: "HSWordFlow - Table" })`。
   - 设置样式：`table.style = profile.tableStyleId;`
   - 遍历列计算宽度：根据 `pageWidth - margins` 分配百分比。
   - 若缺标题：在表前插入 `Caption` 内容控制，写入编号。
7. Formatter 返回 `ChangeLog`，UI 更新为“成功”状态。

### 4.2 去除 AI 痕迹
1. 用户进入“AI 审查”页签，选择“快扫 + 自动处理自信度>0.8”。
2. Rule Engine 加载本地 `ai-phrases.json`，遍历 paragraphs，生成 `Finding`（含置信度）。
3. 对于自动项，`AiTraceCleaner` 在 `Word.run` 中逐条搜索范围，替换为建议文本或删除。
4. 完成后生成报告：
   ```json
   {
     "category": "ai_trace",
     "total": 12,
     "autoFixed": 9,
     "manualReview": 3
   }
   ```
5. UI 可导出 Markdown/JSON 并提示用户复核手动项。

## 5. 配置与模板
- **格式方案文件**：`*.hsflow.json`
```json
{
  "id": "corp-default",
  "name": "公司标准 v1",
  "paragraph": { "font": "Songti SC", "size": 12, "spacingBefore": 0, "spacingAfter": 0, "lineSpacing": 1.5 },
  "table": { "style": "Table Professional", "headerFont": { "name": "Hei", "bold": true }, "border": "All", "width": "auto" },
  "image": { "maxWidthCm": 15, "wrap": "TopAndBottom", "captionTemplate": "图 {chapter}-{index}" },
  "reference": { "prefix": "图", "numbering": "chapter-index" }
}
```
- 通过 TemplateStore 读写，支持导入/导出与远程同步。

## 6. 错误与日志
- 所有 Formatter 内部捕获异常 → 通过 `DiagnosticsService.publish({ level, message, context })` 抛给 UI。
- UI 显示 toast + 允许用户下载日志（包含 `ChangeLog`, `Findings`, `stack`）。

## 7. 测试策略
- **单元测试**：Rule Engine、格式化算法使用 Jest + jsdom。
- **集成测试**：利用 Office Add-in Test Framework（oatf）模拟 Word 文档，验证批量操作。
- **场景脚本**：录制 E2E 步骤（加载 → 扫描 → 应用），确保核心流链路稳定。

## 8. 未来扩展
- 插件化 Rule/Formatter（可远程下发）。
- CLI/批处理：通过 `Office Scripts + Power Automate` 调用 HSWordFlow API，对多文档应用统一格式。
- AI 助手：在 Rule Engine 之后引入 LLM 进行“格式建议”或“语言润色”但由用户确认。
