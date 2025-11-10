# HSWordFlow 程序架构

## 1. 架构概览
HSWordFlow 采用“任务窗格 + 命令扩展”形态，整体分为五层：
1. **体验层（Experience Layer）**：React + Fluent UI 组件，负责交互、可视化与操作编排。
2. **应用服务层（Application Services）**：命令路由、工作流编排、状态管理（React Query/Zustand）。
3. **格式化引擎层（Formatting Engine）**：一组独立的规则服务（表格、图像、文档、引用、AI 痕迹等）。
4. **Office 集成层（Office Integration）**：封装 Word JavaScript API，提供批处理、撤销、范围快照与宿主能力（OfficeRuntime.storage、Dialogs）。
5. **基础设施层（Infrastructure）**：配置存储、日志、遥测、规则模板仓库。

```
┌──────────────────────── Word 桌面宿主 ────────────────────────┐
│  Command Ribbon   Task Pane (React)   Office.js Runtime        │
└───────▲─────────────────────┬────────────────────────┬───────┘
        │                     │                        │
        │ UI intents          │ App Services           │ Word API / Storage
        ▼                     ▼                        ▼
┌────────────────────────────────────────────────────────────────┐
│ Experience Layer: Dashboards • Rule Wizards • Preview Panels    │
├────────────────────────────────────────────────────────────────┤
│ Application Services: CommandBus • Workflow Orchestrator        │
├───────────────┬──────────────┬──────────────┬──────────────┬────┤
│ Formatting Engine Modules: Reference | Table | Image | Text | AI │
├───────────────┴──────────────┴──────────────┴──────────────┴────┤
│ Office Integration: Range Adapter • Undo Manager • SnapshotSvc  │
├────────────────────────────────────────────────────────────────┤
│ Infrastructure: TemplateStore • ProfileStore • TelemetryAdapter │
└────────────────────────────────────────────────────────────────┘
```

## 2. 关键组件
| 组件 | 说明 | 关键技术 |
| --- | --- | --- |
| TaskPane Shell | 负责加载 React 根节点，初始化 Office.onReady、主题等 | React 18, Fluent UI |
| Command Palette | Ribbon 按钮映射至 `Office.addin.showAsTaskpane()`、Quick Actions | Office Add-in Commands |
| Workflow Orchestrator | 统一管理“扫描 → 预览 → 应用”流程，支持多步骤状态与撤销 | 自定义状态机 / RxJS |
| Rule Engine | 将格式化需求抽象为规则（RuleDescriptor），支持依赖、优先级和批处理 | TypeScript + Strategy/Chain 模式 |
| Snapshot & Undo Manager | 在执行批量操作前创建 `context.document.getSelection().getRange().duplicate()` 快照或 `Word.undoRecord` 包裹 | Word JS API 1.5+ |
| Template/Profile Store | 读写 JSON 模板；本地存储 + 可选云同步 | OfficeRuntime.storage, localStorage |
| Telemetry & Diagnostics | 记录每次操作耗时、失败栈、用户取消操作 | 可插拔 provider（console/file/custom endpoint） |

## 3. 数据流
1. 用户在 Task Pane 中选择“文档体检” → Orchestrator 发出 `ScanDocument` 命令。
2. DocumentIntakeService 通过 `Word.run` 拉取结构化数据（段落、表格、图像、域）并转换为中间模型 `DocSnapshot`。
3. Rule Engine 遍历规则集（如 TableRuleSet、CaptionRuleSet），生成 `Finding` 列表。
4. UI 展示问题列表，用户勾选 → Orchestrator 生成 `ApplyChanges` 任务，调用对应 Formatter（TableFormatter、ImageFormatter 等）。
5. Formatter 通过 `BatchWordOperation` 适配器合并多个范围操作，执行完毕后返回 `ChangeLog`，UI 更新并可导出报告。

## 4. 横切关注点
- **并发控制**：所有 `Word.run` 操作在 `OfficeExtension.config.saveInterval = 0` 环境下顺序执行；排队机制防止并发引起的 Rich API 限制。
- **撤销/回滚**：批量操作使用 `context.document.application.createDocumentTaskPaneTask` 或 `context.application.createDocumentTaskAsync` 包裹，以便 Word 提供一级撤销；对不支持撤销的操作，保存前后文本以便手动恢复。
- **可配置性**：规则、模板、AI 关键字通过 JSON 描述，加载后注入 Rule Engine；允许动态热更。
- **可观测性**：暴露 `DiagnosticEvent`（开始、成功、失败、取消）事件流，供调试或遥测使用。

## 5. 技术栈
- 前端：TypeScript 5.x, React 18, Fluent UI v9, Zustand/React Query。
- 构建：Webpack 5, Office Add-in Dev Kit。
- API：Word JavaScript API 1.5+（Body, Range, Table, ContentControl, Fields, Search APIs）。
- 数据：JSON 模板、OfficeRuntime.storage；可选与 OneDrive/SharePoint 同步接口。

## 6. 部署与运行
- 开发：`npm run start` → https://localhost:3000。
- 测试/预览：Office Add-in Dev Kit F5。
- 生产：上传 manifest 至 Microsoft 365 管理中心或企业集中部署；后端静态资源可托管在 Azure Static Web Apps / SharePoint。

## 7. 可扩展能力
- **规则插件化**：在 `rules/registry.ts` 中注册新规则，即可在 UI 中显示。
- **Automation Hooks**：提供 `Automation API` 供 CLI/脚本调用，实现“批处理多个文档”。
- **AI 集成预留**：UI 中保留“智能建议”区域，未来可接入自研模型或 Copilot 扩展。
