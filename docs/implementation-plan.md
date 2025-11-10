# HSWordFlow 实施路线图

## 阶段划分
| 阶段 | 时间 | 目标 | 交付物 |
| --- | --- | --- | --- |
| P0 原型验证 | 第 1-2 周 | 完成加载项骨架、命令按钮、任务窗格基础 UI；实现表格/图像扫描示例规则 | 可运行 add-in，基础 Rule Engine，样例 Finding 面板 |
| P1 核心格式化 | 第 3-6 周 | 实现表格、图像、交叉引用、文档格式化四大 Formatter；支持模板配置与撤销 | Formatter 模块、TemplateStore、ChangeLog 视图 |
| P2 AI 痕迹 & 报告 | 第 7-8 周 | 接入 AI 语句检测、属性清理、批注处理；生成报告导出 | AiTraceCleaner、报告导出器 |
| P3 增强与硬化 | 第 9-10 周 | 性能调优、批量任务、Telemety、E2E 自动化测试 | 性能报告、自动化脚本、回归套件 |

## 关键里程碑
1. **M1：骨架可运行** — 完成 Word 加载、任务窗格、示例规则检测。
2. **M2：Formatter 全覆盖** — 主要格式化功能可从 UI 批量应用。
3. **M3：合规增强** — AI 痕迹、报告导出、日志完善。
4. **M4：发布候选** — 完成性能、测试、文档，准备集中部署。

## 核心任务分解
### A. 基础设施
- 搭建 Zustand store、CommandBus、RuleRegistry。
- 实现 DocSnapshot Builder & RangeAdapter。
- 建立模板文件 schema + 导入导出对话框。

### B. 功能模块
1. **交叉引用**：Field 解析、断链检测、自动刷新、文本转交叉引用向导。
2. **表格**：表头识别、列宽算法、默认样式应用、caption 自动编号。
3. **图像**：尺寸/环绕策略、对齐、图名+交叉引用插入、批量压缩（可选）。
4. **段落/文档**：格式方案应用、段间距/缩进、样式映射。
5. **AI 清理**：词典管理、匹配策略、文档属性/批注清除。
6. **报告**：Finding、ChangeLog、统计摘要导出为 Markdown/JSON。

### C. 质量保障
- 单元测试：Rule/Formatter 算法覆盖 ≥70%。
- 集成测试：office-addin-test 运行核心场景。
- 手动用例：针对大型文档、受保护段落、Track Changes 等编制 checklist。

## 资源需求
- 角色：前端/Office JS 工程师 2 名，视觉/交互 1 名，QA 1 名（可穿插）。
- 工具：M365 E5 租户、Word 桌面版（Edge WebView2）、Office Add-in Dev Kit、Test Framework。

## 风险缓解
| 风险 | 缓解措施 |
| --- | --- |
| Word.run 超时 | 分块处理、限制并发、加进度提示 |
| AI 检测误伤 | 规则分级 + 手动确认流程 |
| 模板差异 | 提供可视化对比 + 自定义 schema 校验 |
| 用户撤销需求 | 使用 undoRecord + ChangeLog，必要时提供“恢复原状”脚本 |

## 发布准备
- 完成 `manifest.xml` 自定义品牌与图标。
- 输出用户指南（使用流程、常见问题）。
- 准备集中部署包（manifest + 生产 CDN 地址）。
- 建立反馈渠道（日志收集、Issue 模板）。
