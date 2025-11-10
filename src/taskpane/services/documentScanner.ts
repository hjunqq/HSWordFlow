import { DocumentScannerResult, Finding, ScanSummary } from "../types";

const MOCK_RESULT: DocumentScannerResult = {
  summary: {
    tableCount: 2,
    imageCount: 3,
    referenceCount: 1,
  },
  findings: [
    {
      id: "table-1",
      category: "table",
      severity: "warning",
      title: "表格缺少标题",
      description: "第 1 个表格上方未检测到表名或 caption。",
      targetLabel: "表格 1",
      suggestion: "插入“表 1-1 某某”并应用标准样式。",
    },
    {
      id: "image-1",
      category: "image",
      severity: "info",
      title: "图片宽度偏大",
      description: "图片 2 的宽度超过推荐值，可能导致排版混乱。",
      targetLabel: "图片 2",
      suggestion: "设置最大宽度 15cm，并统一环绕方式。",
    },
    {
      id: "reference-1",
      category: "reference",
      severity: "info",
      title: "未检测到交叉引用",
      description: "文档包含图表，但尚未使用 REF/SEQ 域，难以保持编号一致。",
      targetLabel: "整篇文档",
      suggestion: "使用“插入 → 交叉引用”生成引用，并通过 HSWordFlow 统一更新。",
    },
  ],
  hints: [
    "当前环境非 Word，因此展示示例扫描结果。",
    "在 Word 中重新扫描即可获取真实统计和问题列表。",
  ],
};

const MAX_IMAGE_WIDTH_PT = 15 * 28.35;

const toCm = (valueInPoints: number) => Number((valueInPoints / 28.35).toFixed(1));

export async function runQuickScan(): Promise<DocumentScannerResult> {
  const isWordHost = Office.context?.host?.toLowerCase?.() === "word" && typeof Word !== "undefined";
  if (!isWordHost) {
    return MOCK_RESULT;
  }

  try {
    return await Word.run(async (context) => {
      const tables = context.document.body.tables;
      tables.load("items/id,items/style");

      const inlinePictures = context.document.body.inlinePictures;
      inlinePictures.load("items/id,items/width,items/height");

      const fields = context.document.body.fields;
      fields.load("items/type");

      await context.sync();

      const summary: ScanSummary = {
        tableCount: tables.items.length,
        imageCount: inlinePictures.items.length,
        referenceCount: fields.items.length,
      };

      const findings: Finding[] = [];
      const hints: string[] = [];

      tables.items.forEach((table, index) => {
        if (!table.style || table.style === "Table Grid") {
          findings.push({
            id: table.id ?? `table-${index}`,
            category: "table",
            severity: "warning",
            title: "表格样式待规范",
            description: `第 ${index + 1} 个表格仍为默认样式，建议应用模板中的表头/边框设置。`,
            targetLabel: `表格 ${index + 1}`,
            suggestion: "应用 HSWordFlow 表格模板或自定义样式。",
          });
        }
      });

      inlinePictures.items.forEach((picture, index) => {
        if (picture.width > MAX_IMAGE_WIDTH_PT) {
          findings.push({
            id: picture.id ?? `image-${index}`,
            category: "image",
            severity: "info",
            title: "图片宽度偏大",
            description: `图片 ${index + 1} 的宽度为 ${toCm(picture.width)}cm，超出建议范围。`,
            targetLabel: `图片 ${index + 1}`,
            suggestion: "设置最大宽度 15cm 并保持等比例缩放。",
          });
        }
      });

      if (summary.referenceCount === 0 && (summary.tableCount > 0 || summary.imageCount > 0)) {
        findings.push({
          id: "reference-advice",
          category: "reference",
          severity: "info",
          title: "未检测到交叉引用",
          description: "检测到图表元素，但未发现 REF/SEQ 域，可能无法保持编号一致。",
          targetLabel: "整篇文档",
          suggestion: "通过“引用 → 交叉引用”或 HSWordFlow 的 Caption 功能生成编号。",
        });
      }

      if (findings.length === 0) {
        hints.push("暂未发现需要处理的问题，建议继续完善模板或针对单项执行扫描。");
      }

      return {
        summary,
        findings,
        hints,
      };
    });
  } catch (error) {
    console.error("[HSWordFlow] 扫描失败", error);
    throw error;
  }
}
