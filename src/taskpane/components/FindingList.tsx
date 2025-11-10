import * as React from "react";
import { Badge, Body1, Caption1, Card, CardHeader, Divider, Subtitle2, tokens } from "@fluentui/react-components";
import { Finding } from "../types";

interface FindingListProps {
  findings: Finding[];
}

const severityColorMap: Record<Finding["severity"], string> = {
  info: tokens.colorStatusInformationForeground1,
  warning: tokens.colorStatusWarningForeground1,
  error: tokens.colorStatusDangerForeground1,
};

const categoryLabelMap: Record<Finding["category"], string> = {
  table: "表格",
  image: "图片",
  reference: "交叉引用",
  document: "文档",
  ai: "AI",
};

const FindingList: React.FC<FindingListProps> = ({ findings }) => {
  if (findings.length === 0) {
    return (
      <Card>
        <CardHeader header={<Subtitle2>暂未发现需要处理的问题</Subtitle2>} description={<Caption1>可以调整规则或切换到其他分类继续检查。</Caption1>} />
      </Card>
    );
  }

  return (
    <div role="list" aria-label="扫描发现">
      {findings.map((finding, index) => (
        <Card key={finding.id} appearance="outline">
          <CardHeader
            header={
              <Subtitle2>
                {index + 1}. {finding.title}
              </Subtitle2>
            }
            description={<Caption1>{categoryLabelMap[finding.category]} · {finding.targetLabel}</Caption1>}
            action={
              <Badge color="brand" style={{ color: severityColorMap[finding.severity] }}>
                {finding.severity.toUpperCase()}
              </Badge>
            }
          />
          <Body1>{finding.description}</Body1>
          {finding.suggestion ? (
            <>
              <Divider appearance="subtle" />
              <Caption1>建议：{finding.suggestion}</Caption1>
            </>
          ) : null}
        </Card>
      ))}
    </div>
  );
};

export default FindingList;
