import * as React from "react";
import {
  Body1,
  Button,
  Caption1,
  Card,
  CardHeader,
  Divider,
  makeStyles,
  Spinner,
  Subtitle1,
  Subtitle2,
  tokens,
} from "@fluentui/react-components";
import { ArrowClockwise20Regular, Image20Regular, TableSimple20Regular, TextBulletList20Regular } from "@fluentui/react-icons";
import FindingList from "./FindingList";
import { runQuickScan } from "../services/documentScanner";
import { DocumentScannerResult } from "../types";
import useAppStore from "../store/appStore";

interface AppProps {
  title: string;
}

const useStyles = makeStyles({
  root: {
    minHeight: "100vh",
    padding: "24px",
    backgroundColor: tokens.colorNeutralBackground2,
    display: "flex",
    flexDirection: "column",
    gap: "16px",
  },
  headerBar: {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "center",
  },
  summaryGrid: {
    display: "grid",
    gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))",
    gap: "12px",
  },
  findingsSection: {
    display: "flex",
    flexDirection: "column",
    gap: "12px",
  },
  hintCard: {
    backgroundColor: tokens.colorNeutralBackground3,
  },
});

const App: React.FC<AppProps> = (props: AppProps) => {
  const styles = useStyles();
  const { scanStatus, summary, findings, hints, errorMessage, lastRun, startScan, completeScan, failScan } = useAppStore();

  const handleScan = React.useCallback(async () => {
    startScan();

    try {
      const result: DocumentScannerResult = await runQuickScan();
      completeScan(result);
    } catch (error) {
      console.error(error);
      failScan("扫描失败，请重试或检查文档权限。");
    }
  }, [startScan, completeScan, failScan]);

  React.useEffect(() => {
    handleScan();
  }, [handleScan]);

  return (
    <div className={styles.root}>
      <header className={styles.headerBar}>
        <div>
          <Subtitle1>{props.title}</Subtitle1>
          <Caption1>快速格式化与稽核工具</Caption1>
          {lastRun ? <Caption1>上次扫描：{lastRun}</Caption1> : null}
        </div>
        <Button appearance="primary" icon={<ArrowClockwise20Regular />} disabled={scanStatus === "scanning"} onClick={handleScan}>
          {scanStatus === "idle" ? "开始扫描" : "重新扫描"}
        </Button>
      </header>

      <section className={styles.summaryGrid} aria-label="文档摘要">
        <Card>
          <CardHeader
            header={<Subtitle2>表格</Subtitle2>}
            description={<Caption1>检测到的表格数量</Caption1>}
            action={<TableSimple20Regular />}
          />
          <Body1>{summary.tableCount}</Body1>
        </Card>
        <Card>
          <CardHeader
            header={<Subtitle2>图片</Subtitle2>}
            description={<Caption1>检测到的图像数量</Caption1>}
            action={<Image20Regular />}
          />
          <Body1>{summary.imageCount}</Body1>
        </Card>
        <Card>
          <CardHeader
            header={<Subtitle2>引用/域</Subtitle2>}
            description={<Caption1>交叉引用、SEQ 等</Caption1>}
            action={<TextBulletList20Regular />}
          />
          <Body1>{summary.referenceCount}</Body1>
        </Card>
      </section>

      <section className={styles.findingsSection}>
        <div>
          <Subtitle1>问题列表</Subtitle1>
          <Caption1>根据 P0 示例规则展示的检测结果</Caption1>
        </div>
        {scanStatus === "scanning" ? <Spinner label="正在扫描文档..." /> : <FindingList findings={findings} />}
        {errorMessage ? (
          <Card appearance="filled-alternative" className={styles.hintCard}>
            <Subtitle2>发生错误</Subtitle2>
            <Body1>{errorMessage}</Body1>
          </Card>
        ) : null}
        {hints.length > 0 ? (
          <Card appearance="subtle" className={styles.hintCard}>
            <Subtitle2>提示</Subtitle2>
            <Divider appearance="subtle" />
            {hints.map((hint) => (
              <Body1 key={hint}>- {hint}</Body1>
            ))}
          </Card>
        ) : null}
      </section>
    </div>
  );
};

export default App;
