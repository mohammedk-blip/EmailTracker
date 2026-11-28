import * as React from "react";
import {
  Accordion,
  AccordionHeader,
  AccordionItem,
  AccordionPanel,
  Badge,
  Button,
  Checkbox,
  MessageBar,
  MessageBarBody,
  Spinner,
  Text,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import { listMessages, type TrackedEvent, type TrackedMessage } from "../../shared/api";
import type { TrackerSettings } from "../../shared/config";
import { senderEmail } from "../../shared/mailbox";

const useStyles = makeStyles({
  toolbar: { display: "flex", alignItems: "center", justifyContent: "space-between", gap: "8px", marginBottom: "8px" },
  header: { display: "flex", flexDirection: "column", alignItems: "flex-start", gap: "2px", minWidth: 0 },
  subject: { fontWeight: tokens.fontWeightSemibold, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", maxWidth: "100%" },
  meta: { color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200 },
  badges: { display: "flex", gap: "4px", flexWrap: "wrap", marginTop: "2px" },
  event: { borderTop: `1px solid ${tokens.colorNeutralStroke2}`, padding: "6px 0", fontSize: tokens.fontSizeBase200 },
  evRow: { display: "flex", gap: "6px", alignItems: "center", flexWrap: "wrap" },
  muted: { color: tokens.colorNeutralForeground3, wordBreak: "break-all" },
});

const fmt = (t: number) => new Date(t).toLocaleString(undefined, { dateStyle: "medium", timeStyle: "short" });

const REASONS: Record<string, string> = {
  apple_mpp: "Apple Mail Privacy Protection",
  google_image_proxy: "Google image proxy",
  google_network: "Google network (Gmail scan/prefetch)",
  yahoo_image_proxy: "Yahoo image proxy",
  too_soon_after_send: "within 10 s of sending",
  bot_user_agent: "bot / HTTP client",
  empty_user_agent: "no user agent",
};
const reasonLabel = (r: string | null) =>
  !r ? "" : REASONS[r] ?? (r.startsWith("security_scanner:") ? `security scanner (${r.split(":")[1]})` : r);

function StatusBadge({ m }: { m: TrackedMessage }) {
  switch (m.status) {
    case "clicked":
      return <Badge color="success">Clicked</Badge>;
    case "opened":
      return <Badge color="brand">Opened</Badge>;
    case "automated_only":
      return <Badge color="warning" appearance="tint">Likely automated only</Badge>;
    default:
      return <Badge color="subtle" appearance="outline">Not opened</Badge>;
  }
}

function EventRow({ e, kind }: { e: TrackedEvent; kind: "Open" | "Click" }) {
  const styles = useStyles();
  return (
    <div className={styles.event}>
      <div className={styles.evRow}>
        <Badge size="small" appearance="tint" color={e.classification === "human" ? "success" : "warning"}>
          {e.classification === "human" ? "Human" : "Likely automated"}
        </Badge>
        <span>
          {kind} · {fmt(e.at)}
        </span>
      </div>
      {e.reason && <div className={styles.muted}>Reason: {reasonLabel(e.reason)}</div>}
      {e.url && <div className={styles.muted}>{e.url}</div>}
      <div className={styles.muted}>
        {[e.country, e.network, e.ip].filter(Boolean).join(" · ")}
      </div>
    </div>
  );
}

const TrackedList: React.FC<{ settings: TrackerSettings }> = ({ settings }) => {
  const styles = useStyles();
  const [data, setData] = React.useState<TrackedMessage[] | null>(null);
  const [error, setError] = React.useState<string | null>(null);
  const [loading, setLoading] = React.useState(false);
  const me = React.useMemo(senderEmail, []);
  const [onlyMine, setOnlyMine] = React.useState(true);

  const load = React.useCallback(async () => {
    if (!settings.apiKey) return;
    setLoading(true);
    setError(null);
    try {
      const r = await listMessages(settings, { sender: onlyMine && me ? me : undefined, limit: 100 });
      setData(r.messages);
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setLoading(false);
    }
  }, [settings, onlyMine, me]);

  React.useEffect(() => {
    load();
    // Keep the list fresh while the pane is pinned or the dashboard is left open.
    const t = setInterval(load, 60_000);
    return () => clearInterval(t);
  }, [load]);

  if (!settings.apiKey)
    return (
      <MessageBar intent="warning">
        <MessageBarBody>Add your API key under Settings to see tracked emails.</MessageBarBody>
      </MessageBar>
    );

  return (
    <div>
      <div className={styles.toolbar}>
        {me ? (
          <Checkbox label="Only mine" checked={onlyMine} onChange={(_, d) => setOnlyMine(!!d.checked)} />
        ) : (
          <Text size={200}>All tracked emails · refreshes every minute</Text>
        )}
        <Button size="small" onClick={load} disabled={loading}>
          {loading ? <Spinner size="tiny" /> : "Refresh"}
        </Button>
      </div>
      {error && (
        <MessageBar intent="error">
          <MessageBarBody>{error}</MessageBarBody>
        </MessageBar>
      )}
      {data && data.length === 0 && <Text>No tracked emails yet.</Text>}
      {data && data.length > 0 && (
        <Accordion collapsible multiple>
          {data.map((m) => (
            <AccordionItem key={m.id} value={m.id}>
              <AccordionHeader>
                <div className={styles.header}>
                  <span className={styles.subject}>{m.subject || "(no subject)"}</span>
                  <span className={styles.meta}>
                    {m.recipients.slice(0, 2).join(", ")}
                    {m.recipients.length > 2 ? ` +${m.recipients.length - 2}` : ""} · {fmt(m.sentAt)}
                  </span>
                  <div className={styles.badges}>
                    <StatusBadge m={m} />
                    {m.summary.humanOpens > 0 && (
                      <Badge appearance="outline" size="small">
                        {m.summary.humanOpens} human open{m.summary.humanOpens > 1 ? "s" : ""}
                      </Badge>
                    )}
                    {m.summary.automatedOpens > 0 && (
                      <Badge appearance="outline" size="small" color="warning">
                        {m.summary.automatedOpens} automated
                      </Badge>
                    )}
                    {m.summary.humanClicks > 0 && (
                      <Badge appearance="outline" size="small" color="success">
                        {m.summary.humanClicks} click{m.summary.humanClicks > 1 ? "s" : ""}
                      </Badge>
                    )}
                  </div>
                </div>
              </AccordionHeader>
              <AccordionPanel>
                {m.summary.firstHumanOpenAt && (
                  <Text size={200} block>
                    First human open: {fmt(m.summary.firstHumanOpenAt)}
                  </Text>
                )}
                {m.source === "mobile-compose" && (
                  <Text size={200} block className={styles.muted}>
                    Sent from Outlook mobile: send time is estimated.
                  </Text>
                )}
                {m.summary.ignoredSenderOpens > 0 && (
                  <Text size={200} block className={styles.muted}>
                    {m.summary.ignoredSenderOpens} open(s) from your own devices ignored.
                  </Text>
                )}
                {m.opens.map((e, i) => (
                  <EventRow key={`o${i}`} e={e} kind="Open" />
                ))}
                {m.clicks.map((e, i) => (
                  <EventRow key={`c${i}`} e={e} kind="Click" />
                ))}
                {m.opens.length + m.clicks.length === 0 && <Text size={200}>No activity yet.</Text>}
              </AccordionPanel>
            </AccordionItem>
          ))}
        </Accordion>
      )}
    </div>
  );
};

export default TrackedList;
