import * as React from "react";
import {
  Accordion,
  AccordionHeader,
  AccordionItem,
  AccordionPanel,
  Badge,
  Button,
  Input,
  Text,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import { deleteMessage, updateMessage, type Confidence, type Tier, type TrackedEvent, type TrackedMessage } from "../../shared/api";
import type { TrackerSettings } from "../../shared/config";
import { reportPaneError } from "../../shared/report";

export const useCommonStyles = makeStyles({
  col: { display: "flex", flexDirection: "column", gap: "12px" },
  row: { display: "flex", alignItems: "center", gap: "8px", flexWrap: "wrap" },
  spread: { display: "flex", alignItems: "center", justifyContent: "space-between", gap: "8px", flexWrap: "wrap" },
  header: { display: "flex", flexDirection: "column", alignItems: "flex-start", gap: "2px", minWidth: 0, padding: "4px 0" },
  subject: { fontWeight: tokens.fontWeightSemibold, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", maxWidth: "100%" },
  meta: { color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200 },
  badges: { display: "flex", gap: "4px", flexWrap: "wrap", marginTop: "2px" },
  event: { borderTop: `1px solid ${tokens.colorNeutralStroke2}`, padding: "6px 0", fontSize: tokens.fontSizeBase200 },
  muted: { color: tokens.colorNeutralForeground3, wordBreak: "break-all" },
  section: { fontWeight: tokens.fontWeightSemibold, fontSize: tokens.fontSizeBase300, margin: "8px 0 0" },
  card: {
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    borderRadius: tokens.borderRadiusMedium,
    padding: "8px 10px",
    backgroundColor: tokens.colorNeutralBackground1,
  },
});

export const fmt = (t: number) => new Date(t).toLocaleString(undefined, { dateStyle: "medium", timeStyle: "short" });

export function relTime(t: number, now = Date.now()): string {
  const m = Math.round((now - t) / 60000);
  if (m < 1) return "just now";
  if (m < 60) return `${m} min ago`;
  const h = Math.round(m / 60);
  if (h < 48) return `${h} h ago`;
  return `${Math.round(h / 24)} days ago`;
}

const REASONS: Record<string, string> = {
  apple_mpp: "Apple Mail privacy: Apple downloads images whether or not the email is read",
  google_image_proxy: "Opened in Gmail (Google hides the reader's location)",
  yahoo_image_proxy: "Opened in Yahoo Mail (location hidden)",
  google_network: "Gmail scanning the email on delivery",
  too_soon_after_send: "Within 10 seconds of sending (delivery scan)",
  bot_user_agent: "Bot or automated tool",
  empty_user_agent: "No client information (automated)",
};
export const reasonLabel = (r: string | null) =>
  !r ? "" : REASONS[r] ?? (r.startsWith("security_scanner:") ? `Security scanner (${r.split(":")[1].replace(/_/g, " ")})` : r);

/** Older backends don't send `confidence`; derive it from the classification. */
export const confidenceOf = (e: TrackedEvent): Confidence =>
  e.confidence ?? (e.classification === "human" ? "high" : e.classification === "uncertain" ? "low" : "none");

const CONF: Record<Confidence, { label: string; color: "success" | "brand" | "informative" | "warning" }> = {
  high: { label: "Human · high confidence", color: "success" },
  medium: { label: "Human · medium confidence", color: "brand" },
  low: { label: "Uncertain · low confidence", color: "informative" },
  none: { label: "Automated", color: "warning" },
};

export function ConfidenceBadge({ confidence }: { confidence: Confidence }) {
  const c = CONF[confidence];
  return (
    <Badge size="small" appearance="tint" color={c.color}>
      {c.label}
    </Badge>
  );
}

export function StatusBadge({ m }: { m: TrackedMessage }) {
  switch (m.status) {
    case "clicked":
      return <Badge color="success">Clicked</Badge>;
    case "opened":
      return <Badge color="brand">{m.confidence === "medium" ? "Opened (medium confidence)" : "Opened"}</Badge>;
    case "possibly_opened":
      return <Badge color="informative" appearance="tint">Possibly opened</Badge>;
    case "automated_only":
      return <Badge color="warning" appearance="tint">Automated only</Badge>;
    default:
      return <Badge color="informative" appearance="outline">Not opened</Badge>;
  }
}

const TIERS: Record<Tier, { label: string; color: "danger" | "warning" | "informative" }> = {
  hot: { label: "Hot", color: "danger" },
  warm: { label: "Warm", color: "warning" },
  cold: { label: "Cold", color: "informative" },
  none: { label: "No activity", color: "informative" },
};
export function TierBadge({ tier }: { tier: Tier }) {
  const t = TIERS[tier];
  return (
    <Badge size="small" appearance={tier === "none" ? "outline" : "filled"} color={t.color}>
      {t.label}
    </Badge>
  );
}

function EventRow({ e, kind }: { e: TrackedEvent; kind: "Open" | "Click" }) {
  const styles = useCommonStyles();
  return (
    <div className={styles.event}>
      <div className={styles.row}>
        <ConfidenceBadge confidence={confidenceOf(e)} />
        <span>
          {kind} · {fmt(e.at)}
        </span>
      </div>
      {e.reason && <div className={styles.muted}>{reasonLabel(e.reason)}</div>}
      {e.url && <div className={styles.muted}>{e.url}</div>}
      <div className={styles.muted}>{[e.country, e.network, e.ip].filter(Boolean).join(" · ")}</div>
    </div>
  );
}

export function MessageBadges({ m }: { m: TrackedMessage }) {
  const styles = useCommonStyles();
  const uncertain = m.summary.uncertainOpens ?? 0;
  return (
    <div className={styles.badges}>
      <StatusBadge m={m} />
      {m.tag && (
        <Badge appearance="outline" size="small" color="brand">
          {m.tag}
        </Badge>
      )}
      {m.source === "individual" && (
        <Badge appearance="outline" size="small">
          Individual
        </Badge>
      )}
      {m.summary.humanOpens > 0 && (
        <Badge appearance="outline" size="small">
          {m.summary.humanOpens} open{m.summary.humanOpens > 1 ? "s" : ""}
        </Badge>
      )}
      {uncertain > 0 && (
        <Badge appearance="outline" size="small" color="informative">
          {uncertain} uncertain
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
  );
}

/** Full detail of one tracked email: summary lines, every open and click, and actions. */
export function MessageDetails({
  m,
  settings,
  onChanged,
}: {
  m: TrackedMessage;
  settings?: TrackerSettings;
  onChanged?: () => void;
}) {
  const styles = useCommonStyles();
  const [tag, setTag] = React.useState(m.tag ?? "");
  const [busy, setBusy] = React.useState(false);
  const [confirmDelete, setConfirmDelete] = React.useState(false);
  const run = async (fn: () => Promise<unknown>) => {
    setBusy(true);
    try {
      await fn();
      onChanged?.();
    } finally {
      setBusy(false);
    }
  };
  return (
    <div>
      {m.summary.firstHumanOpenAt && (
        <Text size={200} block>
          First opened {fmt(m.summary.firstHumanOpenAt)}
          {m.summary.lastHumanOpenAt && m.summary.lastHumanOpenAt !== m.summary.firstHumanOpenAt ? ` · last ${relTime(m.summary.lastHumanOpenAt)}` : ""}
        </Text>
      )}
      {m.status === "possibly_opened" && (
        <Text size={200} block className={styles.muted}>
          Apple Mail downloaded the images. That happens automatically, so it doesn't prove the email was read.
        </Text>
      )}
      {m.recipients.length > 1 && (m.summary.humanOpens > 0 || m.summary.humanClicks > 0) && (
        <Text size={200} block className={styles.muted}>
          Sent to {m.recipients.length} people with one shared pixel: someone opened it, but not known who. Use “Send individually” to
          track each person.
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
      {settings && onChanged && (
        <div className={styles.row} style={{ marginTop: 8 }}>
          <Input size="small" placeholder="Deal / tag" value={tag} onChange={(_, d) => setTag(d.value)} style={{ flex: "1 1 120px", minWidth: 0 }} />
          <Button size="small" disabled={busy || tag.trim() === (m.tag ?? "")} onClick={() => run(() => updateMessage(settings, m.id, { tag: tag.trim() || null }))}>
            Save tag
          </Button>
          {confirmDelete ? (
            <Button size="small" appearance="primary" disabled={busy} onClick={() => run(() => deleteMessage(settings, m.id))}>
              Confirm delete
            </Button>
          ) : (
            <Button size="small" appearance="subtle" disabled={busy} onClick={() => setConfirmDelete(true)}>
              Delete
            </Button>
          )}
        </div>
      )}
    </div>
  );
}

export function MessageList({
  messages,
  settings,
  onChanged,
  defaultOpen,
}: {
  messages: TrackedMessage[];
  settings?: TrackerSettings;
  onChanged?: () => void;
  defaultOpen?: string[];
}) {
  const styles = useCommonStyles();
  if (!messages.length) return null;
  return (
    <Accordion collapsible multiple defaultOpenItems={defaultOpen}>
      {messages.map((m) => (
        <AccordionItem key={m.id} value={m.id}>
          <AccordionHeader>
            <div className={styles.header}>
              <span className={styles.subject}>{m.subject || "(no subject)"}</span>
              <span className={styles.meta}>
                {m.recipients.slice(0, 2).join(", ")}
                {m.recipients.length > 2 ? ` +${m.recipients.length - 2}` : ""} · {fmt(m.sentAt)}
              </span>
              <MessageBadges m={m} />
            </div>
          </AccordionHeader>
          <AccordionPanel>
            <MessageDetails m={m} settings={settings} onChanged={onChanged} />
          </AccordionPanel>
        </AccordionItem>
      ))}
    </Accordion>
  );
}

/** Loads data, exposes loading/error state and a reload function. */
export function useLoad<T>(fn: () => Promise<T>, deps: React.DependencyList, refreshMs = 0) {
  const [data, setData] = React.useState<T | null>(null);
  const [error, setError] = React.useState<string | null>(null);
  const [loading, setLoading] = React.useState(false);
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const load = React.useCallback(async () => {
    setLoading(true);
    setError(null);
    try {
      setData(await fn());
    } catch (e) {
      reportPaneError("load", e);
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setLoading(false);
    }
  }, deps);
  React.useEffect(() => {
    load();
    if (!refreshMs) return undefined;
    const t = setInterval(load, refreshMs);
    return () => clearInterval(t);
  }, [load, refreshMs]);
  return { data, error, loading, reload: load };
}
