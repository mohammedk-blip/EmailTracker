import * as React from "react";
import {
  Accordion,
  AccordionHeader,
  AccordionItem,
  AccordionPanel,
  Button,
  Input,
  Text,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import { deleteMessage, updateMessage, type Confidence, type Tier, type TrackedEvent, type TrackedMessage } from "../../shared/api";
import type { TrackerSettings } from "../../shared/config";
import { reportPaneError } from "../../shared/report";
import { Info, Pill, type PillTone } from "./ui";

export const useCommonStyles = makeStyles({
  col: { display: "flex", flexDirection: "column", gap: "12px" },
  row: { display: "flex", alignItems: "center", gap: "8px", flexWrap: "wrap" },
  spread: { display: "flex", alignItems: "center", justifyContent: "space-between", gap: "8px", flexWrap: "wrap" },
  header: { display: "flex", flexDirection: "column", alignItems: "flex-start", gap: "2px", minWidth: 0, padding: "4px 0" },
  subject: { fontWeight: tokens.fontWeightSemibold, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", maxWidth: "100%" },
  meta: { color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200 },
  badges: { display: "flex", gap: "4px", flexWrap: "wrap", marginTop: "2px" },
  event: { borderTop: `1px solid ${tokens.colorNeutralStroke2}`, padding: "6px 0", fontSize: tokens.fontSizeBase200 },
  muted: { color: tokens.colorNeutralForeground3, overflowWrap: "anywhere" },
  section: { fontWeight: tokens.fontWeightSemibold, fontSize: tokens.fontSizeBase300, margin: "8px 0 0" },
  card: {
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    borderRadius: tokens.borderRadiusLarge,
    padding: "10px 12px",
    backgroundColor: tokens.colorNeutralBackground1,
    boxShadow: tokens.shadow2,
  },
  /** One email in a list: a card of its own, so the list reads as separate items. */
  item: {
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    borderRadius: tokens.borderRadiusLarge,
    backgroundColor: tokens.colorNeutralBackground1,
    marginBottom: "8px",
    overflow: "hidden",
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

const CONF: Record<Confidence, { label: string; tone: PillTone; tip: string }> = {
  high: {
    label: "Human · high confidence",
    tone: "solid",
    tip: "A normal mail app or browser on a normal network, more than 10 seconds after sending. Very likely a real person.",
  },
  medium: {
    label: "Human · medium confidence",
    tone: "steel",
    tip: "Opened in Gmail or Yahoo Mail. They fetch images through their own servers when the email is opened, so this is almost certainly a real open, but the reader's device and location are hidden.",
  },
  low: {
    label: "Uncertain · low confidence",
    tone: "soft",
    tip: "Apple Mail privacy protection downloads images whether or not the email is read, so this cannot prove a read.",
  },
  none: {
    label: "Automated",
    tone: "warn",
    tip: "A security scanner, a mail server or a bot loaded this, not a person. Most emails are scanned automatically on delivery.",
  },
};

export function ConfidenceBadge({ confidence }: { confidence: Confidence }) {
  const c = CONF[confidence];
  return (
    <Pill tone={c.tone} tip={c.tip}>
      {c.label}
    </Pill>
  );
}

const STATUS_TIPS = {
  clicked: "The recipient clicked a link in this email. This is the strongest sign of interest.",
  opened: "A person opened this email: their mail app loaded the invisible tracking image.",
  openedMedium:
    "Opened in Gmail or Yahoo Mail. Almost certainly a real open, but their servers hide the reader's device and location, so confidence is medium.",
  possibly: "Apple Mail downloaded the images. It does that automatically, so the email may or may not have been read.",
  automated: "Only scanners or mail servers have loaded this email so far, not a person. Nearly every email is scanned on delivery.",
  notOpened:
    "No image load seen yet. Either it has not been opened, or it was opened with images switched off, so this does not prove it is unread. A link click is the stronger signal.",
};

export function StatusBadge({ m }: { m: TrackedMessage }) {
  switch (m.status) {
    case "clicked":
      return <Pill tone="solid" tip={STATUS_TIPS.clicked}>Clicked</Pill>;
    case "opened":
      return m.confidence === "medium" ? (
        <Pill tone="steel" tip={STATUS_TIPS.openedMedium}>Opened (medium confidence)</Pill>
      ) : (
        <Pill tone="steel" tip={STATUS_TIPS.opened}>Opened</Pill>
      );
    case "possibly_opened":
      return <Pill tone="soft" tip={STATUS_TIPS.possibly}>Possibly opened</Pill>;
    case "automated_only":
      return <Pill tone="warn" tip={STATUS_TIPS.automated}>Automated only</Pill>;
    default:
      // An email sent without a tracking image (some Claude sends): "not opened" would be a guess.
      return m.opensTracked === false ? (
        <Pill tone="outline" tip="No link in this email has been clicked yet. This email was sent without a tracking image, so opens can't be detected.">
          No clicks yet
        </Pill>
      ) : (
        <Pill tone="outline" tip={STATUS_TIPS.notOpened}>Not opened</Pill>
      );
  }
}

const TIERS: Record<Tier, { label: string; tone: PillTone; tip: string }> = {
  hot: { label: "Hot", tone: "solid", tip: "Score of 30 or more: opened several times or clicked, and recently. Follow up with this person first." },
  warm: { label: "Warm", tone: "steel", tip: "Score of 10 to 29: some real engagement, such as an open or two." },
  cold: { label: "Cold", tone: "soft", tip: "Score above 0 but under 10: a little activity, or activity that was a while ago." },
  none: { label: "No activity", tone: "outline", tip: "Nothing from a person yet: no opens and no clicks." },
};
export function TierBadge({ tier }: { tier: Tier }) {
  const t = TIERS[tier];
  return (
    <Pill tone={t.tone} tip={t.tip}>
      {t.label}
    </Pill>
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
        <Pill tone="outline" tip="The deal this email belongs to. The Deals tab groups emails by deal and ranks the recipients.">
          {m.tag}
        </Pill>
      )}
      {m.source === "claude" &&
        (m.opensTracked === false ? (
          <Pill tone="outline" tip="Claude sent this email for you through the Email Tracker connector, without a tracking image: link clicks are tracked, opens are not.">
            Sent by Claude · clicks only
          </Pill>
        ) : (
          <Pill tone="outline" tip="Claude sent this email for you through the Email Tracker connector. Clicks and opens are tracked, unless the mail tool Claude used removed the tracking image.">
            Sent by Claude
          </Pill>
        ))}
      {m.source === "individual" && (
        <Pill tone="outline" tip="Sent with “Send individually”: this copy went to one person only, so its opens and clicks are known to be theirs.">
          Individual
        </Pill>
      )}
      {m.summary.humanOpens > 0 && (
        <Pill tone="outline" tip="How many times a person opened it. Your own opens are not counted.">
          {m.summary.humanOpens} open{m.summary.humanOpens > 1 ? "s" : ""}
        </Pill>
      )}
      {uncertain > 0 && (
        <Pill tone="outline" tip="Image loads by Apple Mail privacy protection, which happen whether or not the email is read.">
          {uncertain} uncertain
        </Pill>
      )}
      {m.summary.automatedOpens > 0 && (
        <Pill tone="outline" tip="Image loads by scanners or mail servers, not by a person. These never count as opens.">
          {m.summary.automatedOpens} automated
        </Pill>
      )}
      {m.summary.humanClicks > 0 && (
        <Pill tone="outline" tip="How many times a person clicked a tracked link in this email.">
          {m.summary.humanClicks} click{m.summary.humanClicks > 1 ? "s" : ""}
        </Pill>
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
          <Info tip="Outlook on a phone does not tell the add-in when you press Send, so the time shown is when you last changed the recipients. The subject may be missing for the same reason." />
        </Text>
      )}
      {m.summary.ignoredSenderOpens > 0 && (
        <Text size={200} block className={styles.muted}>
          {m.summary.ignoredSenderOpens} {m.summary.ignoredSenderOpens === 1 ? "open" : "opens"} from your own devices ignored.
          <Info tip="When you look at your own sent email, it loads the tracking image too. Anything from your own network or devices is left out, so it does not look like the recipient opened it." />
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
  action,
}: {
  messages: TrackedMessage[];
  settings?: TrackerSettings;
  onChanged?: () => void;
  defaultOpen?: string[];
  /** An extra control shown beside each email (outside the expandable header). */
  action?: (m: TrackedMessage) => React.ReactNode;
}) {
  const styles = useCommonStyles();
  if (!messages.length) return null;
  return (
    <Accordion collapsible multiple defaultOpenItems={defaultOpen}>
      {messages.map((m) => (
        <AccordionItem key={m.id} value={m.id} className={styles.item}>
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
            {action && <div className={styles.row} style={{ marginBottom: 6 }}>{action(m)}</div>}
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
