import * as React from "react";
import { Button, MessageBar, MessageBarBody, Spinner, Text, makeStyles, tokens } from "@fluentui/react-components";
import { getDeal, listDeals, type RecipientEngagement } from "../../shared/api";
import type { TrackerSettings } from "../../shared/config";
import { fmt, MessageList, relTime, TierBadge, useCommonStyles, useLoad } from "./common";
import { Pill, SectionHeading } from "./ui";

const useStyles = makeStyles({
  deal: {
    display: "flex",
    flexDirection: "column",
    alignItems: "flex-start",
    gap: "2px",
    width: "100%",
    textAlign: "left",
    cursor: "pointer",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    borderRadius: tokens.borderRadiusMedium,
    padding: "8px 10px",
    backgroundColor: tokens.colorNeutralBackground1,
    color: tokens.colorNeutralForeground1,
    fontFamily: "inherit",
    ":hover": { backgroundColor: tokens.colorNeutralBackground1Hover },
  },
  recipient: { borderTop: `1px solid ${tokens.colorNeutralStroke2}`, padding: "6px 0" },
  email: { fontWeight: tokens.fontWeightSemibold, overflowWrap: "anywhere" },
});

function Recipient({ r }: { r: RecipientEngagement }) {
  const styles = useStyles();
  const common = useCommonStyles();
  const parts = [`${r.sent} sent`, `${r.opened} opened`];
  if (r.possiblyOpened) parts.push(`${r.possiblyOpened} possibly`);
  parts.push(`${r.clicked} clicked`);
  return (
    <div className={styles.recipient}>
      <div className={common.spread}>
        <span className={styles.email}>{r.email}</span>
        <span className={common.row}>
          <TierBadge tier={r.tier} />
          <Pill
            tone="outline"
            tip="Per email: first open 10, further opens 3 each (up to 3), first click 25, further clicks 5 each (up to 2). Recent activity counts more: full value in the last 2 days, less after a week or a month."
          >
            Score {r.score}
          </Pill>
        </span>
      </div>
      <div className={common.meta}>
        {parts.join(" · ")}
        {r.lastActivityAt ? ` · last activity ${relTime(r.lastActivityAt)}` : ""}
      </div>
      {!r.exact && r.score > 0 && (
        <div className={common.meta}>Shared: some emails went to several people, so this activity may be someone else's.</div>
      )}
    </div>
  );
}

function DealView({ settings, tag, onBack }: { settings: TrackerSettings; tag: string; onBack: () => void }) {
  const common = useCommonStyles();
  const { data, error, loading, reload } = useLoad(() => getDeal(settings, tag), [settings, tag], 60_000);
  return (
    <div className={common.col}>
      <div className={common.spread}>
        <Button size="small" onClick={onBack}>
          ← All deals
        </Button>
        <Button size="small" onClick={reload} disabled={loading}>
          {loading ? <Spinner size="tiny" /> : "Refresh"}
        </Button>
      </div>
      <Text weight="semibold" size={400}>
        {tag}
      </Text>
      {error && (
        <MessageBar intent="error">
          <MessageBarBody>{error}</MessageBarBody>
        </MessageBar>
      )}
      {data && (
        <>
          <Text size={200} className={common.meta}>
            {data.totals.messages} {data.totals.messages === 1 ? "email" : "emails"} · {data.totals.opened} opened · {data.totals.clicked} clicked
          </Text>
          <div>
            <SectionHeading tip="Who to follow up with first. It is a guide for prioritising, not a measurement.">Recipients by engagement</SectionHeading>
            <Text size={200} className={common.meta} block>
              Score combines opens, repeat opens, clicks and how recent they are. Hot ≥ 30, warm ≥ 10.
            </Text>
            {data.recipients.map((r) => (
              <Recipient key={r.email} r={r} />
            ))}
          </div>
          <div>
            <SectionHeading>Emails</SectionHeading>
            <MessageList messages={data.messages} settings={settings} onChanged={reload} />
          </div>
        </>
      )}
    </div>
  );
}

const DealsPanel: React.FC<{ settings: TrackerSettings }> = ({ settings }) => {
  const styles = useStyles();
  const common = useCommonStyles();
  const [open, setOpen] = React.useState<string | null>(null);
  const { data, error, loading } = useLoad(() => listDeals(settings), [settings, open]);
  if (open) return <DealView settings={settings} tag={open} onBack={() => setOpen(null)} />;
  return (
    <div className={common.col}>
      {loading && !data && <Spinner size="small" />}
      {error && (
        <MessageBar intent="error">
          <MessageBarBody>{error}</MessageBarBody>
        </MessageBar>
      )}
      {data && data.deals.length === 0 && (
        <Text>
          No deals yet. Give an email a deal name when you write it (Tracking pane → “Deal / tag”), or add one to a sent email from the
          Emails tab. Deals group emails and rank recipients by engagement.
        </Text>
      )}
      {data?.deals.map((d) => (
        <button key={d.tag} type="button" className={styles.deal} onClick={() => setOpen(d.tag)}>
          <Text weight="semibold">{d.tag}</Text>
          <span className={common.meta}>
            {d.messages} {d.messages === 1 ? "email" : "emails"} · {d.opened} opened · {d.clicked} clicked · last sent {fmt(d.lastSentAt)}
          </span>
        </button>
      ))}
    </div>
  );
};

export default DealsPanel;
