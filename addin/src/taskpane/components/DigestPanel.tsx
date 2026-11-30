import * as React from "react";
import { Button, MessageBar, MessageBarBody, Spinner, Text, ToggleButton } from "@fluentui/react-components";
import { getDigest, setFollowUpDone, type TrackedMessage } from "../../shared/api";
import { reportPaneError } from "../../shared/report";
import type { TrackerSettings } from "../../shared/config";
import { MessageList, useCommonStyles, useLoad } from "./common";
import { Figures, SectionHeading } from "./ui";

function Section({ title, hint, messages, settings, onChanged, tickable }: { title: string; hint?: string; messages: TrackedMessage[]; settings: TrackerSettings; onChanged: () => void; tickable?: boolean }) {
  const common = useCommonStyles();
  const [busy, setBusy] = React.useState<string | null>(null);
  // Replies are not detected, so the sender says when an email no longer needs chasing.
  const done = async (m: TrackedMessage) => {
    setBusy(m.id);
    try {
      await setFollowUpDone(settings, m.id, true);
      onChanged();
    } catch (e) {
      reportPaneError("digest.followUpDone", e, {}, settings);
    } finally {
      setBusy(null);
    }
  };
  return (
    <div>
      <SectionHeading>
        {title} ({messages.length})
      </SectionHeading>
      {hint && (
        <Text size={200} className={common.meta} block>
          {hint}
        </Text>
      )}
      {messages.length === 0 ? <Text size={200}>None.</Text> : (
        <MessageList
          messages={messages}
          settings={settings}
          onChanged={onChanged}
          action={
            tickable
              ? (m) => (
                  <Button size="small" disabled={busy === m.id} onClick={() => done(m)}>
                    Done: stop suggesting this
                  </Button>
                )
              : undefined
          }
        />
      )}
    </div>
  );
}

/** What happened recently and what needs a follow-up: the same content as the daily digest. */
const DigestPanel: React.FC<{ settings: TrackerSettings }> = ({ settings }) => {
  const common = useCommonStyles();
  const [hours, setHours] = React.useState(24);
  const { data, error, loading, reload } = useLoad(() => getDigest(settings, hours), [settings, hours], 120_000);
  return (
    <div className={common.col}>
      <div className={common.spread}>
        <div className={common.row}>
          <ToggleButton size="small" checked={hours === 24} onClick={() => setHours(24)}>
            Last 24 h
          </ToggleButton>
          <ToggleButton size="small" checked={hours === 168} onClick={() => setHours(168)}>
            Last 7 days
          </ToggleButton>
        </div>
        <Button size="small" onClick={reload} disabled={loading}>
          {loading ? <Spinner size="tiny" /> : "Refresh"}
        </Button>
      </div>
      {error && (
        <MessageBar intent="error">
          <MessageBarBody>{error}</MessageBarBody>
        </MessageBar>
      )}
      {data && (
        <>
          <Figures
            items={[
              { label: "Sent", value: data.sent, tip: "Tracked emails sent in this period." },
              { label: "Read", value: data.counts?.opened ?? data.opened.length, tip: "Emails a person opened in this period. Scanners and your own devices are not counted." },
              {
                label: "Follow up",
                value: (data.counts?.needsFollowUp ?? data.needsFollowUp.length) + (data.counts?.quiet ?? data.quiet?.length ?? 0),
                tip: "Emails worth chasing: read with interest and then quiet for 2 days, plus emails sent 3 to 14 days ago that nobody has opened.",
              },
            ]}
          />
          <Section title="Clicked a link" messages={data.clicked} settings={settings} onChanged={reload} />
          <Section title="Opened" messages={data.opened} settings={settings} onChanged={reload} />
          {data.quiet && (
            <Section
              title="Read, then quiet"
              hint="Opened at least twice or clicked, then nothing for 2 days. Sent in the last 14 days. Replies are not detected: open an email and press Done once you have followed up or heard back."
              messages={data.quiet}
              settings={settings}
              onChanged={reload}
              tickable
            />
          )}
          <Section
            title="Never opened"
            hint="Sent 3–14 days ago with no human open or click. Open an email and press Done to stop suggesting it."
            messages={data.needsFollowUp}
            settings={settings}
            onChanged={reload}
            tickable
          />
        </>
      )}
    </div>
  );
};

export default DigestPanel;
