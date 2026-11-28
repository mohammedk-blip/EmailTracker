import * as React from "react";
import { Button, MessageBar, MessageBarBody, Spinner, Text } from "@fluentui/react-components";
import { listMessages, type TrackedMessage } from "../../shared/api";
import { ownOrigins, type TrackerSettings } from "../../shared/config";
import { getReadBodyHtml } from "../../shared/mailbox";
import { extractTrackingIds } from "../../shared/tracking";
import { fmt, MessageBadges, MessageDetails, useCommonStyles, useLoad } from "./common";

/**
 * Status of the email that is open in Outlook (read mode), e.g. an item in Sent Items.
 * The tracking id is read from the pixel in the email's own body.
 */
const ReadPanel: React.FC<{ settings: TrackerSettings }> = ({ settings }) => {
  const styles = useCommonStyles();
  const { data, error, loading, reload } = useLoad<TrackedMessage[]>(async () => {
    const html = await getReadBodyHtml();
    const ids = extractTrackingIds(html, ownOrigins(settings));
    if (!ids.length) return [];
    // A reply can quote older tracked emails: show the newest first.
    return (await listMessages(settings, { ids })).messages.filter((m) => m.state !== "draft");
  }, [settings]);

  if (loading && !data) return <Spinner size="small" label="Checking this email…" />;
  return (
    <div className={styles.col}>
      {error && (
        <MessageBar intent="error">
          <MessageBarBody>{error}</MessageBarBody>
        </MessageBar>
      )}
      {data && data.length === 0 && (
        <Text>
          This email isn't tracked. Tracking status appears here for emails you sent with tracking on (open one from Sent Items).
        </Text>
      )}
      {data?.map((m, i) => (
        <div key={m.id} className={styles.card}>
          {data.length > 1 && (
            <Text size={200} className={styles.meta} block>
              {i === 0 ? "This email" : "Earlier tracked email quoted below"}
            </Text>
          )}
          <Text weight="semibold" block>
            {m.subject || "(no subject)"}
          </Text>
          <Text size={200} className={styles.meta} block>
            To {m.recipients.join(", ") || "?"} · sent {fmt(m.sentAt)}
          </Text>
          <MessageBadges m={m} />
          <div style={{ marginTop: 6 }}>
            <MessageDetails m={m} settings={settings} onChanged={reload} />
          </div>
        </div>
      ))}
      <div>
        <Button size="small" onClick={reload} disabled={loading}>
          {loading ? <Spinner size="tiny" /> : "Refresh"}
        </Button>
      </div>
    </div>
  );
};

export default ReadPanel;
