import * as React from "react";
import { Button, Checkbox, Dropdown, MessageBar, MessageBarBody, Option, Spinner, Text } from "@fluentui/react-components";
import { listDeals, listMessages } from "../../shared/api";
import type { TrackerSettings } from "../../shared/config";
import { senderEmail } from "../../shared/mailbox";
import { MessageList, useCommonStyles, useLoad } from "./common";
import { Figures, Tip } from "./ui";

const ALL = "__all__";

/** `focusIds`: show just these emails (opened from a notification). */
const TrackedList: React.FC<{ settings: TrackerSettings; focusIds?: string[]; onClearFocus?: () => void }> = ({
  settings,
  focusIds,
  onClearFocus,
}) => {
  const styles = useCommonStyles();
  const me = React.useMemo(senderEmail, []);
  const [onlyMine, setOnlyMine] = React.useState(false);
  const [tag, setTag] = React.useState<string>(ALL);
  const deals = useLoad(() => listDeals(settings), [settings]);
  const list = useLoad(
    () =>
      focusIds?.length
        ? listMessages(settings, { ids: focusIds })
        : listMessages(settings, { sender: onlyMine && me ? me : undefined, tag: tag === ALL ? undefined : tag, limit: 100 }),
    [settings, onlyMine, me, tag, (focusIds ?? []).join(",")],
    60_000,
  );
  const tags = deals.data?.deals.map((d) => d.tag) ?? [];

  return (
    <div>
      <div className={styles.spread} style={{ marginBottom: 8 }}>
        {focusIds?.length ? (
          <Button size="small" onClick={onClearFocus}>
            Show all emails
          </Button>
        ) : (
          <div className={styles.row}>
            {tags.length > 0 && (
              <Dropdown
                size="small"
                style={{ minWidth: 130 }}
                value={tag === ALL ? "All deals" : tag}
                selectedOptions={[tag]}
                onOptionSelect={(_, d) => setTag(d.optionValue ?? ALL)}
                aria-label="Filter by deal"
              >
                <Option value={ALL}>All deals</Option>
                {tags.map((t) => (
                  <Option key={t} value={t}>
                    {t}
                  </Option>
                ))}
              </Dropdown>
            )}
            {me && (
              <Tip tip="Show only emails sent from the mailbox that is open now. Untick to see every mailbox on your account.">
                <Checkbox label="This mailbox only" checked={onlyMine} onChange={(_, d) => setOnlyMine(!!d.checked)} />
              </Tip>
            )}
          </div>
        )}
        <Button size="small" onClick={list.reload} disabled={list.loading}>
          {list.loading ? <Spinner size="tiny" /> : "Refresh"}
        </Button>
      </div>
      {list.error && (
        <MessageBar intent="error">
          <MessageBarBody>{list.error}</MessageBarBody>
        </MessageBar>
      )}
      {list.data && list.data.messages.length === 0 && <Text>No tracked emails{tag !== ALL ? " for this deal" : " yet"}.</Text>}
      {list.data && list.data.messages.length > 0 && !focusIds?.length && (
        <Figures
          items={[
            { label: "Sent", value: list.data.messages.length, tip: "Tracked emails in this list (the most recent 100 at most)." },
            {
              label: "Read",
              value: list.data.messages.filter((m) => m.status === "opened" || m.status === "clicked").length,
              tip: "Emails that a person opened or clicked. Scanners, mail servers and your own devices are not counted.",
            },
            {
              label: "Clicked",
              value: list.data.messages.filter((m) => m.status === "clicked").length,
              tip: "Emails where a person clicked a tracked link: the strongest sign of interest.",
            },
          ]}
        />
      )}
      {list.data && (
        <MessageList
          messages={list.data.messages}
          settings={settings}
          onChanged={() => {
            list.reload();
            deals.reload();
          }}
          defaultOpen={focusIds}
        />
      )}
    </div>
  );
};

export default TrackedList;
