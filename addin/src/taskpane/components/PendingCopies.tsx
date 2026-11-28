import * as React from "react";
import { Button, Text } from "@fluentui/react-components";
import type { TrackerSettings } from "../../shared/config";
import { canOpenDrafts, openDraft } from "../../shared/individual";
import { senderEmail } from "../../shared/mailbox";
import { listPending, markPendingOpened, removePending, type PendingBatch } from "../../shared/pendingCopies";
import { reportPaneError } from "../../shared/report";
import { useCommonStyles } from "./common";

/**
 * "Send individually" copies that were prepared in the compose pane and are waiting to be
 * opened. Outlook can only open a new pre-filled message while an email is being read, so
 * the Open buttons work there; while composing, this explains where to go.
 * `version` changes whenever the list may have changed (new copies, another email selected).
 */
const PendingCopies: React.FC<{ settings: TrackerSettings; version: number }> = ({ settings, version }) => {
  const styles = useCommonStyles();
  const mailbox = React.useMemo(() => senderEmail() ?? "", []);
  const [batches, setBatches] = React.useState<PendingBatch[]>(() => listPending(mailbox));
  const [errors, setErrors] = React.useState<Record<string, string>>({});
  const [busy, setBusy] = React.useState(false);
  const refresh = React.useCallback(() => setBatches(listPending(mailbox)), [mailbox]);
  React.useEffect(refresh, [refresh, version]);
  const canOpen = canOpenDrafts();

  /** Each window is opened from its own click, so the browser's pop-up blocker allows it. */
  const openOne = async (b: PendingBatch, recipient: string): Promise<boolean> => {
    const it = b.items.find((x) => x.recipient === recipient);
    if (!it) return false;
    const key = `${b.id}|${recipient}`;
    try {
      await openDraft({ recipient, subject: b.subject, htmlBody: it.htmlBody });
      markPendingOpened(b.id, recipient);
      setErrors((e) => ({ ...e, [key]: "" }));
      refresh();
      return true;
    } catch (e) {
      reportPaneError("individual.openDraft", e, { of: b.items.length }, settings);
      setErrors((x) => ({ ...x, [key]: e instanceof Error ? e.message : String(e) }));
      return false;
    }
  };

  const openAll = async (b: PendingBatch) => {
    setBusy(true);
    for (const it of b.items) {
      if (it.opened) continue;
      await openOne(b, it.recipient);
      await new Promise((r) => setTimeout(r, 400)); // give Outlook time to open each window
    }
    setBusy(false);
  };

  const remove = (b: PendingBatch) => {
    try {
      removePending(b.id);
    } catch (e) {
      reportPaneError("individual.remove", e, {}, settings);
    }
    refresh();
  };

  if (!batches.length) return null;
  return (
    <div className={styles.col} style={{ marginTop: 10 }}>
      {batches.map((b) => {
        const left = b.items.filter((x) => !x.opened).length;
        return (
          <div key={b.id} className={styles.card} data-testid="pending-copies">
            <Text weight="semibold" block>
              Individual copies: “{b.subject || "(no subject)"}”
            </Text>
            {canOpen ? (
              <div className={styles.col} style={{ marginTop: 6 }}>
                <Text size={200}>
                  {b.items.length} tracked copies are ready. Open each one, check it and send it. When they are all sent, discard the
                  original draft.
                </Text>
                {b.skipped.length > 0 && <Text size={200}>Skipped (never-track list): {b.skipped.join(", ")}.</Text>}
                {b.items.map((it) => {
                  const err = errors[`${b.id}|${it.recipient}`];
                  return (
                    <div key={it.recipient} className={styles.spread}>
                      <Text size={200} style={{ overflowWrap: "anywhere" }}>
                        {it.opened ? "✓ " : ""}
                        {it.recipient}
                        {err ? ` · ${err}` : ""}
                      </Text>
                      <Button size="small" appearance={it.opened ? "subtle" : "secondary"} disabled={busy} onClick={() => openOne(b, it.recipient)}>
                        {it.opened ? "Open again" : "Open draft"}
                      </Button>
                    </div>
                  );
                })}
                <div className={styles.row}>
                  <Button size="small" appearance="primary" disabled={busy || left === 0} onClick={() => openAll(b)}>
                    Open all
                  </Button>
                  <Button size="small" disabled={busy} onClick={() => remove(b)}>
                    {left === 0 ? "Finished: remove from here" : "Remove copies"}
                  </Button>
                </div>
                <Text size={200} className={styles.meta}>
                  If “Open all” only opens one draft, Outlook or your browser held back the rest: use the “Open draft” buttons one at a
                  time.
                </Text>
              </div>
            ) : (
              <div className={styles.col} style={{ marginTop: 6 }}>
                <Text size={200}>
                  {b.items.length} tracked copies are saved and waiting. Outlook can't open new drafts while you are writing an email, so:
                  click any email in your mail list (this draft stays in Drafts), open Email Tracker there, and use the Open buttons.
                </Text>
                {b.skipped.length > 0 && <Text size={200}>Skipped (never-track list): {b.skipped.join(", ")}.</Text>}
                <div className={styles.row}>
                  <Button size="small" disabled={busy} onClick={() => remove(b)}>
                    Remove copies
                  </Button>
                </div>
              </div>
            )}
          </div>
        );
      })}
    </div>
  );
};

export default PendingCopies;
