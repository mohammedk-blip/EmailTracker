import * as React from "react";
import { Button, Combobox, Field, MessageBar, MessageBarBody, Option, Switch, Text } from "@fluentui/react-components";
import { listDeals } from "../../shared/api";
import type { TrackerSettings } from "../../shared/config";
import { createIndividualCopies, MAX_INDIVIDUAL, previewIndividual } from "../../shared/individual";
import { composeItem, getSession, setSession, SESSION_ID, SESSION_LINKS, SESSION_TAG, SESSION_TRACK } from "../../shared/mailbox";
import { applyTracking } from "../../shared/trackFlow";
import { useCommonStyles } from "./common";

/* global Office */

type Msg = { intent: "success" | "error" | "info" | "warning"; text: string } | null;

const ComposePanel: React.FC<{ settings: TrackerSettings }> = ({ settings }) => {
  const styles = useCommonStyles();
  const [track, setTrack] = React.useState<boolean>(settings.trackByDefault);
  const [links, setLinks] = React.useState<boolean>(settings.trackLinks);
  const [tag, setTag] = React.useState("");
  const [tags, setTags] = React.useState<string[]>([]);
  const [trackingId, setTrackingId] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<Msg>(null);
  const [busy, setBusy] = React.useState(false);
  const [individual, setIndividual] = React.useState<{ recipients: string[]; subject: string } | null>(null);
  const [progress, setProgress] = React.useState<string | null>(null);
  const onSendSupported = Office.context.requirements.isSetSupported("Mailbox", "1.12");
  const sessionSupported = Office.context.requirements.isSetSupported("Mailbox", "1.11");
  const fail = (e: unknown) => setMsg({ intent: "error", text: e instanceof Error ? e.message : String(e) });

  React.useEffect(() => {
    const item = composeItem();
    getSession(item, SESSION_TRACK).then((v) => v !== undefined && setTrack(v === "1"));
    getSession(item, SESSION_LINKS).then((v) => v !== undefined && setLinks(v === "1"));
    getSession(item, SESSION_TAG).then((v) => v && setTag(v));
    getSession(item, SESSION_ID).then((v) => setTrackingId(v && v !== "blocked" ? v : undefined));
    if (settings.apiKey) listDeals(settings).then((d) => setTags(d.deals.map((x) => x.tag))).catch(() => undefined);
  }, [settings]);

  const save = async (key: string, value: string) => {
    try {
      await setSession(composeItem(), key, value);
      setMsg(null);
    } catch (e) {
      fail(e);
    }
  };

  const trackNow = async () => {
    setBusy(true);
    try {
      const r = await applyTracking(settings, "manual");
      if (r.tracked) {
        await setSession(composeItem(), SESSION_TRACK, "1").catch(() => undefined);
        setTrack(true);
        setTrackingId(r.id);
        setMsg({ intent: "success", text: `Pixel added${r.linksTracked ? ` and ${r.linksTracked} links tracked` : ""}.` });
      } else setMsg({ intent: "warning", text: `Not tracked: ${r.reason}.` });
    } catch (e) {
      fail(e);
    } finally {
      setBusy(false);
    }
  };

  const startIndividual = async () => {
    try {
      const p = await previewIndividual();
      if (p.recipients.length < 2) setMsg({ intent: "info", text: "Add at least two recipients (To, Cc or Bcc) to send individually." });
      else if (p.recipients.length > MAX_INDIVIDUAL) setMsg({ intent: "error", text: `That's ${p.recipients.length} recipients; the limit is ${MAX_INDIVIDUAL} at a time.` });
      else {
        setMsg(null);
        setIndividual(p);
      }
    } catch (e) {
      fail(e);
    }
  };

  const runIndividual = async () => {
    setBusy(true);
    setProgress("Preparing…");
    try {
      const r = await createIndividualCopies(settings, (done, total) => setProgress(`Opening drafts: ${done} of ${total}`));
      const notes = [`${r.opened} individual draft${r.opened === 1 ? "" : "s"} opened. Send each one, then discard this original.`];
      if (r.skipped.length) notes.push(`Skipped (never-track list): ${r.skipped.join(", ")}.`);
      if (r.failed.length) notes.push(`Couldn't open: ${r.failed.map((f) => f.recipient).join(", ")} (${r.failed[0].error}).`);
      setMsg({ intent: r.failed.length ? "warning" : "success", text: notes.join(" ") });
      setIndividual(null);
    } catch (e) {
      fail(e);
    } finally {
      setBusy(false);
      setProgress(null);
    }
  };

  return (
    <div className={styles.col}>
      {!settings.apiKey && (
        <MessageBar intent="warning">
          <MessageBarBody>Add your API key under Settings first.</MessageBarBody>
        </MessageBar>
      )}
      <Switch
        checked={track}
        disabled={!sessionSupported}
        onChange={(_, d) => {
          setTrack(d.checked);
          save(SESSION_TRACK, d.checked ? "1" : "0");
        }}
        label={track ? "Track this email when sent" : "Don't track this email"}
      />
      <Switch
        checked={links}
        disabled={!sessionSupported || !track}
        onChange={(_, d) => {
          setLinks(d.checked);
          save(SESSION_LINKS, d.checked ? "1" : "0");
        }}
        label="Track link clicks in this email"
      />
      <Field label="Deal / tag" hint="Groups this email with others for the same deal (Deals tab).">
        <Combobox
          freeform
          disabled={!sessionSupported}
          placeholder="e.g. Project Falcon – teaser"
          value={tag}
          onChange={(e) => setTag(e.target.value)}
          onOptionSelect={(_, d) => {
            const v = d.optionText ?? "";
            setTag(v);
            save(SESSION_TAG, v.trim());
          }}
          onBlur={() => save(SESSION_TAG, tag.trim())}
        >
          {tags
            .filter((t) => t.toLowerCase().includes(tag.toLowerCase()))
            .map((t) => (
              <Option key={t}>{t}</Option>
            ))}
        </Combobox>
      </Field>
      <Text size={200}>
        {onSendSupported
          ? "Tracking is added automatically when you click Send."
          : "This Outlook doesn't support automatic on-send tracking. Use “Add tracking now” before sending."}
      </Text>
      <Button appearance={onSendSupported ? "secondary" : "primary"} disabled={busy || !settings.apiKey} onClick={trackNow}>
        {trackingId ? "Re-apply tracking now" : "Add tracking now"}
      </Button>

      <div className={styles.card}>
        <Text weight="semibold" block>
          Send individually
        </Text>
        <Text size={200} block className={styles.meta}>
          One email can only tell you that someone opened it. This makes a separate copy for each recipient, each tracked on its own, so
          you see exactly who opened and clicked.
        </Text>
        {!individual ? (
          <Button size="small" style={{ marginTop: 6 }} disabled={busy || !settings.apiKey} onClick={startIndividual}>
            Create individual drafts…
          </Button>
        ) : (
          <div className={styles.col} style={{ marginTop: 6 }}>
            <Text size={200}>
              This opens {individual.recipients.length} new drafts of “{individual.subject || "(no subject)"}”, one each to:{" "}
              {individual.recipients.join(", ")}. Cc/Bcc recipients get their own copy too. Attachments are not copied: add them to each
              draft, or share files as links. You then send each draft and discard this one.
            </Text>
            <div className={styles.row}>
              <Button size="small" appearance="primary" disabled={busy} onClick={runIndividual}>
                {progress ?? `Open ${individual.recipients.length} drafts`}
              </Button>
              <Button size="small" disabled={busy} onClick={() => setIndividual(null)}>
                Cancel
              </Button>
            </div>
          </div>
        )}
      </div>

      {trackingId && <Text size={200}>Tracking id: {trackingId}</Text>}
      {msg && (
        <MessageBar intent={msg.intent}>
          <MessageBarBody>{msg.text}</MessageBarBody>
        </MessageBar>
      )}
    </div>
  );
};

export default ComposePanel;
