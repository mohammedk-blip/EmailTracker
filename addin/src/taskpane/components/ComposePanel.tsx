import * as React from "react";
import { Button, MessageBar, MessageBarBody, Switch, Text, makeStyles } from "@fluentui/react-components";
import type { TrackerSettings } from "../../shared/config";
import { composeItem, getSession, setSession, SESSION_ID, SESSION_TRACK } from "../../shared/mailbox";
import { applyTracking } from "../../shared/trackFlow";

/* global Office */

const useStyles = makeStyles({
  col: { display: "flex", flexDirection: "column", gap: "12px" },
});

const ComposePanel: React.FC<{ settings: TrackerSettings }> = ({ settings }) => {
  const styles = useStyles();
  const [track, setTrack] = React.useState<boolean>(settings.trackByDefault);
  const [trackingId, setTrackingId] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<{ intent: "success" | "error" | "info"; text: string } | null>(null);
  const [busy, setBusy] = React.useState(false);
  const onSendSupported = Office.context.requirements.isSetSupported("Mailbox", "1.12");
  const sessionSupported = Office.context.requirements.isSetSupported("Mailbox", "1.11");

  React.useEffect(() => {
    const item = composeItem();
    getSession(item, SESSION_TRACK).then((v) => v !== undefined && setTrack(v === "1"));
    getSession(item, SESSION_ID).then(setTrackingId);
  }, []);

  const toggle = async (checked: boolean) => {
    setTrack(checked);
    try {
      await setSession(composeItem(), SESSION_TRACK, checked ? "1" : "0");
      setMsg(null);
    } catch (e) {
      setMsg({ intent: "error", text: e instanceof Error ? e.message : String(e) });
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
      } else setMsg({ intent: "error", text: `Not tracked: ${r.reason}.` });
    } catch (e) {
      setMsg({ intent: "error", text: e instanceof Error ? e.message : String(e) });
    } finally {
      setBusy(false);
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
        onChange={(_, d) => toggle(d.checked)}
        label={track ? "Track this email when sent" : "Don't track this email"}
      />
      <Text size={200}>
        {onSendSupported
          ? "Tracking is added automatically when you click Send."
          : "This Outlook doesn't support automatic on-send tracking. Use “Add tracking now” before sending."}
        {settings.trackLinks ? " Links will be rewritten into tracked links." : ""}
      </Text>
      <Button appearance={onSendSupported ? "secondary" : "primary"} disabled={busy || !settings.apiKey} onClick={trackNow}>
        {busy ? "Adding…" : trackingId ? "Re-apply tracking now" : "Add tracking now"}
      </Button>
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
