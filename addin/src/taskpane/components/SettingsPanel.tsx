import * as React from "react";
import {
  Button,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Switch,
  makeStyles,
} from "@fluentui/react-components";
import { inOutlook, saveSettings, type TrackerSettings } from "../../shared/config";
import { MAX_SIGNATURE_CHARS } from "../../shared/signature";
import { putSignature } from "../../shared/api";
import { senderEmail } from "../../shared/mailbox";
import SignatureEditor from "./SignatureEditor";

/* global Office */

function isComposing(): boolean {
  try {
    const item = Office.context.mailbox?.item as unknown as { to?: unknown } | null | undefined;
    return !!item && !!item.to && !Array.isArray(item.to);
  } catch {
    return false;
  }
}

const useStyles = makeStyles({ col: { display: "flex", flexDirection: "column", gap: "12px" } });

const SettingsPanel: React.FC<{ settings: TrackerSettings; onSaved: (s: TrackerSettings) => void }> = ({
  settings,
  onSaved,
}) => {
  const styles = useStyles();
  const [s, setS] = React.useState<TrackerSettings>(settings);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | null>(null);
  const outlook = React.useMemo(inOutlook, []);
  const composing = React.useMemo(isComposing, []);
  const set = <K extends keyof TrackerSettings>(k: K, v: TrackerSettings[K]) => setS((p) => ({ ...p, [k]: v }));

  const save = async () => {
    try {
      const clean = { ...s, apiUrl: s.apiUrl.trim().replace(/\/+$/, ""), apiKey: s.apiKey.trim() };
      if (!/^https?:\/\//.test(clean.apiUrl)) throw new Error("Backend URL must start with https://");
      if (clean.mobileSignatureHtml.length > MAX_SIGNATURE_CHARS)
        throw new Error(`Mobile signature is too large (${clean.mobileSignatureHtml.length} characters; limit ${MAX_SIGNATURE_CHARS}).`);
      await saveSettings(clean);
      onSaved(clean);
      // Also store this mailbox's mobile signature on the tracker, keyed by address, so the
      // phone can use the right one whichever account an email is sent from.
      const me = outlook ? senderEmail() : undefined;
      let sigNote = "";
      if (me && clean.apiKey) {
        await putSignature(clean, me, clean.mobileSignatureHtml);
        sigNote = clean.mobileSignatureHtml ? ` Mobile signature saved for ${me}.` : ` Mobile signature cleared for ${me}.`;
      }
      setMsg({
        ok: true,
        text: outlook
          ? `Saved. Settings sync to your other Outlook clients.${sigNote}`
          : "Saved in this browser only.",
      });
    } catch (e) {
      setMsg({ ok: false, text: e instanceof Error ? e.message : String(e) });
    }
  };

  return (
    <div className={styles.col}>
      <Field label="Backend URL" hint="Your Cloudflare Worker, e.g. https://outlook-tracker.<you>.workers.dev">
        <Input value={s.apiUrl} onChange={(_, d) => set("apiUrl", d.value)} />
      </Field>
      <Field label="API key">
        <Input type="password" value={s.apiKey} onChange={(_, d) => set("apiKey", d.value)} />
      </Field>
      {!outlook && (
        <MessageBar intent="info">
          <MessageBarBody>
            This dashboard only needs the backend URL and API key, saved in this browser. Tracking options
            (default on/off, links, mobile) are set from the Email Tracker pane inside Outlook.
          </MessageBarBody>
        </MessageBar>
      )}
      {outlook && (
        <>
      <Switch
        checked={s.trackByDefault}
        onChange={(_, d) => set("trackByDefault", d.checked)}
        label="Track new emails by default"
      />
      <Switch checked={s.trackLinks} onChange={(_, d) => set("trackLinks", d.checked)} label="Rewrite links into tracked links" />
      <Switch
        checked={s.trackOnMobile}
        onChange={(_, d) => set("trackOnMobile", d.checked)}
        label="Track emails written in Outlook mobile (via signature)"
      />
      {s.trackOnMobile && (
        <SignatureEditor
          value={s.mobileSignatureHtml}
          onChange={(html) => set("mobileSignatureHtml", html)}
          canImport={composing}
        />
      )}
        </>
      )}
      <Button appearance="primary" onClick={save}>
        Save
      </Button>
      {msg && (
        <MessageBar intent={msg.ok ? "success" : "error"}>
          <MessageBarBody>{msg.text}</MessageBarBody>
        </MessageBar>
      )}
    </div>
  );
};

export default SettingsPanel;
