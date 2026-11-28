import * as React from "react";
import {
  Accordion,
  AccordionHeader,
  AccordionItem,
  AccordionPanel,
  Button,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Switch,
  Text,
} from "@fluentui/react-components";
import { putSignature, type Account } from "../../shared/api";
import { inOutlook, saveSettings, type TrackerSettings } from "../../shared/config";
import { isComposeMode, senderEmail } from "../../shared/mailbox";
import { reportPaneError } from "../../shared/report";
import { MAX_SIGNATURE_CHARS } from "../../shared/signature";
import { AccountForm, PushSettings, TeamSettings } from "./AccountSettings";
import SignatureEditor from "./SignatureEditor";
import { useCommonStyles } from "./common";

interface Props {
  settings: TrackerSettings;
  onSaved: (s: TrackerSettings) => void;
  account: Account | null;
  accountError: string | null;
  onAccount: (a: Account) => void;
}

const SettingsPanel: React.FC<Props> = ({ settings, onSaved, account, accountError, onAccount }) => {
  const styles = useCommonStyles();
  const [s, setS] = React.useState<TrackerSettings>(settings);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | null>(null);
  const outlook = React.useMemo(inOutlook, []);
  const composing = React.useMemo(isComposeMode, []);
  const me = React.useMemo(() => (outlook ? senderEmail() : undefined), [outlook]);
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
      let sigNote = "";
      if (me && clean.apiKey) {
        await putSignature(clean, me, clean.mobileSignatureHtml);
        sigNote = clean.mobileSignatureHtml ? ` Mobile signature saved for ${me}.` : "";
      }
      setMsg({ ok: true, text: outlook ? `Saved for this mailbox.${sigNote}` : "Saved in this browser only." });
    } catch (e) {
      reportPaneError("settings.save", e, {}, settings);
      setMsg({ ok: false, text: e instanceof Error ? e.message : String(e) });
    }
  };

  const saveBar = (
    <>
      <Button appearance="primary" onClick={save}>
        Save
      </Button>
      {msg && (
        <MessageBar intent={msg.ok ? "success" : "error"}>
          <MessageBarBody>{msg.text}</MessageBarBody>
        </MessageBar>
      )}
    </>
  );

  return (
    <Accordion collapsible multiple defaultOpenItems={settings.apiKey ? (outlook ? ["mailbox"] : ["push"]) : ["connection"]}>
      <AccordionItem value="connection">
        <AccordionHeader>Connection{account ? ` · ${account.name || account.id} (${account.role})` : ""}</AccordionHeader>
        <AccordionPanel>
          <div className={styles.col}>
            <Field label="Backend URL" hint="Your Cloudflare Worker, e.g. https://outlook-tracker.<you>.workers.dev">
              <Input value={s.apiUrl} onChange={(_, d) => set("apiUrl", d.value)} />
            </Field>
            <Field label="API key" hint="Your personal key. It decides whose emails you see.">
              <Input type="password" value={s.apiKey} onChange={(_, d) => set("apiKey", d.value)} />
            </Field>
            {accountError && settings.apiKey && (
              <MessageBar intent="error">
                <MessageBarBody>Couldn't sign in to the tracker: {accountError}</MessageBarBody>
              </MessageBar>
            )}
            {!outlook && (
              <Text size={200} className={styles.meta}>
                On this dashboard the URL and key are saved in this browser only.
              </Text>
            )}
            {saveBar}
          </div>
        </AccordionPanel>
      </AccordionItem>

      {outlook && (
        <AccordionItem value="mailbox">
          <AccordionHeader>This mailbox{me ? ` · ${me}` : ""}</AccordionHeader>
          <AccordionPanel>
            <div className={styles.col}>
              <Switch checked={s.trackByDefault} onChange={(_, d) => set("trackByDefault", d.checked)} label="Track new emails by default" />
              <Switch
                checked={s.trackLinks}
                onChange={(_, d) => set("trackLinks", d.checked)}
                label="Track link clicks by default (can be changed per email)"
              />
              <Switch
                checked={s.trackOnMobile}
                onChange={(_, d) => set("trackOnMobile", d.checked)}
                label="Track emails written in Outlook mobile (via signature)"
              />
              {s.trackOnMobile && (
                <SignatureEditor value={s.mobileSignatureHtml} onChange={(html) => set("mobileSignatureHtml", html)} canImport={composing} />
              )}
              <Switch
                checked={s.diagnostics !== false}
                onChange={(_, d) => set("diagnostics", d.checked)}
                label="Send diagnostic reports (helps troubleshooting; kept 7 days)"
              />
              {saveBar}
            </div>
          </AccordionPanel>
        </AccordionItem>
      )}

      {account && (
        <AccordionItem value="account">
          <AccordionHeader>Never-track list, alerts and digest</AccordionHeader>
          <AccordionPanel>
            <AccountForm settings={settings} account={account} onSaved={onAccount} />
          </AccordionPanel>
        </AccordionItem>
      )}

      {account && (
        <AccordionItem value="push">
          <AccordionHeader>Notifications on this device</AccordionHeader>
          <AccordionPanel>
            <PushSettings settings={settings} inOutlook={outlook} />
          </AccordionPanel>
        </AccordionItem>
      )}

      {account?.role === "admin" && (
        <AccordionItem value="team">
          <AccordionHeader>Team</AccordionHeader>
          <AccordionPanel>
            <TeamSettings settings={settings} account={account} />
          </AccordionPanel>
        </AccordionItem>
      )}
    </Accordion>
  );
};

export default SettingsPanel;
