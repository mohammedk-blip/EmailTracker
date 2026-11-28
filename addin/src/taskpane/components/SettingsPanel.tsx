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
import { apiOrigin, inOutlook, saveSettings, validApiUrl, type TrackerSettings } from "../../shared/config";
import { isComposeMode, senderEmail } from "../../shared/mailbox";
import { reportPaneError } from "../../shared/report";
import { MAX_SIGNATURE_CHARS } from "../../shared/signature";
import { isSession, microsoftClientId, signInWithMicrosoft, signOut } from "../../shared/msSignIn";
import { AccountForm, ConnectedApps, PushSettings, TeamSettings } from "./AccountSettings";
import SignatureEditor from "./SignatureEditor";
import { useCommonStyles } from "./common";

interface Props {
  settings: TrackerSettings;
  onSaved: (s: TrackerSettings) => void;
  account: Account | null;
  accountError: string | null;
  onAccount: (a: Account) => void;
}

const AccountItem: React.FC<{ value: string; title: string; children: React.ReactNode }> = ({ value, title, children }) => (
  <AccordionItem value={value}>
    <AccordionHeader>{title}</AccordionHeader>
    <AccordionPanel>{children}</AccordionPanel>
  </AccordionItem>
);

const SettingsPanel: React.FC<Props> = ({ settings, onSaved, account, accountError, onAccount }) => {
  const styles = useCommonStyles();
  const [s, setS] = React.useState<TrackerSettings>(settings);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | null>(null);
  const outlook = React.useMemo(inOutlook, []);
  const composing = React.useMemo(isComposeMode, []);
  const me = React.useMemo(() => (outlook ? senderEmail() : undefined), [outlook]);
  const set = <K extends keyof TrackerSettings>(k: K, v: TrackerSettings[K]) => setS((p) => ({ ...p, [k]: v }));

  // "Sign in with Microsoft" is offered only when the tracker has it set up.
  const [msClientId, setMsClientId] = React.useState<string | null>(null);
  const [signingIn, setSigningIn] = React.useState(false);
  const [showKey, setShowKey] = React.useState(false);
  React.useEffect(() => {
    let live = true;
    microsoftClientId(settings).then((id) => live && setMsClientId(id));
    return () => {
      live = false;
    };
  }, [settings.apiUrl]);
  const session = isSession(settings);

  const microsoft = async () => {
    setSigningIn(true);
    setMsg(null);
    try {
      const linking = !!settings.apiKey && !!account;
      const { settings: next, result } = await signInWithMicrosoft(linking ? settings : { ...settings, apiKey: "" }, msClientId ?? "", me ? `Outlook · ${me}` : "Dashboard");
      await saveSettings(next);
      setS((p) => ({ ...p, apiKey: next.apiKey }));
      onSaved(next);
      setMsg({
        ok: true,
        text: result.created
          ? `Welcome. An account was created for ${result.signedInAs}.`
          : linking
            ? `${result.signedInAs} is now connected to your account. This ${outlook ? "mailbox" : "browser"} no longer needs the key.`
            : `Signed in as ${result.signedInAs}.`,
      });
    } catch (e) {
      reportPaneError("settings.microsoftSignIn", e, {}, settings);
      setMsg({ ok: false, text: e instanceof Error ? e.message : String(e) });
    } finally {
      setSigningIn(false);
    }
  };

  const leave = async () => {
    try {
      const next = await signOut(settings);
      await saveSettings(next);
      setS((p) => ({ ...p, apiKey: "" }));
      onSaved(next);
      setMsg({ ok: true, text: outlook ? "Signed out for this mailbox." : "Signed out in this browser." });
    } catch (e) {
      reportPaneError("settings.signOut", e, {}, settings);
      setMsg({ ok: false, text: e instanceof Error ? e.message : String(e) });
    }
  };

  const save = async () => {
    try {
      const clean = { ...s, apiUrl: s.apiUrl.trim().replace(/\/+$/, ""), apiKey: s.apiKey.trim() };
      if (!validApiUrl(clean.apiUrl)) throw new Error("Backend URL must start with https://");
      // A key or sign-in belongs to one tracker. If the address changes, the old one is not sent to
      // the new address: it has to be entered (or signed in) again there.
      if (apiOrigin(clean) !== apiOrigin(settings) && clean.apiKey === settings.apiKey && settings.apiKey) {
        clean.apiKey = "";
        setS((p) => ({ ...p, apiKey: "" }));
        await saveSettings(clean);
        onSaved(clean);
        setMsg({ ok: true, text: "Backend URL changed. For safety your key was not sent to the new address: enter the key for that tracker, or sign in again." });
        return;
      }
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
            {msClientId && (
              <div className={styles.col} data-testid="ms-sign-in">
                {session && account ? (
                  <>
                    <Text size={200}>
                      Signed in with Microsoft as {(me ?? account.email ?? account.name).toLowerCase()}.{" "}
                      {outlook ? "This applies to this mailbox in every Outlook app." : "This applies to this browser."}
                    </Text>
                    <div className={styles.row}>
                      <Button size="small" onClick={leave}>
                        Sign out
                      </Button>
                    </div>
                  </>
                ) : (
                  <>
                    <div className={styles.row}>
                      <Button appearance="primary" disabled={signingIn} onClick={microsoft}>
                        {signingIn ? "Signing in…" : settings.apiKey && account ? "Connect my Microsoft account" : "Sign in with Microsoft"}
                      </Button>
                    </div>
                    <Text size={200} className={styles.meta}>
                      {settings.apiKey && account
                        ? "Connects your work account to this tracker account, so you no longer need the key. Your emails and settings stay as they are."
                        : "Use your work account. Nothing to copy or paste: your account is created the first time you sign in."}
                    </Text>
                  </>
                )}
                {msg && (
                  <MessageBar intent={msg.ok ? "success" : "error"}>
                    <MessageBarBody>{msg.text}</MessageBarBody>
                  </MessageBar>
                )}
                {!showKey && (
                  <div className={styles.row}>
                    <Button size="small" appearance="subtle" onClick={() => setShowKey(true)}>
                      Use a key instead
                    </Button>
                  </div>
                )}
              </div>
            )}
            {(!msClientId || showKey) && (
              <>
                <Field label="Backend URL" hint="Your Cloudflare Worker, e.g. https://outlook-tracker.<you>.workers.dev">
                  <Input value={s.apiUrl} onChange={(_, d) => set("apiUrl", d.value)} />
                </Field>
                <Field label="API key" hint="Your personal key. It decides whose emails you see.">
                  <Input type="password" value={s.apiKey} onChange={(_, d) => set("apiKey", d.value)} />
                </Field>
              </>
            )}
            {accountError && settings.apiKey && (!msClientId || showKey || session) && (
              <MessageBar intent="error">
                <MessageBarBody>Couldn't sign in to the tracker: {accountError}</MessageBarBody>
              </MessageBar>
            )}
            {!outlook && (!msClientId || showKey) && (
              <Text size={200} className={styles.meta}>
                On this dashboard the URL and key are saved in this browser only.
              </Text>
            )}
            {(!msClientId || showKey) && saveBar}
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

      {account && (
        <AccountItem value="apps" title="Connected apps">
          <ConnectedApps settings={settings} />
        </AccountItem>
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
