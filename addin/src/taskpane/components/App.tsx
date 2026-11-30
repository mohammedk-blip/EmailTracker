import * as React from "react";
import { makeStyles, Tab, TabList, Text, tokens } from "@fluentui/react-components";
import { getMe, type Account } from "../../shared/api";
import { apiOrigin, inOutlook, loadSettings, saveSettings, type TrackerSettings } from "../../shared/config";
import { hasItem, isComposeMode } from "../../shared/mailbox";
import ComposePanel from "./ComposePanel";
import DealsPanel from "./DealsPanel";
import DigestPanel from "./DigestPanel";
import PendingCopies from "./PendingCopies";
import ReadPanel from "./ReadPanel";
import SettingsPanel from "./SettingsPanel";
import TrackedList from "./TrackedList";
import Welcome from "./Welcome";
import { Tip } from "./ui";
import { HEADING_FONT } from "../theme";

/* global Office, window */

const useStyles = makeStyles({
  root: { minHeight: "100vh", padding: "12px 12px 24px", boxSizing: "border-box", fontFamily: tokens.fontFamilyBase, lineHeight: "1.5" },
  dashboard: { maxWidth: "760px", margin: "0 auto" },
  title: { fontFamily: HEADING_FONT, fontSize: "26px", lineHeight: "30px", fontWeight: 600, margin: "0 0 2px", color: tokens.colorNeutralForeground1 },
  rule: { height: "2px", width: "36px", backgroundColor: tokens.colorBrandBackground, margin: "6px 0 8px", border: "none" },
  sub: { color: tokens.colorNeutralForeground3, display: "block" },
  // Outlook's pane can be as narrow as 320px: let the tabs wrap onto a second row rather than hide one.
  tabs: { display: "flex", flexWrap: "wrap", rowGap: "2px" },
  body: { marginTop: "12px" },
});

type TabId = "email" | "list" | "deals" | "digest" | "settings";

/** Dashboard links from notifications: #digest, #m=<tracking id>. */
function readHash(): { tab?: TabId; ids?: string[] } {
  try {
    const h = window.location.hash.replace(/^#/, "");
    if (h === "digest") return { tab: "digest" };
    const m = /^m=([A-Za-z0-9_,-]+)$/.exec(h);
    if (m) return { tab: "list", ids: m[1].split(",") };
  } catch {
    /* ignore */
  }
  return {};
}

const App: React.FC = () => {
  const styles = useStyles();
  const outlook = React.useMemo(inOutlook, []);
  const initial = React.useMemo(readHash, []);
  const [settings, setSettings] = React.useState<TrackerSettings>(() => loadSettings());
  const [account, setAccount] = React.useState<Account | null>(null);
  const [accountError, setAccountError] = React.useState<string | null>(null);
  const [compose, setCompose] = React.useState<boolean>(isComposeMode);
  const [item, setItem] = React.useState<boolean>(() => outlook && hasItem());
  // Bumped whenever the selected email changes, so per-email panels reload.
  const [itemKey, setItemKey] = React.useState(0);
  // Bumped when "Send individually" copies are prepared, so the waiting list is re-read.
  const [pendingKey, setPendingKey] = React.useState(0);
  const [focusIds, setFocusIds] = React.useState<string[] | undefined>(initial.ids);
  const [tab, setTab] = React.useState<TabId>(
    !settings.apiKey ? "settings" : initial.tab ?? (outlook && hasItem() ? "email" : "list"),
  );

  // Who am I on the tracker (role, never-track list, alert preferences)?
  React.useEffect(() => {
    if (!settings.apiKey) {
      setAccount(null);
      return;
    }
    let cancelled = false;
    getMe(settings)
      .then((a) => {
        if (cancelled) return;
        setAccount(a);
        setAccountError(null);
        // Remember custom tracking domains so the on-send step recognises its own pixels.
        const extra = ((a as Account & { trackingOrigins?: string[] }).trackingOrigins ?? []).filter((o) => o !== apiOrigin(settings));
        if (outlook && extra.join() !== (settings.trackingOrigins ?? []).join()) {
          const next = { ...settings, trackingOrigins: extra };
          saveSettings(next).then(() => setSettings(next)).catch(() => undefined);
        }
      })
      .catch((e) => {
        if (cancelled) return;
        setAccount(null);
        setAccountError(e instanceof Error ? e.message : String(e));
      });
    return () => {
      cancelled = true;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [settings.apiKey, settings.apiUrl]);

  // Pinned task pane: Outlook keeps the pane open while the user moves between
  // emails (or selects none) and fires ItemChanged; mailbox.item may then be null.
  React.useEffect(() => {
    if (!outlook) return undefined;
    const onItemChanged = () => {
      const c = isComposeMode();
      const has = hasItem();
      setCompose(c);
      setItem(has);
      setItemKey((k) => k + 1);
      if (!has) setTab((t) => (t === "email" ? "list" : t));
    };
    try {
      Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, onItemChanged);
    } catch {
      /* older clients without ItemChanged: the pane simply isn't pinnable there */
    }
    return () => {
      try {
        Office.context.mailbox.removeHandlerAsync(Office.EventType.ItemChanged);
      } catch {
        /* ignore */
      }
    };
  }, [outlook]);

  return (
    <div className={`${styles.root} ${outlook ? "" : styles.dashboard}`}>
      <h1 className={styles.title}>Email Tracker</h1>
      <Text size={200} className={styles.sub}>
        {outlook
          ? "See who opened and clicked the emails you send."
          : "See who opened and clicked the emails you send. Bookmark this page or add it to your phone's home screen."}
      </Text>
      <hr className={styles.rule} />
      <div>
        <TabList className={styles.tabs} selectedValue={tab} onTabSelect={(_, d) => setTab(d.value as TabId)} size="small">
          {outlook && item && (
            <Tip tip={compose ? "Tracking choices for the email you are writing." : "Tracking status of the email you have open."}>
              <Tab value="email">This email</Tab>
            </Tip>
          )}
          <Tip tip="Every tracked email you have sent, newest first, with who opened and clicked.">
            <Tab value="list">Emails</Tab>
          </Tip>
          <Tip tip="Emails grouped by deal, with recipients ranked by how engaged they are.">
            <Tab value="deals">Deals</Tab>
          </Tip>
          <Tip tip="What happened recently, and which emails need a follow-up.">
            <Tab value="digest">Digest</Tab>
          </Tip>
          <Tip tip="Connection, never-track list, alerts, notifications and team.">
            <Tab value="settings">Settings</Tab>
          </Tip>
        </TabList>
      </div>
      {(!settings.apiKey || (account && !settings.welcomed)) && (
        <Welcome
          signedIn={!!settings.apiKey}
          outlook={outlook}
          onDismiss={() => {
            const next = { ...settings, welcomed: true };
            setSettings(next);
            saveSettings(next).catch(() => undefined);
          }}
        />
      )}
      {outlook && <PendingCopies settings={settings} version={itemKey + pendingKey} />}
      <div className={styles.body}>
        {tab === "email" && outlook && item && compose && (
          <ComposePanel key={itemKey} settings={settings} onPrepared={() => setPendingKey((k) => k + 1)} />
        )}
        {tab === "email" && outlook && item && !compose && <ReadPanel key={itemKey} settings={settings} />}
        {tab === "list" && <TrackedList settings={settings} focusIds={focusIds} onClearFocus={() => setFocusIds(undefined)} />}
        {tab === "deals" && <DealsPanel settings={settings} />}
        {tab === "digest" && <DigestPanel settings={settings} />}
        {tab === "settings" && (
          <SettingsPanel settings={settings} onSaved={setSettings} account={account} accountError={accountError} onAccount={setAccount} />
        )}
      </div>
    </div>
  );
};

export default App;
