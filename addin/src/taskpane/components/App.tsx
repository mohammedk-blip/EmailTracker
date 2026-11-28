import * as React from "react";
import { makeStyles, Tab, TabList, Text, tokens } from "@fluentui/react-components";
import { inOutlook, loadSettings, type TrackerSettings } from "../../shared/config";
import ComposePanel from "./ComposePanel";
import TrackedList from "./TrackedList";
import SettingsPanel from "./SettingsPanel";

/* global Office */

const useStyles = makeStyles({
  root: { minHeight: "100vh", padding: "12px", boxSizing: "border-box", fontFamily: tokens.fontFamilyBase },
  dashboard: { maxWidth: "760px", margin: "0 auto" },
  title: { fontSize: tokens.fontSizeBase500, fontWeight: tokens.fontWeightSemibold, margin: "0 0 4px" },
  sub: { color: tokens.colorNeutralForeground3, display: "block", marginBottom: "8px" },
  body: { marginTop: "12px" },
});

/** In compose mode the recipient fields are objects with getAsync; in read mode they're arrays. */
function isComposeMode(): boolean {
  try {
    const item = Office.context.mailbox?.item as unknown as { to?: unknown } | null | undefined;
    return !!item && !!item.to && !Array.isArray(item.to);
  } catch {
    return false;
  }
}

const App: React.FC = () => {
  const styles = useStyles();
  const outlook = React.useMemo(inOutlook, []);
  const [settings, setSettings] = React.useState<TrackerSettings>(() => loadSettings());
  const [compose, setCompose] = React.useState<boolean>(isComposeMode);
  // Bumped whenever the selected email changes, so per-email panels reload.
  const [itemKey, setItemKey] = React.useState(0);
  const [tab, setTab] = React.useState<string>(settings.apiKey ? (compose ? "email" : "list") : "settings");

  // Pinned task pane: Outlook keeps the pane open while the user moves between
  // emails (or selects none) and fires ItemChanged; mailbox.item may then be null.
  React.useEffect(() => {
    if (!outlook) return;
    const onItemChanged = () => {
      const c = isComposeMode();
      setCompose(c);
      setItemKey((k) => k + 1);
      if (!c) setTab((t) => (t === "email" ? "list" : t));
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
      {!outlook && (
        <Text size={200} className={styles.sub}>
          Dashboard: bookmark this page or add it to your phone's home screen.
        </Text>
      )}
      <TabList selectedValue={tab} onTabSelect={(_, d) => setTab(String(d.value))} size="small">
        {outlook && compose && <Tab value="email">This email</Tab>}
        <Tab value="list">Tracked emails</Tab>
        <Tab value="settings">Settings</Tab>
      </TabList>
      <div className={styles.body}>
        {tab === "email" && outlook && compose && <ComposePanel key={itemKey} settings={settings} />}
        {tab === "list" && <TrackedList settings={settings} />}
        {tab === "settings" && <SettingsPanel settings={settings} onSaved={setSettings} />}
      </div>
    </div>
  );
};

export default App;
