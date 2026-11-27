import * as React from "react";
import { makeStyles, Tab, TabList, tokens } from "@fluentui/react-components";
import { loadSettings, type TrackerSettings } from "../../shared/config";
import ComposePanel from "./ComposePanel";
import TrackedList from "./TrackedList";
import SettingsPanel from "./SettingsPanel";

/* global Office */

const useStyles = makeStyles({
  root: { minHeight: "100vh", padding: "12px", boxSizing: "border-box", fontFamily: tokens.fontFamilyBase },
  title: { fontSize: tokens.fontSizeBase500, fontWeight: tokens.fontWeightSemibold, margin: "0 0 8px" },
  body: { marginTop: "12px" },
});

/** In compose mode the recipient fields are objects with getAsync; in read mode they're arrays. */
function isComposeMode(): boolean {
  const item = Office.context.mailbox?.item as unknown as { to?: unknown } | undefined;
  return !!item && !!item.to && !Array.isArray(item.to);
}

const App: React.FC = () => {
  const styles = useStyles();
  const [settings, setSettings] = React.useState<TrackerSettings>(() => loadSettings());
  const compose = React.useMemo(isComposeMode, []);
  const [tab, setTab] = React.useState<string>(settings.apiKey ? (compose ? "email" : "list") : "settings");

  return (
    <div className={styles.root}>
      <h1 className={styles.title}>Email Tracker</h1>
      <TabList selectedValue={tab} onTabSelect={(_, d) => setTab(String(d.value))} size="small">
        {compose && <Tab value="email">This email</Tab>}
        <Tab value="list">Tracked emails</Tab>
        <Tab value="settings">Settings</Tab>
      </TabList>
      <div className={styles.body}>
        {tab === "email" && compose && <ComposePanel settings={settings} />}
        {tab === "list" && <TrackedList settings={settings} />}
        {tab === "settings" && <SettingsPanel settings={settings} onSaved={setSettings} />}
      </div>
    </div>
  );
};

export default App;
