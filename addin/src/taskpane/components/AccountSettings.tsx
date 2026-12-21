import * as React from "react";
import { Button, Dropdown, Field, Input, Link, MessageBar, MessageBarBody, Option, Switch, Text, Textarea, ToggleButton } from "@fluentui/react-components";
import {
  createUser,
  deleteUser,
  getTeamActivity,
  listPushSubscriptions,
  listUsers,
  patchMe,
  pushTest,
  rotateUserKey,
  listConnectors,
  disconnectConnector,
  setUserRole,
  type Account,
} from "../../shared/api";
import { DEFAULT_DASHBOARD_URL, type TrackerSettings } from "../../shared/config";
import { currentPushEndpoint, disablePush, enablePush, pushSupport } from "../../shared/push";
import { reportPaneError } from "../../shared/report";
import { fmt, relTime, useCommonStyles, useLoad } from "./common";
import { Figures, SectionHeading } from "./ui";

type Msg = { ok: boolean; text: string } | null;
const Note = ({ msg }: { msg: Msg }) =>
  msg ? (
    <MessageBar intent={msg.ok ? "success" : "error"}>
      <MessageBarBody>{msg.text}</MessageBarBody>
    </MessageBar>
  ) : null;
const errText = (e: unknown) => (e instanceof Error ? e.message : String(e));

/** Never-track list, alerts and digest: stored on the tracker for this account (applies on every device). */
export function AccountForm({ settings, account, onSaved }: { settings: TrackerSettings; account: Account; onSaved: (a: Account) => void }) {
  const styles = useCommonStyles();
  const [name, setName] = React.useState(account.name);
  const [email, setEmail] = React.useState(account.email ?? "");
  const [never, setNever] = React.useState(account.settings.neverTrack.join("\n"));
  const [a, setA] = React.useState(account.settings);
  const [msg, setMsg] = React.useState<Msg>(null);
  const deviceTz = React.useMemo(() => {
    try {
      return Intl.DateTimeFormat().resolvedOptions().timeZone;
    } catch {
      return "";
    }
  }, []);

  const save = async () => {
    try {
      const saved = await patchMe(settings, {
        name,
        email: email.trim() || null,
        settings: { ...a, neverTrack: never.split(/[\n,;]+/).map((x) => x.trim()).filter(Boolean) },
      });
      setNever(saved.settings.neverTrack.join("\n"));
      setA(saved.settings);
      onSaved(saved);
      setMsg({ ok: true, text: "Account settings saved." });
    } catch (e) {
      reportPaneError("account.save", e, {}, settings);
      setMsg({ ok: false, text: errText(e) });
    }
  };

  return (
    <div className={styles.col}>
      <Field label="Your name">
        <Input value={name} onChange={(_, d) => setName(d.value)} />
      </Field>
      <Field label="Your email" hint="Used to identify your notifications.">
        <Input value={email} onChange={(_, d) => setEmail(d.value)} />
      </Field>
      <Field
        label="Never track"
        hint="One per line: an address (counsel@lawfirm.com) or a whole domain (regulator.gov). Emails with any of these recipients are sent with no pixel and no tracked links."
      >
        <Textarea value={never} onChange={(_, d) => setNever(d.value)} rows={3} />
      </Field>
      <Switch
        checked={!!a.trackInternal}
        onChange={(_, d) => setA({ ...a, trackInternal: d.checked })}
        label="Also track emails that go only to colleagues"
      />
      <Switch checked={a.alertOnOpen} onChange={(_, d) => setA({ ...a, alertOnOpen: d.checked })} label="Alert me the first time an email is opened by a person" />
      <Switch checked={a.alertOnClick} onChange={(_, d) => setA({ ...a, alertOnClick: d.checked })} label="Alert me the first time a link is clicked" />
      <Switch checked={a.digestEnabled} onChange={(_, d) => setA({ ...a, digestEnabled: d.checked })} label="Send me a daily digest" />
      {a.digestEnabled && (
        <div className={styles.row}>
          <Field label="At">
            <Dropdown
              style={{ minWidth: 90 }}
              value={`${String(a.digestHour).padStart(2, "0")}:00`}
              selectedOptions={[String(a.digestHour)]}
              onOptionSelect={(_, d) => setA({ ...a, digestHour: Number(d.optionValue) })}
            >
              {Array.from({ length: 24 }, (_, h) => (
                <Option key={h} value={String(h)}>{`${String(h).padStart(2, "0")}:00`}</Option>
              ))}
            </Dropdown>
          </Field>
          <Field label="Time zone" style={{ flex: "1 1 160px" }}>
            <Input value={a.timezone} onChange={(_, d) => setA({ ...a, timezone: d.value })} />
          </Field>
        </div>
      )}
      {a.digestEnabled && deviceTz && deviceTz !== a.timezone && (
        <Link as="button" onClick={() => setA({ ...a, timezone: deviceTz })}>
          Use this device's time zone ({deviceTz})
        </Link>
      )}
      <Field
        label="Webhook (optional)"
        hint="Alerts and digests are also POSTed here as JSON with a “text” field (works with Slack-style incoming webhooks and automation tools such as Power Automate or Zapier)."
      >
        <Input placeholder="https://…" value={a.webhookUrl} onChange={(_, d) => setA({ ...a, webhookUrl: d.value })} />
      </Field>
      <Button appearance="primary" onClick={save}>
        Save account settings
      </Button>
      <Note msg={msg} />
    </div>
  );
}

/** Push notifications for this browser/device. Only possible on the dashboard, not inside Outlook's pane. */
export function PushSettings({ settings, inOutlook }: { settings: TrackerSettings; inOutlook: boolean }) {
  const styles = useCommonStyles();
  const support = React.useMemo(pushSupport, []);
  const [endpoint, setEndpoint] = React.useState<string | null>(null);
  const [msg, setMsg] = React.useState<Msg>(null);
  const [busy, setBusy] = React.useState(false);
  const subs = useLoad(() => listPushSubscriptions(settings), [settings]);
  React.useEffect(() => {
    currentPushEndpoint().then(setEndpoint);
  }, []);
  const dashboard = DEFAULT_DASHBOARD_URL;

  const run = async (where: string, fn: () => Promise<string>) => {
    setBusy(true);
    try {
      setMsg({ ok: true, text: await fn() });
    } catch (e) {
      reportPaneError(where, e, {}, settings);
      setMsg({ ok: false, text: errText(e) });
    } finally {
      setBusy(false);
      setEndpoint(await currentPushEndpoint());
      subs.reload();
    }
  };

  const devices = subs.data?.subscriptions ?? [];
  return (
    <div className={styles.col}>
      <Text size={200}>
        Notifications arrive on each device where you turn them on. They are end-to-end encrypted: Apple, Google and Microsoft's
        notification services can't read them.
      </Text>
      {devices.length > 0 ? (
        <Text size={200}>
          On for: {devices.map((d) => `${d.label ?? "device"}${d.lastOk ? ` (last delivered ${fmt(d.lastOk)})` : ""}`).join("; ")}
        </Text>
      ) : (
        <Text size={200}>Not turned on for any device yet.</Text>
      )}
      {inOutlook ? (
        <Text size={200}>
          Outlook's add-in pane can't receive notifications. Open the dashboard on the device that should get them and turn them on
          under Settings:{" "}
          <Link href={dashboard} target="_blank">
            {dashboard}
          </Link>
          . On an iPhone, first use Share → Add to Home Screen, then open it from the Home Screen.
        </Text>
      ) : support === "needs-install" ? (
        <MessageBar intent="info">
          <MessageBarBody>
            On iPhone and iPad, notifications only work from the Home Screen: tap Share → Add to Home Screen, open “Tracker” from the Home
            Screen, then come back to Settings.
          </MessageBarBody>
        </MessageBar>
      ) : support === "unsupported" ? (
        <MessageBar intent="warning">
          <MessageBarBody>This browser doesn't support push notifications.</MessageBarBody>
        </MessageBar>
      ) : (
        <div className={styles.row}>
          {endpoint ? (
            <Button disabled={busy} onClick={() => run("push.disable", async () => (await disablePush(settings), "Notifications turned off on this device."))}>
              Turn off on this device
            </Button>
          ) : (
            <Button appearance="primary" disabled={busy} onClick={() => run("push.enable", async () => (await enablePush(settings), "Notifications are on for this device. Use “Send a test alert” to check that a banner really appears."))}>
              Turn on notifications on this device
            </Button>
          )}
        </div>
      )}
      <div>
        <Button
          size="small"
          disabled={busy}
          onClick={() =>
            run("push.test", async () => {
              const r = await pushTest(settings);
              const ok = r.push.filter((p) => typeof p.status === "number" && p.status >= 200 && p.status < 300).length;
              const hook = r.webhook === null ? "" : ` Webhook: ${r.webhook}.`;
              if (!r.push.length && r.webhook === null) throw new Error("Nothing to send to: turn on notifications on a device or add a webhook first.");
              const hint = ok > 0 ? " No banner within a few seconds? Allow notifications for this browser in your computer's or phone's own settings (on a Mac: System Settings > Notifications), and check that Do Not Disturb or a Focus is off." : "";
              return `Test sent to ${ok} of ${r.push.length} device(s).${hook}${hint}`;
            })
          }
        >
          Send a test alert
        </Button>
      </div>
      <Note msg={msg} />
    </div>
  );
}

/** Admin only: how much each person uses the tracker. Totals only; the emails themselves stay private. */
export function TeamActivityView({ settings }: { settings: TrackerSettings }) {
  const styles = useCommonStyles();
  const [days, setDays] = React.useState(30);
  const { data, error } = useLoad(() => getTeamActivity(settings, days), [settings, days]);
  const pct = (n: number, of: number) => (of ? ` (${Math.round((n / of) * 100)}%)` : "");
  return (
    <div className={styles.col} data-testid="team-activity">
      <div className={styles.spread}>
        <SectionHeading tip="Totals per person for the period. You cannot see anyone else's subjects, recipients or emails.">Team activity</SectionHeading>
        <div className={styles.row}>
          {[7, 30, 90].map((d) => (
            <ToggleButton key={d} size="small" checked={days === d} onClick={() => setDays(d)}>
              {d} days
            </ToggleButton>
          ))}
        </div>
      </div>
      {error && <Note msg={{ ok: false, text: error }} />}
      {data && (
        <>
          <Figures
            items={[
              { label: "Sent", value: data.totals.sent, tip: `Tracked emails sent by everyone in the last ${data.days} days.` },
              { label: "Read", value: data.totals.opened, tip: "Of those, emails a person opened. Scanners are not counted." },
              { label: "Using it", value: `${data.totals.active}/${data.totals.people}`, tip: `People who sent at least one tracked email in the last ${data.days} days, out of everyone with an account.` },
            ]}
          />
          {data.people.map((p) => (
            <div key={p.id} className={styles.spread} style={{ alignItems: "flex-start" }}>
              <div style={{ minWidth: 0 }}>
                <Text weight="semibold" block style={{ overflowWrap: "anywhere" }}>
                  {p.name || p.email || p.id}
                </Text>
                <Text size={200} className={styles.meta} block>
                  {p.lastSentAt ? `last tracked email ${relTime(p.lastSentAt)}` : "no tracked emails yet"}
                </Text>
              </div>
              <Text size={200} style={{ textAlign: "right" }}>
                {p.sent} sent · {p.opened} read{pct(p.opened, p.sent)} · {p.clicked} clicked
              </Text>
            </div>
          ))}
        </>
      )}
    </div>
  );
}

/** Admin only: one API key per person; each person sees only their own emails. */
export function TeamSettings({ settings, account }: { settings: TrackerSettings; account: Account }) {
  const styles = useCommonStyles();
  const users = useLoad(() => listUsers(settings), [settings]);
  const [name, setName] = React.useState("");
  const [email, setEmail] = React.useState("");
  const [msg, setMsg] = React.useState<Msg>(null);
  const [newKey, setNewKey] = React.useState<{ who: string; key: string } | null>(null);
  const [confirm, setConfirm] = React.useState<string | null>(null);

  const act = async (fn: () => Promise<void>) => {
    try {
      setMsg(null);
      await fn();
      users.reload();
    } catch (e) {
      reportPaneError("team.action", e, {}, settings);
      setMsg({ ok: false, text: errText(e) });
    }
  };

  return (
    <div className={styles.col}>
      <TeamActivityView settings={settings} />
      <SectionHeading>People</SectionHeading>
      <Text size={200}>
        Each person sees only the emails they sent. People on your allowed domains join by signing in with Microsoft; you can also add someone with
        a key. Admins can see this list, add and remove people.
      </Text>
      {users.data?.users.map((u) => (
        <div key={u.id} className={styles.card}>
          <div className={styles.spread}>
            <Text weight="semibold">
              {u.name || u.id}
              {u.id === account.id ? " (you)" : ""}
            </Text>
            <Text size={200} className={styles.meta}>
              {u.role} · {u.messages} email{u.messages === 1 ? "" : "s"}
            </Text>
          </div>
          <Text size={200} className={styles.meta} block>
            {u.email ?? "no email"} · {u.lastSeen ? `last used ${fmt(u.lastSeen)}` : "never used"}
          </Text>
          {!!u.microsoft?.length && (
            <Text size={200} className={styles.meta} block style={{ overflowWrap: "anywhere" }}>
              Microsoft sign-in: {u.microsoft.join(", ")}
            </Text>
          )}
          {u.id !== "owner" && u.id !== account.id && (
            <div className={styles.row} style={{ marginTop: 4 }}>
              <Button
                size="small"
                onClick={() =>
                  act(async () => {
                    const r = await rotateUserKey(settings, u.id);
                    setNewKey({ who: u.name, key: r.apiKey });
                  })
                }
              >
                New key
              </Button>
              <Button size="small" onClick={() => act(async () => void (await setUserRole(settings, u.id, u.role === "admin" ? "member" : "admin")))}>
                {u.role === "admin" ? "Make member" : "Make admin"}
              </Button>
              {confirm === u.id ? (
                <Button size="small" appearance="primary" onClick={() => act(async () => (await deleteUser(settings, u.id), setConfirm(null)))}>
                  Confirm: delete user and their data
                </Button>
              ) : (
                <Button size="small" appearance="subtle" onClick={() => setConfirm(u.id)}>
                  Remove
                </Button>
              )}
            </div>
          )}
        </div>
      ))}
      {newKey && (
        <MessageBar intent="warning">
          <MessageBarBody>
            API key for {newKey.who} (shown once; send it to them privately):
            <br />
            <code style={{ wordBreak: "break-all", userSelect: "all" }}>{newKey.key}</code>
          </MessageBarBody>
        </MessageBar>
      )}
      <div className={styles.row}>
        <Input placeholder="Name" value={name} onChange={(_, d) => setName(d.value)} style={{ flex: "1 1 100px", minWidth: 0 }} />
        <Input placeholder="Email (optional)" value={email} onChange={(_, d) => setEmail(d.value)} style={{ flex: "1 1 140px", minWidth: 0 }} />
        <Button
          disabled={!name.trim()}
          onClick={() =>
            act(async () => {
              const r = await createUser(settings, { name: name.trim(), email: email.trim() || undefined });
              setNewKey({ who: r.user.name, key: r.apiKey });
              setName("");
              setEmail("");
            })
          }
        >
          Add person
        </Button>
      </div>
      <Note msg={msg} />
    </div>
  );
}

/** Apps (Claude) that were given access to this account through the connector, with a way to cut each off. */
export function ConnectedApps({ settings }: { settings: TrackerSettings }) {
  const styles = useCommonStyles();
  const apps = useLoad(() => listConnectors(settings), [settings]);
  const [msg, setMsg] = React.useState<Msg>(null);
  const disconnect = async (id: string) => {
    try {
      setMsg(null);
      await disconnectConnector(settings, id);
      apps.reload();
    } catch (e) {
      reportPaneError("connectors.disconnect", e, {}, settings);
      setMsg({ ok: false, text: errText(e) });
    }
  };
  return (
    <div className={styles.col}>
      <Text size={200}>
        Apps you allowed to read your tracked emails and register emails they send for you. Disconnecting one stops its access at once.
      </Text>
      {apps.data && apps.data.connectors.length === 0 && (
        <Text size={200} className={styles.meta}>
          No apps are connected.
        </Text>
      )}
      {apps.data?.connectors.map((c) => (
        <div key={c.id} className={styles.card}>
          <div className={styles.spread}>
            <Text weight="semibold" style={{ overflowWrap: "anywhere" }}>
              {c.client}
            </Text>
            <Button size="small" onClick={() => disconnect(c.id)}>
              Disconnect
            </Button>
          </div>
          <Text size={200} className={styles.meta} block>
            Connected {fmt(c.createdAt)}
          </Text>
        </div>
      ))}
      {msg && (
        <MessageBar intent={msg.ok ? "success" : "error"}>
          <MessageBarBody>{msg.text}</MessageBarBody>
        </MessageBar>
      )}
    </div>
  );
}
