import * as React from "react";
import { Button, Text } from "@fluentui/react-components";
import { useCommonStyles } from "./common";
import { SectionHeading } from "./ui";

const steps = (signedIn: boolean, outlook: boolean): string[] =>
  signedIn
    ? [
        outlook
          ? "Write and send emails as usual. Tracking is added when you press Send; switch it off for one email in the “This email” tab while writing."
          : "Send emails from Outlook as usual with Email Tracker installed. Tracking is added when you press Send.",
        "Come back to the Emails tab to see who opened an email and which links they clicked.",
        "The Digest tab lists what happened recently and which emails are worth a follow-up.",
      ]
    : [
        "Press “Sign in with Microsoft” below and use your work account. Your account is created the first time you sign in; there is nothing to copy or paste.",
        outlook ? "Write and send emails as usual. Tracking is added when you press Send." : "Send emails from Outlook as usual with Email Tracker installed.",
        "Open Email Tracker again to see who opened an email and which links they clicked.",
      ];

/**
 * First-run card. Before sign-in it explains what to do and what is recorded; after the first
 * sign-in it stays, with the next steps, until "Got it" is pressed.
 */
const Welcome: React.FC<{ signedIn: boolean; outlook: boolean; onDismiss?: () => void }> = ({ signedIn, outlook, onDismiss }) => {
  const styles = useCommonStyles();
  return (
    <div className={styles.card} data-testid="welcome" style={{ marginTop: 12 }}>
      <div className={styles.col} style={{ gap: 8 }}>
        <SectionHeading>{signedIn ? "You're set up" : "Welcome to Email Tracker"}</SectionHeading>
        {!signedIn && <Text size={200}>It shows when the emails you send are opened and when their links are clicked.</Text>}
        <ol style={{ margin: 0, paddingLeft: 18 }}>
          {steps(signedIn, outlook).map((t) => (
            <li key={t} style={{ marginBottom: 4 }}>
              <Text size={200}>{t}</Text>
            </li>
          ))}
        </ol>
        <SectionHeading>What is recorded</SectionHeading>
        <ul style={{ margin: 0, paddingLeft: 18 }}>
          <li>
            <Text size={200}>For each tracked email: its subject, who it was sent to and when. Never the text of the email.</Text>
          </li>
          <li>
            <Text size={200}>Each open and link click: the time, and the network, country and kind of device it came from.</Text>
          </li>
          <li>
            <Text size={200}>Only you see your emails. Your admin sees totals per person (sent, read, clicked), not the emails.</Text>
          </li>
          <li>
            <Text size={200}>Error reports from this add-in, without subjects or recipients, kept 7 days. You can switch them off in Settings.</Text>
          </li>
          <li>
            <Text size={200}>Emails that go only to colleagues are not tracked, and neither are people or domains on your never-track list (Settings).</Text>
          </li>
        </ul>
        {signedIn && onDismiss && (
          <div className={styles.row}>
            <Button size="small" appearance="primary" onClick={onDismiss}>
              Got it
            </Button>
          </div>
        )}
      </div>
    </div>
  );
};

export default Welcome;
