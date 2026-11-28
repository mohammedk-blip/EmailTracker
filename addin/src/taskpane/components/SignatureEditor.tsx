import * as React from "react";
import { Button, Field, MessageBar, MessageBarBody, makeStyles, tokens } from "@fluentui/react-components";
import { cleanSignatureHtml, extractSignatureFromBody, MAX_SIGNATURE_CHARS } from "../../shared/signature";
import { signatureToHtml } from "../../shared/tracking";
import { composeItem, getBodyHtml } from "../../shared/mailbox";
import { reportPaneError } from "../../shared/report";

const useStyles = makeStyles({
  editor: {
    minHeight: "90px",
    maxHeight: "240px",
    overflowY: "auto",
    padding: "8px",
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    borderRadius: tokens.borderRadiusMedium,
    backgroundColor: tokens.colorNeutralBackground1,
    color: tokens.colorNeutralForeground1,
    fontSize: tokens.fontSizeBase300,
    ":focus": { outline: `2px solid ${tokens.colorBrandStroke1}` },
  },
  row: { display: "flex", gap: "8px", flexWrap: "wrap", marginTop: "6px" },
});

interface Props {
  value: string;
  onChange: (html: string) => void;
  /** Show "Import from this email" (compose mode inside Outlook). */
  canImport: boolean;
}

/**
 * Rich-text box: paste a signature copied from desktop Outlook and its links,
 * bold text and line breaks are kept (a plain textarea would turn links into URLs).
 */
const SignatureEditor: React.FC<Props> = ({ value, onChange, canImport }) => {
  const styles = useStyles();
  const ref = React.useRef<HTMLDivElement>(null);
  const [note, setNote] = React.useState<{ intent: "info" | "warning" | "error" | "success"; text: string } | null>(null);

  // Load the saved value once (older saves may be plain text).
  React.useEffect(() => {
    if (ref.current) ref.current.innerHTML = signatureToHtml(value || "");
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const apply = (raw: string, source: string) => {
    const r = cleanSignatureHtml(raw);
    if (ref.current) ref.current.innerHTML = r.html;
    onChange(r.html);
    if (r.tooLong) {
      setNote({ intent: "error", text: `This signature is too large (${r.html.length} characters; limit ${MAX_SIGNATURE_CHARS}). Remove some styling or images.` });
    } else if (r.droppedInlineImages) {
      setNote({
        intent: "warning",
        text: `${source} Removed ${r.droppedInlineImages} embedded image(s) (e.g. a logo): images attached inside a signature can't be carried to the phone. Images hosted on a website are kept.`,
      });
    } else setNote({ intent: "success", text: `${source} Remember to click Save.` });
  };

  const onPaste = (e: React.ClipboardEvent<HTMLDivElement>) => {
    const html = e.clipboardData.getData("text/html");
    const text = e.clipboardData.getData("text/plain");
    e.preventDefault();
    apply(html || signatureToHtml(text), "Signature pasted.");
  };

  const onInput = () => {
    const r = cleanSignatureHtml(ref.current?.innerHTML ?? "");
    onChange(r.html);
  };

  const importFromEmail = async () => {
    try {
      const body = await getBodyHtml(composeItem());
      const sig = extractSignatureFromBody(body);
      if (!sig) {
        setNote({
          intent: "error",
          text: "No signature found in this email. Insert your signature first (Insert > Signature, or start a new email if it adds one automatically), then try again.",
        });
        return;
      }
      apply(sig, "Signature imported from this email.");
    } catch (e) {
      reportPaneError("signature.import", e);
      setNote({ intent: "error", text: e instanceof Error ? e.message : String(e) });
    }
  };

  return (
    <Field
      label="Mobile signature"
      hint="Outlook mobile replaces your phone signature with this one (plus the invisible pixel). Copy your signature from a desktop email and paste it here: links and formatting are kept."
    >
      <div
        ref={ref}
        className={styles.editor}
        contentEditable
        suppressContentEditableWarning
        role="textbox"
        aria-multiline="true"
        aria-label="Mobile signature"
        onPaste={onPaste}
        onInput={onInput}
      />
      <div className={styles.row}>
        {canImport && (
          <Button size="small" onClick={importFromEmail}>
            Import from this email's signature
          </Button>
        )}
        <Button
          size="small"
          appearance="subtle"
          onClick={() => {
            if (ref.current) ref.current.innerHTML = "";
            onChange("");
            setNote(null);
          }}
        >
          Clear
        </Button>
      </div>
      {note && (
        <MessageBar intent={note.intent}>
          <MessageBarBody>{note.text}</MessageBarBody>
        </MessageBar>
      )}
    </Field>
  );
};

export default SignatureEditor;
