import { useEffect, useState } from "react";
import { forwardAddress, newForwardAddress } from "./forward";

/** "Or forward them to Mail AI": the account's forwarding address, with how to set up a rule. Hidden while forwarding is off. */
export function ForwardAddress() {
  const [address, setAddress] = useState<string | null>(null);
  const [copied, setCopied] = useState(false);
  const [err, setErr] = useState("");

  useEffect(() => {
    forwardAddress().then(setAddress).catch(() => {});
  }, []);

  if (!address) return null;

  async function copy() {
    try {
      await navigator.clipboard.writeText(address!);
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    } catch {
      setErr("Couldn't copy. Select the address and copy it instead.");
    }
  }

  async function renew() {
    if (!confirm("Make a new forwarding address? The current one will stop working, so you'll need to update your forwarding rules.")) return;
    try {
      setAddress(await newForwardAddress());
      setErr("");
    } catch (e) {
      setErr(String((e as Error).message || e));
    }
  }

  return (
    <details className="paste forward">
      <summary>Or forward them to Mail AI automatically</summary>
      <p className="small">
        Emails sent to this address are read and added here, even while Mail AI is closed. It works with any email system,
        including shipping email software.
      </p>
      <div className="forward-row">
        <code className="forward-address">{address}</code>
        <button onClick={copy}>{copied ? "Copied" : "Copy"}</button>
        <button className="link" onClick={renew}>New address</button>
      </div>
      {err && <p className="small error">{err}</p>}
      <ul className="small muted forward-how">
        <li><b>Outlook and Microsoft 365.</b> Settings, Mail, Rules. Add a rule for your brokers' addresses, or subjects like "open" or "positions", that forwards to this address. If it won't forward, your IT team may need to allow forwarding outside the company.</li>
        <li><b>Gmail.</b> Settings, Forwarding and POP/IMAP, Add a forwarding address. Gmail's confirmation email appears here in Mail AI. Then add a filter that forwards your lists.</li>
        <li><b>Shipping email software.</b> Set up a forwarding or redirect rule to this address, or forward lists by hand.</li>
      </ul>
      <p className="small muted">Keep this address private. Only the vessels and cargoes found are kept, until this app collects them. Anything that isn't a position list or cargo order is ignored and not counted.</p>
    </details>
  );
}
