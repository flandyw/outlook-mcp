import { createHash } from "node:crypto";

export const fingerprintFetchLimit = 20;
export const fingerprintRows = 5;

type FingerprintRow = { sender: string; subject: string; received_at: string | null };

// Plain code-unit comparison: localeCompare depends on ICU/locale and is not guaranteed stable across runs.
const compare = (a: string, b: string) => a < b ? -1 : a > b ? 1 : 0;
const timestamp = (row: FingerprintRow) => {
  const value = row.received_at ? Date.parse(row.received_at) : NaN;
  return Number.isFinite(value) ? value : null;
};

/**
 * SHA-256 over the newest rows, independent of the order Outlook rendered them in.
 * Sort: received_at descending (unparseable or missing dates last), then sender, subject and raw
 * received_at ascending, so the order is total and the same rows always hash the same.
 */
export function mailFingerprint(messages: readonly FingerprintRow[], take = fingerprintRows) {
  const rows = messages.map(m => ({ sender: m.sender, subject: m.subject, received: m.received_at ?? "", time: timestamp(m) }));
  rows.sort((a, b) => {
    if (a.time !== b.time) {
      if (a.time === null) return 1;
      if (b.time === null) return -1;
      return b.time - a.time;
    }
    return compare(a.sender, b.sender) || compare(a.subject, b.subject) || compare(a.received, b.received);
  });
  const lines = rows.slice(0, take).map(row => [row.sender, row.subject, row.received].join("\t"));
  return createHash("sha256").update(lines.join("\n")).digest("hex");
}
