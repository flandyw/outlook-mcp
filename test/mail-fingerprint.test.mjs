import { test } from "node:test";
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { mailFingerprint } from "../dist/mail-fingerprint.js";

const row = (sender, subject, received_at) => ({ sender, subject, received_at });
const rows = [
  row("Bea", "Lunch", "2026-11-27T09:00:00Z"),
  row("Ann", "Report", "2026-11-28T08:00:00Z"),
  row("Cal", "Old", "2026-11-01T08:00:00Z"),
  row("Ann", "Zebra", "2026-11-27T09:00:00Z"),
  row("Ann", "Alpha", "2026-11-27T09:00:00Z"),
  row("Dee", "Undated", null),
  row("Eve", "Older", "2026-10-01T08:00:00Z"),
  row("Fay", "Oldest", "2026-09-01T08:00:00Z"),
];

test("hash ignores the order Outlook rendered the rows in", () => {
  const expected = mailFingerprint(rows);
  for (let i = 0; i < 50; i++) {
    const shuffled = [...rows].sort(() => Math.random() - 0.5);
    assert.equal(mailFingerprint(shuffled), expected);
  }
});

test("hashes the five newest rows, ties broken by sender then subject", () => {
  const lines = [
    "Ann\tReport\t2026-11-28T08:00:00Z",
    "Ann\tAlpha\t2026-11-27T09:00:00Z",
    "Ann\tZebra\t2026-11-27T09:00:00Z",
    "Bea\tLunch\t2026-11-27T09:00:00Z",
    "Cal\tOld\t2026-11-01T08:00:00Z",
  ];
  assert.equal(mailFingerprint(rows), createHash("sha256").update(lines.join("\n")).digest("hex"));
});

test("rows beyond the newest five do not affect the hash; new mail does", () => {
  const base = mailFingerprint(rows);
  assert.equal(mailFingerprint([...rows, row("Gus", "Ancient", "2020-01-01T00:00:00Z")]), base);
  assert.notEqual(mailFingerprint([...rows, row("New", "Hi", "2026-11-28T10:00:00Z")]), base);
});

test("undated rows sort after dated ones", () => {
  const undated = [row("Zed", "A", ""), row("Ann", "B", null), row("Mo", "C", "not a date")];
  const dated = row("Kim", "D", "2000-01-01T00:00:00Z");
  const lines = ["Kim\tD\t2000-01-01T00:00:00Z", "Ann\tB\t", "Mo\tC\tnot a date", "Zed\tA\t"];
  assert.equal(mailFingerprint([...undated, dated]), createHash("sha256").update(lines.join("\n")).digest("hex"));
});
