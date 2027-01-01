import { test } from "node:test";
import assert from "node:assert/strict";
import { planChanges } from "../src/functions/settings";

const settings = [
  { id: "1", fields: { Title: "PROVISIONING_STATE", ConfigValue: "ready" } },
  { id: "2", fields: { Title: "APPROVAL_LIMIT", ConfigValue: "500000", ValueType: "Number" } },
  { id: "3", fields: { Title: "CONFIDENCE_HEADER", ConfigValue: "85", ValueType: "Number" } },
];
const mailboxes = [{ id: "7", fields: { EmailAddress: "invoices@contoso.com" } }];
const plan = (body: unknown) => planChanges(body, settings, mailboxes);

test("saves only values that changed, and mailbox changes", () => {
  const result = plan({
    settings: { APPROVAL_LIMIT: 600000, CONFIDENCE_HEADER: "85" },
    addMailboxes: ["ap@contoso.com"],
    removeMailboxes: ["Invoices@Contoso.com"],
  });
  assert.deepEqual(result.errors, []);
  assert.deepEqual(result.updates, [{ id: "2", key: "APPROVAL_LIMIT", value: "600000" }]);
  assert.deepEqual(result.adds, ["ap@contoso.com"]);
  assert.equal(result.removes[0].id, "7");
});

test("refuses wrong values, unknown or internal keys, and bad mailboxes", () => {
  for (const body of [
    null,
    { setting: {} },
    { settings: { NEW_KEY: "1" } },
    { settings: { PROVISIONING_STATE: "x" } },
    { settings: { APPROVAL_LIMIT: "abc" } },
    { settings: { APPROVAL_LIMIT: -1 } },
    { settings: { CONFIDENCE_HEADER: 101 } },
    { addMailboxes: ["not-an-email"] },
    { addMailboxes: ["INVOICES@contoso.com"] },
    { addMailboxes: "ap@contoso.com" },
    { removeMailboxes: ["missing@contoso.com"] },
  ]) {
    assert.equal(plan(body).errors.length, 1, JSON.stringify(body));
  }
});
