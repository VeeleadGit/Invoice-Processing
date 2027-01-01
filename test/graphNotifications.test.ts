import { test } from "node:test";
import assert from "node:assert/strict";
import { readNotifications } from "../src/functions/graphNotifications";

const entry = { clientState: "right", subscriptionId: "s-1", resource: "Users/u-1/Messages/m-1", resourceData: { id: "m-1" } };

test("takes the mail from a notification with the right secret", () => {
  assert.deepEqual(readNotifications({ value: [entry] }, "right"), [{ subscriptionId: "s-1", user: "u-1", messageId: "m-1" }]);
});

test("ignores a wrong or missing secret and malformed entries", () => {
  for (const body of [
    null,
    {},
    { value: "x" },
    { value: [null] },
    { value: [{ ...entry, clientState: "wrong" }] },
    { value: [{ ...entry, clientState: undefined }] },
    { value: [{ ...entry, resource: "groups/1" }] },
    { value: [{ ...entry, resourceData: {} }] },
    { value: [{ ...entry, subscriptionId: undefined }] },
  ]) {
    assert.deepEqual(readNotifications(body, "right"), [], JSON.stringify(body));
  }
});
