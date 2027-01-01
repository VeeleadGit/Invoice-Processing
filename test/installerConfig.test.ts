import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { test } from "node:test";
import { REQUIRED_CHOICES, REQUIRED_INDEXES, REQUIRED_LISTS, REQUIRED_UNIQUE } from "../src/functions/setupCheck";

const read = (path: string) => JSON.parse(readFileSync(join(__dirname, "../..", path), "utf8"));

test("the setup page checks the same lists as the app, for one release", () => {
  const config = read("installer/installer.config.json");
  assert.deepEqual(config.lists, REQUIRED_LISTS);
  assert.deepEqual(config.choices, REQUIRED_CHOICES);
  assert.deepEqual(config.indexes, REQUIRED_INDEXES);
  assert.deepEqual(config.unique, REQUIRED_UNIQUE);
  // A column with a rule of its own must also be in the list of required columns.
  for (const key of [...Object.keys(REQUIRED_CHOICES), ...REQUIRED_INDEXES, ...REQUIRED_UNIQUE]) {
    const [list, column] = key.split(".");
    assert.ok(REQUIRED_LISTS[list]?.includes(column), `${key} is not a required column`);
  }
  const { repo, tag } = read("infra/release.json");
  assert.equal(config.templateVersion, tag);
  assert.equal(config.templateUrl, `https://raw.githubusercontent.com/${repo}/${tag}/infra/azuredeploy.json`);
  assert.equal(config.packageUrl, `https://github.com/${repo}/releases/download/${tag}/app.zip`);
});
