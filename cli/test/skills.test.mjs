import test from "node:test";
import assert from "node:assert/strict";
import { readdirSync, readFileSync } from "node:fs";

const skills = new URL("../../plugins/postie-skills/skills/", import.meta.url);

test("a skill that leaves other people's files alone also says what to do when the owner is not known", () => {
  const found = readdirSync(skills).filter((name) => {
    const text = readFileSync(new URL(`${name}/SKILL.md`, skills), "utf8");
    if (!text.includes("`owned_by_me: false`")) return false;
    assert.match(text, /`owned_by_me` is null the owner is not known, as for most WorkDrive files: say so in the table and .*unless the user confirms/, name);
    return true;
  });
  assert.equal(found.length, 4);
});
