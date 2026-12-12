import { fake, gmailMessage, personFixture, taskFixture } from "./fake-google";
import { msDriveItem, msFake, msMessage } from "./fake-microsoft";

export function seedDemoData() {
  const google = "google@example.test";
  const microsoft = "microsoft@example.test";
  fake.mailboxes[google] = [[gmailMessage({ id: "m1", threadId: "t1", from: "friend@example.test", to: google, subject: "Welcome", body: "A sample message.", messageId: "<m1@example.test>" })]];
  fake.calendars[google] = [{ id: "primary", summary: "Calendar", primary: true, accessRole: "owner", timeZone: "UTC", events: [] }];
  fake.drive[google] = [{ id: "f1", name: "Welcome.txt", mimeType: "text/plain", parents: ["root"], content: "A sample file." }];
  fake.contacts[google] = [personFixture({ id: "c1", name: "Sample Contact", emails: ["friend@example.test"] })];
  fake.tasks[google] = { "tl-default": [taskFixture({ id: "t1", title: "A sample task" })] };
  msFake.mailboxes[microsoft] = [msMessage({ id: "m1", conv: "t1", from: "friend@example.test", to: microsoft, subject: "Welcome", body: "A sample message." })];
  msFake.drives[microsoft] = [msDriveItem({ id: "f1", name: "Welcome.txt", text: "A sample file." })];
}
