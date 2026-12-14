import { http, HttpResponse } from "msw";
import { fake, gmailMessage, personFixture, registerGoogleArea, taskFixture } from "./fake-google";
import { msDriveItem, msFake, msMessage } from "./fake-microsoft";

registerGoogleArea(
  http.get("https://gapi.test/v4/spreadsheets/demo-sheet", () => HttpResponse.json({ spreadsheetId: "demo-sheet", properties: { title: "Demo workbook" }, sheets: [{ properties: { sheetId: 1, title: "Sheet1" } }] })),
  http.get("https://gapi.test/v1/presentations/demo-slides", () => HttpResponse.json({ presentationId: "demo-slides", title: "Demo presentation", revisionId: "r1", slides: [{ objectId: "slide1" }] })),
  http.get("https://gapi.test/v1/documents/demo-doc", () => HttpResponse.json({ documentId: "demo-doc", title: "Demo document", revisionId: "r1", tabs: [{ tabProperties: { tabId: "tab1" }, documentTab: { body: { content: [] } } }] })),
  http.get("https://chat.googleapis.com/v1/spaces", () => HttpResponse.json({ spaces: [{ name: "spaces/demo", displayName: "Demo chat", spaceType: "SPACE" }] })),
  http.get("https://graph.test/v1.0/me/chats", () => HttpResponse.json({ value: [{ id: "demo-chat", topic: "Demo chat" }] })),
  http.get("https://graph.test/v1.0/me/drive", () => HttpResponse.json({ driveType: "business" })),
  http.get("https://graph.test/v1.0/me/drive/items/demo-sheet/workbook/worksheets", () => HttpResponse.json({ value: [{ id: "sheet1", name: "Sheet1" }] })),
);

export function seedDemoData() {
  const google = "google@example.test";
  const microsoft = "microsoft@example.test";
  const tomorrow = Date.now() + 86_400_000;
  const person = "john.smith@example.test";
  fake.mailboxes[google] = [[gmailMessage({ id: "m1", threadId: "t1", from: person, to: google, subject: "Welcome, John Smith", body: "A sample message.", messageId: "<m1@example.test>" })]];
  fake.calendars[google] = [{ id: "primary", summary: "Calendar", primary: true, accessRole: "owner", timeZone: "UTC", events: [{ id: "meeting", summary: "Budget review", start: { dateTime: new Date(tomorrow).toISOString() }, end: { dateTime: new Date(tomorrow + 1800000).toISOString() }, attendees: [{ email: person, responseStatus: "accepted" }] }] }];
  fake.drive[google] = [{ id: "f1", name: "Welcome.txt", mimeType: "text/plain", parents: ["root"], content: "A sample file." },
    { id: "demo-doc", name: "John Smith notes", mimeType: "application/vnd.google-apps.document", parents: ["root"] },
    { id: "demo-sheet", name: "John Smith budget", mimeType: "application/vnd.google-apps.spreadsheet", parents: ["root"] },
  ];
  fake.contacts[google] = [personFixture({ id: "c1", name: "John Smith", emails: [person] })];
  fake.tasks[google] = { "tl-default": [taskFixture({ id: "t1", title: "A sample task" })] };
  msFake.mailboxes[microsoft] = [msMessage({ id: "m1", conv: "t1", from: person, to: microsoft, subject: "John Smith budget follow-up", body: "A sample message." })];
  msFake.drives[microsoft] = [
    msDriveItem({ id: "f1", name: "Welcome.txt", text: "A sample file." }),
    msDriveItem({ id: "demo-sheet", name: "Demo workbook.xlsx", mime: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }),
    msDriveItem({ id: "demo-slides", name: "Demo presentation.pptx", mime: "application/vnd.openxmlformats-officedocument.presentationml.presentation" }),
    msDriveItem({ id: "demo-doc", name: "Demo document.docx", mime: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }),
  ];
}
