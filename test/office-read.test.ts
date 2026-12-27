import { describe, expect, it } from "vitest";
import { OfficeZip } from "../src/office-zip";
import { documentText, slideText, wordText } from "../src/office-read";
import { officeTemplate } from "../src/office-templates";
import { parseOfficeXml } from "../src/office-xml";

const compressed = "UEsDBBQAAAAIAOlxjV1ZxCtQewAAAKMAAAARAAAAd29yZC9kb2N1bWVudC54bWxFzrEOAiEMBuBXITc42ouDAyKzr4GAd5dQ2hQu6NsL5+DyNf2bP6lpOpDfMeaq3phy0e0+rbWyBih+jejKmTjmfnuRoKt9lQUaSWAhH0vZ8oIJLvN8BXRbnqxp+knhMyYPZFDtI6ZE6uSQb6rXUzAw4qEc8uGvCv+37BdQSwECFAMUAAAACADpcY1dWcQrUHsAAACjAAAAEQAAAAAAAAAAAAAAgAEAAAAAd29yZC9kb2N1bWVudC54bWxQSwUGAAAAAAEAAQA/AAAAqgAAAAAA";
const binary = (value: string) => Uint8Array.from(atob(value), c => c.charCodeAt(0));

describe("Office document text", () => {
  it("reads deflate-compressed Word text with entity decoding", async () => {
    expect(await wordText(new OfficeZip(binary(compressed)))).toBe("Hello & world\n");
  });
  it("reads empty original packages and presentation order", async () => {
    expect(await wordText(new OfficeZip(officeTemplate("word")))).toBe("\n");
    expect((await slideText(new OfficeZip(officeTemplate("presentation")), "sample", 1, 20)).slides).toEqual([]);
  });
  it("reads literal text and skips comments containing angle brackets", () => {
    let result = "";
    parseOfficeXml("<a><!-- a > b -->one<![CDATA[<&>]]><?info ok?></a>", () => {}, s => result += s, () => {});
    expect(result).toBe("one<&>");
    expect(() => parseOfficeXml("<a>".repeat(500), () => {}, () => {}, () => {})).toThrow();
  });
  it("rejects corrupted content and XML entities", async () => {
    const data = binary(compressed); data[55] ^= 1;
    await expect(wordText(new OfficeZip(data))).rejects.toThrow();
    expect(() => parseOfficeXml('<!DOCTYPE a [<!ENTITY x "oops">]><a>&x;</a>', () => {}, () => {}, () => {})).toThrow();
    expect(() => parseOfficeXml('<a>&missing;</a>', () => {}, () => {}, () => {})).toThrow();
  });
  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const word = (body: string) => ({ text: async () => `<w:document xmlns:w="${W}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="urn:wps" xmlns:v="urn:v" xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex"><w:body>${body}</w:body></w:document>` }) as unknown as OfficeZip;

  it("reads a text box once although Word saves two copies, and keeps a fallback that stands alone", async () => {
    const box = `<w:txbxContent><w:p>${run("Deposit 500")}</w:p></w:txbxContent>`;
    const saved = `<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wps:txbx>${box}</wps:txbx></w:drawing></mc:Choice><mc:Fallback><w:pict><v:textbox>${box}</v:textbox></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>`;
    const out = await wordText(word(`${saved}<w:p>${run("After")}</w:p><mc:AlternateContent><mc:Fallback><w:p>${run("Only copy")}</w:p></mc:Fallback></mc:AlternateContent>`));
    expect(out.match(/Deposit 500/g)).toHaveLength(1);
    expect(out).toMatch(/After\nOnly copy\n$/);
  });

  it("keeps a Word emoji, whose text is only in the fallback copy, also inside a text box", async () => {
    const emoji = `<w:r><mc:AlternateContent><mc:Choice Requires="w16se"><w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F60A"/></mc:Choice><mc:Fallback><w:t>\u{1F60A}</w:t></mc:Fallback></mc:AlternateContent></w:r>`;
    expect(await wordText(word(`<w:p>${run("Great ")}${emoji}</w:p>`))).toBe("Great \u{1F60A}\n");
    const box = `<w:txbxContent><w:p>${emoji}</w:p></w:txbxContent>`;
    const boxed = `<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><wps:txbx>${box}</wps:txbx></mc:Choice><mc:Fallback><v:textbox>${box}</v:textbox></mc:Fallback></mc:AlternateContent></w:r></w:p>`;
    expect((await wordText(word(boxed))).match(/\u{1F60A}/gu)).toHaveLength(1);
  });

  it("reads a PowerPoint equation once although it is saved with a fallback copy", async () => {
    const P = "http://schemas.openxmlformats.org/presentationml/2006/main", R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const box = `<p:sp><a:p><a:r><a:t>Equation total 100</a:t></a:r></a:p></p:sp>`;
    const parts: Record<string, string> = {
      "ppt/presentation.xml": `<p:presentation xmlns:p="${P}" xmlns:r="${R}"><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst></p:presentation>`,
      "ppt/_rels/presentation.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="${R}/slide" Target="slides/slide1.xml"/></Relationships>`,
      "ppt/slides/slide1.xml": `<p:sld xmlns:p="${P}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="urn:a14"><mc:AlternateContent><mc:Choice Requires="a14">${box}</mc:Choice><mc:Fallback>${box}</mc:Fallback></mc:AlternateContent></p:sld>`,
    };
    const result = await slideText({ text: async (name: string) => parts[name] } as unknown as OfficeZip, "work", 1, 20);
    expect(result.slides[0].text.match(/Equation total 100/g)).toHaveLength(1);
  });

  it("reads tracked moved text once, at its new place", async () => {
    const out = await wordText(word(`<w:p><w:moveFrom w:id="1">${run("Pay the supplier.")}</w:moveFrom></w:p><w:p>${run("Intro.")}</w:p><w:p><w:moveTo w:id="2">${run("Pay the supplier.")}</w:moveTo></w:p>`));
    expect(out).toBe("\nIntro.\nPay the supplier.\n");
  });

  it("keeps a non-breaking hyphen inside a number", async () => {
    expect(await wordText(word(`<w:p><w:r><w:t>Account 12</w:t><w:noBreakHyphen/><w:t>345</w:t></w:r></w:p>`))).toBe("Account 12-345\n");
  });

  it("keeps a line break inside a PowerPoint text box", async () => {
    const P = "http://schemas.openxmlformats.org/presentationml/2006/main", R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const parts: Record<string, string> = {
      "ppt/presentation.xml": `<p:presentation xmlns:p="${P}" xmlns:r="${R}"><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst></p:presentation>`,
      "ppt/_rels/presentation.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="${R}/slide" Target="slides/slide1.xml"/></Relationships>`,
      "ppt/slides/slide1.xml": `<p:sld xmlns:p="${P}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:p><a:r><a:t>Total 100</a:t></a:r><a:br/><a:r><a:t>2026 forecast</a:t></a:r></a:p></p:sld>`,
    };
    const result = await slideText({ text: async (name: string) => parts[name] } as unknown as OfficeZip, "work", 1, 20);
    expect(result.slides[0].text).toContain("Total 100\n2026 forecast");
  });

  it("escapes document delimiters before applying the output limit", () => {
    const result = documentText("<".repeat(600_000));
    expect(result.truncated).toBe(true);
    expect(result.wrapped.split("\n")[1]).not.toContain("<<<");
  });
});
