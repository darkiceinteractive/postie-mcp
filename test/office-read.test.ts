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
  it("escapes document delimiters before applying the output limit", () => {
    const result = documentText("<".repeat(600_000));
    expect(result.truncated).toBe(true);
    expect(result.wrapped.split("\n")[1]).not.toContain("<<<");
  });
});
