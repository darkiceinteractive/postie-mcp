import { describe, expect, it } from "vitest";
import { appendWordText, replaceOfficeText } from "../src/office-text-edit";

const w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const a = "http://schemas.openxmlformats.org/drawingml/2006/main";
const p = "http://schemas.openxmlformats.org/presentationml/2006/main";
const doc = (body: string) => `<x:document xmlns:x="${w}"><x:body>${body}</x:body></x:document>`;

describe("Office text editing", () => {
  it("replaces only text content and preserves other XML", () => {
    const input = doc('<x:p><x:r><x:rPr><x:b/></x:rPr><x:t>A &amp; B A</x:t></x:r></x:p><x:sectPr/>');
    const result = replaceOfficeText(input, "word", "A", " <& ");
    expect(result.count).toBe(2);
    expect(result.xml).toBe(doc('<x:p><x:r><x:rPr><x:b/></x:rPr><x:t xml:space="preserve"> &lt;&amp;  &amp; B  &lt;&amp; </x:t></x:r></x:p><x:sectPr/>'));
  });
  it("supports drawing text with namespace aliases and default whitespace", () => {
    const input = `<p:sld xmlns:p="${p}" xmlns:d="${a}"><d:p><d:r><d:t xml:space='default'>old</d:t></d:r></d:p></p:sld>`;
    expect(replaceOfficeText(input, "slide", "old", " new ")).toEqual({ xml: input.replace("xml:space='default'>old", 'xml:space="preserve"> new '), count: 1 });
  });
  it("rejects matches spanning runs and does not match across breaks", () => {
    expect(() => replaceOfficeText(doc('<x:p><x:r><x:t>hel</x:t></x:r><x:r><x:t>lo</x:t></x:r></x:p>'), "word", "hello", "hi")).toThrow();
    const input = doc('<x:p><x:r><x:t>hel</x:t><x:br/><x:t>lo</x:t><x:t/></x:r></x:p>');
    expect(replaceOfficeText(input, "word", "hello", "hi")).toEqual({ xml: input, count: 0 });
  });
  it("rejects tracked changes, fields, hidden text, illegal characters and unsupported text forms", () => {
    for (const content of ['<x:ins><x:p><x:r><x:t>old</x:t></x:r></x:p></x:ins>', '<x:p><x:r><x:fldChar/></x:r></x:p>', '<x:p><x:r><x:rPr><x:vanish/></x:rPr><x:t>old</x:t></x:r></x:p>', '<x:p><x:r><x:t><![CDATA[old]]></x:t></x:r></x:p>']) {
      expect(() => replaceOfficeText(doc(content), "word", "old", "new")).toThrow();
    }
    expect(() => replaceOfficeText(doc("<x:p/>"), "word", "x", "\u0001")).toThrow();
  });
  it("appends escaped paragraphs and tabs before final section properties", () => {
    const input = doc('<x:p/><x:sectPr><x:pgSz/></x:sectPr>');
    expect(appendWordText(input, "a & b\n c\td")).toBe(doc('<x:p/><x:p><x:r><x:t xml:space="preserve">a &amp; b</x:t></x:r></x:p><x:p><x:r><x:t xml:space="preserve"> c</x:t></x:r><x:r><x:tab/></x:r><x:r><x:t xml:space="preserve">d</x:t></x:r></x:p><x:sectPr><x:pgSz/></x:sectPr>'));
  });
  it("rejects malformed XML and section properties followed by body content", () => {
    expect(() => appendWordText(doc("<x:sectPr/><x:p/>"), "text")).toThrow();
    expect(() => appendWordText("<broken>", "text")).toThrow();
  });
  it("preserves encoded carriage returns when a run is rewritten", () => {
    const input = doc('<x:p><x:r><x:t>A&#13;B&#xD;C</x:t></x:r></x:p>');
    const result = replaceOfficeText(input, "word", "B", "changed");
    expect(result.xml).toContain("A&#13;changed&#13;C");
    expect(result.xml).not.toContain("\r");
  });
  it("handles many separate runs without changing match counts or formatting", () => {
    const run = '<x:r><x:t>hit</x:t></x:r>';
    const input = doc(`<x:p>${run.repeat(2500)}</x:p>`);
    const result = replaceOfficeText(input, "word", "hit", "yes");
    expect(result.count).toBe(2500);
    expect(result.xml).toBe(doc(`<x:p>${'<x:r><x:t>yes</x:t></x:r>'.repeat(2500)}</x:p>`));
  });
  it("bounds matches and UTF-8 and escaped output before constructing it", () => {
    const repeated = doc(`<x:p><x:r><x:t>${"a".repeat(10001)}</x:t></x:r></x:p>`);
    expect(() => replaceOfficeText(repeated, "word", "a", "b")).toThrow(/limit/);
    const input = doc(`<x:p><x:r><x:t>${"a".repeat(9000)}</x:t></x:r></x:p>`);
    expect(() => replaceOfficeText(input, "word", "a", "&".repeat(30))).toThrow(/limit/);
    expect(() => appendWordText(doc("<x:p/>"), "&".repeat(200_000))).toThrow(/limit/);
    expect(() => appendWordText(doc("<x:p/>"), "💧".repeat(250_000))).toThrow(/limit/);
    expect(() => appendWordText(doc("<x:p/>"), "\t".repeat(10_001))).toThrow(/limit/);
    expect(() => appendWordText(doc("<x:p/>"), "\n".repeat(10_001))).toThrow(/limit/);
  });
  it("rejects malformed characters including decoded numeric entities", () => {
    expect(() => replaceOfficeText(doc("<x:p><x:r><x:t>a&#1;b</x:t></x:r></x:p>"), "word", "a", "b")).toThrow();
    expect(() => appendWordText(doc("<x:p/>"), "\ud800")).toThrow();
    expect(() => replaceOfficeText(doc("<x:p/>"), "word", "x", "\udfff")).toThrow();
  });
});
