import { describe, expect, it } from "vitest";
import { appendOfficeSlide, officeSlidePath } from "../src/office-slide-edit";
import { slideText } from "../src/office-read";
import { officeTemplate } from "../src/office-templates";
import { OfficeZip } from "../src/office-zip";

describe("presentation slide creation", () => {
  it("adds slides with the reader's relationship ids, content and existing layout", async () => {
    const initial = new OfficeZip(officeTemplate("presentation"));
    const first = await appendOfficeSlide(initial, "Title & more", "First <line>\nSecond");
    const once = new OfficeZip(initial.rewrite(first.changes));
    expect(await officeSlidePath(once, first.slideId)).toBe("ppt/slides/slide1.xml");
    expect(await once.text("ppt/slides/_rels/slide1.xml.rels")).toContain('../slideLayouts/slideLayout1.xml');
    const second = await appendOfficeSlide(once, "Another", "Body");
    const twice = new OfficeZip(once.rewrite(second.changes));
    const result = await slideText(twice, "sample", 1, 10);
    expect(result.slides.map(slide => slide.id)).toEqual([first.slideId, second.slideId]);
    expect(result.slides[0].text).toContain("Title & more");
    expect(result.slides[0].text).toContain("First <line>");
    expect(result.slides[1].text).toContain("Another");
    expect(await officeSlidePath(twice, second.slideId)).toBe("ppt/slides/slide2.xml");
    expect(await twice.text("ppt/presentation.xml")).toContain('cx="9144000" cy="6858000"');
  });

  it("rejects invalid text and missing slide ids", async () => {
    const zip = new OfficeZip(officeTemplate("presentation"));
    await expect(appendOfficeSlide(zip, "bad\u0000title", "body")).rejects.toThrow();
    await expect(officeSlidePath(zip, "rId99")).rejects.toThrow();
  });

  it("rejects a conflicting slide content type instead of overwriting it", async () => {
    const initial = new OfficeZip(officeTemplate("presentation"));
    const types = await initial.text("[Content_Types].xml");
    const edited = types.replace("</Types>", '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/xml"/></Types>');
    const zip = new OfficeZip(initial.rewrite(new Map([["[Content_Types].xml", edited]])));
    await expect(appendOfficeSlide(zip, "Title", "Body")).rejects.toThrow();
  });
});

it("rejects a text edit when two slide ids point at one part", async () => {
  const zip = new OfficeZip(officeTemplate("presentation"));
  const first = await appendOfficeSlide(zip, "One", "First");
  const once = new OfficeZip(zip.rewrite(first.changes));
  const second = await appendOfficeSlide(once, "Two", "Second");
  const path = "ppt/_rels/presentation.xml.rels";
  second.changes.set(path, second.changes.get(path)!.replace("slides/slide2.xml", "slides/slide1.xml"));
  const shared = new OfficeZip(once.rewrite(second.changes));
  await expect(officeSlidePath(shared, first.slideId)).rejects.toThrow(/ambiguous/);
});
