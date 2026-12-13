import { describe, expect, it } from "vitest";
import { boundedRead, boundedValues, coveredRange, MAX_SHEET_BYTES, rectangle, validateWrite } from "../src/sheets-range";

describe("sheet rectangle limits", () => {
  it("counts a finite rectangle including multi-letter columns", () => {
    expect(rectangle("$Z$2:$AB$4")).toEqual({ rows: 3, columns: 3, cells: 9 });
  });

  it.each(["A:A", "A1", "A0:B2", "B2:A1", "A1:B9007199254740992", "A1:B2!C3"])("rejects invalid rectangle %s", (address) => {
    expect(() => rectangle(address)).toThrow();
  });

  it("accepts exactly 1,000 cells and rejects more", () => {
    expect(validateWrite("A1:A1000", Array.from({ length: 1000 }, () => [0])).cells).toBe(1000);
    expect(() => validateWrite("A1:A1001", [])).toThrow("1,000-cell limit");
  });

  it("requires the supplied values to match every cell", () => {
    expect(() => validateWrite("A1:B2", [[1, 2], [3]])).toThrow("fill exactly");
    expect(validateWrite("A1:B2", [[1, "text"], [false, null]]).cells).toBe(4);
  });

  it("rejects non-finite numbers and oversized values", () => {
    expect(() => validateWrite("A1:A1", [[Infinity]])).toThrow("finite");
    expect(() => validateWrite("A1:A1", [["x".repeat(MAX_SHEET_BYTES)]])).toThrow("byte limit");
  });

  it("bounds reads to a finite rectangle at the requested origin", () => {
    expect(boundedRead("$Z$2:$AB$400")).toEqual({ range: "Z2:AB334", rows: 333, columns: 3, truncated: true });
    expect(boundedRead("A1:B2")).toEqual({ range: "A1:B2", rows: 2, columns: 2, truncated: false });
  });

  it("bounds returned rows, columns and bytes", () => {
    expect(boundedValues([[1, "text", false], [null, 2]], 1, 2)).toEqual({ values: [[1, "text"]], truncated: true });
    expect(boundedValues([["x".repeat(MAX_SHEET_BYTES)]], 1, 1)).toEqual({ values: [], truncated: true });
  });

  it("normalizes omitted rows, cells and nulls to blank cells", () => {
    expect(boundedValues([[1], [null, false]], 3, 2)).toEqual({ values: [[1, ""], ["", false], ["", ""]], truncated: false });
  });

  it("reports the covered rows, including no complete row", () => {
    expect(coveredRange("Z2:AB5", 2)).toBe("Z2:AB3");
    expect(coveredRange("Z2:AB5", 0)).toBe("");
    expect(() => coveredRange("Z2:AB5", 5)).toThrow();
  });
});
