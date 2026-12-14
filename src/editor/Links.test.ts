// What is typed into the link field becomes an address the way Word would make it.
import { expect, test } from "bun:test";
import { bookmarkName, bookmarkOf, linkAddress } from "./Links";

test("typed addresses get the missing scheme, everything else stays as typed", () => {
  expect(linkAddress(" example.com/page ")).toBe("https://example.com/page");
  expect(linkAddress("www.example.com")).toBe("https://www.example.com");
  expect(linkAddress("ana@example.com")).toBe("mailto:ana@example.com");
  for (const kept of ["https://example.com", "http://a.b", "mailto:a@b.co", "#chapter_2", "report.docx", "notes.docx#part", "/files/a", "just words"]) {
    expect(linkAddress(kept)).toBe(kept);
  }
});

test("bookmark names follow Word's rules", () => {
  expect(bookmarkName("  Chapter 2: results ")).toBe("Chapter_2_results");
  expect(bookmarkName("2nd part")).toBe("b_2nd_part");
  expect(bookmarkName("   ")).toBe("");
  expect(bookmarkOf("#the%20place")).toBe("the place");
  expect(bookmarkOf("https://example.com#x")).toBeNull();
});
