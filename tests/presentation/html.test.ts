import { describe, expect, test } from "vitest";
import { escapeHtml, sanitizeImageUrl, sanitizeUrl } from "../../apps/web/src/presentation/html.js";

describe("escapeHtml", () => {
  test("escapes markup-significant characters", () => {
    expect(escapeHtml('<img src=x onerror="alert(1)">')).toBe(
      "&lt;img src=x onerror=&quot;alert(1)&quot;&gt;",
    );
  });
});

describe("sanitizeUrl", () => {
  test("keeps relative URLs and common safe schemes", () => {
    expect(sanitizeUrl("/docs/page")).toBe("/docs/page");
    expect(sanitizeUrl("https://example.com/?q=1&x=2")).toBe("https://example.com/?q=1&x=2");
    expect(sanitizeUrl("http://localhost:8080")).toBe("http://localhost:8080");
    expect(sanitizeUrl("mailto:a@b.c")).toBe("mailto:a@b.c");
    expect(sanitizeUrl("tel:+1234567890")).toBe("tel:+1234567890");
  });

  test("rejects scriptable schemes, including obfuscated ones", () => {
    expect(sanitizeUrl("javascript:alert(1)")).toBe("");
    expect(sanitizeUrl("JavaScript:alert(1)")).toBe("");
    expect(sanitizeUrl("java\tscript:alert(1)")).toBe("");
    expect(sanitizeUrl("java\nscript:alert(1)")).toBe("");
    expect(sanitizeUrl("  javascript:alert(1)  ")).toBe("");
    expect(sanitizeUrl("vbscript:msgbox(1)")).toBe("");
    expect(sanitizeUrl("data:text/html,<script>alert(1)</script>")).toBe("");
    expect(sanitizeUrl("file:///etc/passwd")).toBe("");
  });
});

describe("sanitizeImageUrl", () => {
  test("allows http(s), relative and data:image/ sources", () => {
    expect(sanitizeImageUrl("https://example.com/a.png")).toBe("https://example.com/a.png");
    expect(sanitizeImageUrl("http://localhost:8080/a.png")).toBe("http://localhost:8080/a.png");
    expect(sanitizeImageUrl("/images/a.png")).toBe("/images/a.png");
    expect(sanitizeImageUrl("data:image/png;base64,iVBORw0KGgo=")).toBe(
      "data:image/png;base64,iVBORw0KGgo=",
    );
  });

  test("rejects scriptable or non-image data sources", () => {
    expect(sanitizeImageUrl("javascript:alert(1)")).toBe("");
    expect(sanitizeImageUrl("java\tscript:alert(1)")).toBe("");
    expect(sanitizeImageUrl("data:text/html,<script>alert(1)</script>")).toBe("");
    expect(sanitizeImageUrl("data:imagex/png;base64,x")).toBe("");
  });
});
