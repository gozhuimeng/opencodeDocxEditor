import test from "node:test"
import assert from "node:assert/strict"
import { parseInline, parseMarkdown, tokensToText } from "../src/core/markdown.js"

test("parseInline handles emphasis, code, links, images, fields and math", () => {
  const tokens = parseInline("a **b** *c* ~~d~~ `e` [f](https://x.test) ![g](img.png){width=8cm height=5cm} {{page}}/{{pages}} $x^2$")
  const text = tokensToText(tokens)
  assert.match(text, /a b c d e f/)
  const bold = tokens.find((t) => t.type === "text" && t.text === "b")
  assert.equal(bold.marks.bold, true)
  const italic = tokens.find((t) => t.type === "text" && t.text === "c")
  assert.equal(italic.marks.italic, true)
  const strike = tokens.find((t) => t.type === "text" && t.text === "d")
  assert.equal(strike.marks.strike, true)
  const code = tokens.find((t) => t.type === "text" && t.text === "e")
  assert.equal(code.marks.code, true)
  const link = tokens.find((t) => t.type === "link")
  assert.equal(link.href, "https://x.test")
  const image = tokens.find((t) => t.type === "image")
  assert.equal(image.src, "img.png")
  assert.equal(image.width, "8cm")
  assert.equal(image.height, "5cm")
  const fields = tokens.filter((t) => t.type === "field").map((t) => t.instr)
  assert.deepEqual(fields, ["PAGE", "NUMPAGES"])
  const math = tokens.find((t) => t.type === "math")
  assert.equal(math.latex, "x^2")
})

test("parseInline keeps intra-word underscores and escapes literal characters", () => {
  const tokens = parseInline("snake_case_name and \\*not italic\\* and ***both***")
  const text = tokensToText(tokens)
  assert.equal(text, "snake_case_name and *not italic* and both")
  const both = tokens.find((t) => t.type === "text" && t.text === "both")
  assert.equal(both.marks.bold, true)
  assert.equal(both.marks.italic, true)
})

test("parseMarkdown parses headings, lists, tables, quotes, code, math, toc and pagebreak", () => {
  const md = [
    "# Title",
    "",
    "Paragraph line one",
    "line two",
    "",
    "- one",
    "- two",
    "  - nested",
    "",
    "1. first",
    "2. second",
    "",
    "| Name | Qty |",
    "| --- | ---: |",
    "| Apple | 2 |",
    "",
    "> quoted",
    "",
    "```js",
    "const x = 1",
    "```",
    "",
    "$$\\frac{a}{b}$$",
    "",
    "[TOC]",
    "",
    "\\pagebreak",
    "",
    "End",
  ].join("\n")
  const blocks = parseMarkdown(md)
  assert.deepEqual(
    blocks.map((b) => b.type),
    ["heading", "paragraph", "list", "table", "quote", "code", "math", "toc", "pagebreak", "paragraph"],
  )
  assert.equal(blocks[0].level, 1)
  assert.equal(tokensToText(blocks[1].tokens), "Paragraph line one line two")
  assert.equal(blocks[2].items.length, 5)
  assert.equal(blocks[2].items[2].level, 1)
  assert.equal(blocks[2].items[3].ordered, true)
  assert.equal(blocks[2].items[3].number, 1)
  assert.deepEqual(blocks[3].aligns, ["left", "right"])
  assert.equal(blocks[4].blocks[0].type, "paragraph")
  assert.equal(blocks[5].lang, "js")
  assert.match(blocks[5].text, /const x = 1/)
  assert.equal(blocks[6].latex, "\\frac{a}{b}")
})

test("parseMarkdown joins wrapped CJK lines without inserting spaces", () => {
  const blocks = parseMarkdown("这是第一行\n这是第二行\nand English\nwords")
  assert.equal(tokensToText(blocks[0].tokens), "这是第一行这是第二行 and English words")
})

test("parseMarkdown supports task lists and nested ordered lists", () => {
  const blocks = parseMarkdown("- [ ] todo\n- [x] done\n1. a\n   1. a1\n2. b")
  assert.equal(blocks.length, 1)
  const items = blocks[0].items
  assert.equal(items.length, 5)
  assert.equal(tokensToText(items[0].tokens), "☐ todo")
  assert.equal(tokensToText(items[1].tokens), "☑ done")
  assert.equal(items[2].ordered, true)
  assert.equal(items[3].level, 1)
  assert.equal(items[3].ordered, true)
  assert.equal(items[4].level, 0)
})
