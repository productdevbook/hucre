import { expect, it } from "vitest"
import { parseXml, visitXmlChildren, type XmlElement } from "../src/xml/parser"
import { XmlError } from "../src/errors"

it("visits completed direct children in order with the same semantics as parseXml", () => {
  const xml = '  <root>text<x:item a="1"><t>A&amp;B</t></x:item> <item/>tail</root>'
  const items: XmlElement[] = []
  visitXmlChildren(xml, (item) => items.push(item))
  expect(items).toEqual(parseXml(xml).children.filter((child) => typeof child !== "string"))
})

it("delivers entries before the document ends and still rejects broken XML", () => {
  const tags: string[] = []
  expect(() => visitXmlChildren("<root><a/><b></root>", (item) => tags.push(item.tag))).toThrow(
    XmlError,
  )
  expect(tags).toEqual(["a"])
})
