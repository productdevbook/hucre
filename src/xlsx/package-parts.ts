import { xmlDocument, xmlSelfClose } from "../xml/writer"
import type { ZipWriter } from "../zip/writer"

export const WORKBOOK = "xl/workbook.xml"
export const STYLES = "xl/styles.xml"
export const THEME = "xl/theme/theme1.xml"
export const STRINGS = "xl/sharedStrings.xml"
export const MACROS = "xl/vbaProject.bin"
export const PERSONS = "xl/persons/person.xml"
export const CELL_IMAGES = "xl/cellimages.xml"
export const CORE = "docProps/core.xml"
export const APP = "docProps/app.xml"
export const CUSTOM = "docProps/custom.xml"

export const worksheetPath = (n: number): string => `xl/worksheets/sheet${n}.xml`
export const drawingPath = (n: number): string => `xl/drawings/drawing${n}.xml`
export const chartPath = (n: number): string => `xl/charts/chart${n}.xml`
export const commentsPath = (n: number): string => `xl/comments${n}.xml`
export const vmlPath = (n: number): string => `xl/drawings/vmlDrawing${n}.vml`
export const tablePath = (n: number): string => `xl/tables/table${n}.xml`
export const threadedPath = (n: number): string => `xl/threadedComments/threadedComment${n}.xml`
export const externalPath = (n: number): string => `xl/externalLinks/externalLink${n}.xml`
export const pivotPath = (n: number): string => `xl/pivotTables/pivotTable${n}.xml`
export const definitionPath = (n: number): string => `xl/pivotCache/pivotCacheDefinition${n}.xml`
export const recordsPath = (n: number): string => `xl/pivotCache/pivotCacheRecords${n}.xml`
export const slicerCachePath = (n: number): string => `xl/slicerCaches/slicerCache${n}.xml`
export const timelineCachePath = (n: number): string => `xl/timelineCaches/timelineCache${n}.xml`

const encoder = /* @__PURE__ */ new TextEncoder()

export function addXml(zip: ZipWriter, path: string, xml: string): void {
  zip.add(path, encoder.encode(xml))
}

export const OFFICE_RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
export const PACKAGE_RELS = "http://schemas.openxmlformats.org/package/2006/relationships"

export function relationship(id: string, type: string, target: string, external = false): string {
  return xmlSelfClose("Relationship", {
    Id: id,
    Type: type,
    Target: target,
    TargetMode: external ? "External" : undefined,
  })
}

export function relationshipsXml(children: string[]): string {
  return xmlDocument("Relationships", { xmlns: PACKAGE_RELS }, children)
}
