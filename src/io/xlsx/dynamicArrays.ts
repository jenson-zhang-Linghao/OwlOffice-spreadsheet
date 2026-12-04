import type { Sheet } from "../../model/Sheet";
import { xy2expr } from "../../shared/alphabet";

export const ARRAY_METADATA_PATH = "xl/metadata.xml";
export const ARRAY_METADATA_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml";

export const arrayMetadataXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
  + '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
  + '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>'
  + '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}">'
  + '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>'
  + '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>';

export function markArrayAnchors(xml: string, sheet: Sheet): string {
  const anchors = new Set(sheet.spills.entries().map(({ ri, ci }) => xy2expr(ci, ri)));
  return xml.replace(/<c\s+r="([A-Z]+\d+)"/g, (tag, address: string) => anchors.has(address) ? `${tag} cm="1"` : tag);
}
