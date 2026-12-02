import { attr, childElements, firstChild, isTruthyAttribute, parseXmlPart } from './xlsx-xml';

export const sheetMetadataContentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml';
export const sheetMetadataRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata';

function parsePositiveOrZeroInt(raw: string | undefined): number | undefined {
  if (raw === undefined || !/^[0-9]+$/u.test(raw)) return undefined;
  const value = Number(raw);
  return Number.isSafeInteger(value) ? value : undefined;
}

/**
 * Reads `xl/metadata.xml` and returns the set of 1-based cell `cm` indices that mark
 * Excel 365 dynamic array formulas (`XLDAPR` metadata with `fDynamic="1"`).
 */
export function readDynamicArrayMetadata(bytes: Uint8Array | undefined): ReadonlySet<number> {
  const result = new Set<number>();
  if (!bytes) return result;
  const { root } = parseXmlPart(bytes, 'The XLSX metadata part');

  const xldaprTypes = new Set<number>();
  const metadataTypes = firstChild(root, 'metadataTypes');
  const typeElements = childElements(metadataTypes, 'metadataType');
  for (let index = 0; index < typeElements.length; index++) {
    if (attr(typeElements[index], 'name')?.toUpperCase() === 'XLDAPR') {
      xldaprTypes.add(index + 1);
    }
  }
  if (xldaprTypes.size === 0) return result;

  const dynamicFutureIndexes = new Set<number>();
  for (const future of childElements(root, 'futureMetadata')) {
    if (attr(future, 'name')?.toUpperCase() !== 'XLDAPR') continue;
    const blocks = childElements(future, 'bk');
    for (let index = 0; index < blocks.length; index++) {
      const extLst = firstChild(blocks[index], 'extLst');
      for (const ext of childElements(extLst, 'ext')) {
        for (const prop of childElements(ext, 'dynamicArrayProperties')) {
          if (isTruthyAttribute(prop, 'fDynamic')) {
            dynamicFutureIndexes.add(index);
          }
        }
      }
    }
  }
  if (dynamicFutureIndexes.size === 0) return result;

  const cellMetadata = firstChild(root, 'cellMetadata');
  const cellBlocks = childElements(cellMetadata, 'bk');
  for (let index = 0; index < cellBlocks.length; index++) {
    for (const rc of childElements(cellBlocks[index], 'rc')) {
      const t = parsePositiveOrZeroInt(attr(rc, 't'));
      const v = parsePositiveOrZeroInt(attr(rc, 'v'));
      if (t !== undefined && v !== undefined && xldaprTypes.has(t) && dynamicFutureIndexes.has(v)) {
        result.add(index + 1);
        break;
      }
    }
  }
  return result;
}

/** Emits standard minimal OOXML `xl/metadata.xml` for Excel 365 dynamic array formulas (`XLDAPR`). */
export function writeDynamicArrayMetadataXml(): string {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">' +
    '<metadataTypes count="1">' +
    '<metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" ' +
    'merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>' +
    '</metadataTypes>' +
    '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">' +
    '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>' +
    '</ext></extLst></bk></futureMetadata>' +
    '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>' +
    '</metadata>';
}
