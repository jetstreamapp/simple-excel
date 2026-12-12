import { XlsxError } from '../errors';
import { asciiLowerCase } from '../internal/ascii-case';
import type { WorkbookProperties } from '../types';
import { escapeAttr, escapeText } from '../xml/escape';
import { NamespaceScope } from '../xml/namespace-scope';
import { XmlTokenizer } from '../xml/tokenizer';

const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const SPREADSHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const CONTENT_TYPES_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const PACKAGE_RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CORE_PROPERTIES_REL_TYPE = `${PACKAGE_RELS_NS}/metadata/core-properties`;
const EXTENDED_PROPERTIES_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
const DOC_PROPS_VTYPES_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes';
const CORE_PROPERTIES_NS = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';

const SPREADSHEET_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
const APPLICATION_NAME = 'simple-excel';

/** `A1:C12` as the absolute `$A$1:$C$12` a defined name needs. */
const CELL_REF = /^\$?([A-Za-z]+)\$?([0-9]+)$/;

export interface SheetPartInfo {
  readonly name: string;
  /** 1-based, stable id in workbook.xml. */
  readonly sheetId: number;
  /** Relationship id, `rId<n>`. */
  readonly relId: string;
  /** Part name relative to `xl/` (`worksheets/sheet1.xml`). */
  readonly path: string;
  readonly hidden: boolean;
  /** Present when the sheet has an autofilter (emits the `_xlnm._FilterDatabase` defined name). */
  readonly autoFilterRange?: string;
}

// ---- writers (all sync, all return complete XML documents) ---------------------------------------------------------

/**
 * Every SpreadsheetML part needs an `Override`: the `xml` `Default` maps them to generic `application/xml`, and Excel
 * then fails to find the sheets (primer 2.3).
 */
export function contentTypesXml(sheets: readonly SheetPartInfo[], hasSharedStrings: boolean): string {
  const parts: string[] = [
    XML_DECLARATION,
    `<Types xmlns="${CONTENT_TYPES_NS}">`,
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '<Default Extension="xml" ContentType="application/xml"/>',
    override('/xl/workbook.xml', `${SPREADSHEET_CONTENT_TYPE}.sheet.main+xml`),
  ];
  for (const sheet of sheets) {
    parts.push(override(`/xl/${sheet.path}`, `${SPREADSHEET_CONTENT_TYPE}.worksheet+xml`));
  }
  parts.push(override('/xl/styles.xml', `${SPREADSHEET_CONTENT_TYPE}.styles+xml`));
  if (hasSharedStrings) {
    parts.push(override('/xl/sharedStrings.xml', `${SPREADSHEET_CONTENT_TYPE}.sharedStrings+xml`));
  }
  parts.push(override('/docProps/core.xml', 'application/vnd.openxmlformats-package.core-properties+xml'));
  parts.push(override('/docProps/app.xml', 'application/vnd.openxmlformats-officedocument.extended-properties+xml'));
  parts.push('</Types>');
  return parts.join('');
}

export function rootRelsXml(): string {
  return [
    XML_DECLARATION,
    `<Relationships xmlns="${PACKAGE_RELS_NS}">`,
    relationship('rId1', `${OFFICE_REL_NS}/officeDocument`, 'xl/workbook.xml'),
    relationship('rId2', CORE_PROPERTIES_REL_TYPE, 'docProps/core.xml'),
    relationship('rId3', `${OFFICE_REL_NS}/extended-properties`, 'docProps/app.xml'),
    '</Relationships>',
  ].join('');
}

export function workbookXml(sheets: readonly SheetPartInfo[], date1904: boolean): string {
  const parts: string[] = [XML_DECLARATION, `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">`];
  if (date1904) {
    parts.push('<workbookPr date1904="1"/>');
  }
  // `activeTab` defaults to 0, which Excel repairs when sheet 0 is hidden, so point it at the first visible sheet.
  const activeTab = sheets.findIndex(sheet => !sheet.hidden);
  const activeTabAttribute = activeTab > 0 ? ` activeTab="${activeTab}"` : '';
  parts.push(
    `<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="20000" windowHeight="10000"${activeTabAttribute}/></bookViews>`,
  );

  parts.push('<sheets>');
  for (const sheet of sheets) {
    const state = sheet.hidden ? ' state="hidden"' : '';
    parts.push(`<sheet name="${escapeAttr(sheet.name)}" sheetId="${sheet.sheetId}"${state} r:id="${escapeAttr(sheet.relId)}"/>`);
  }
  parts.push('</sheets>');

  const definedNames = filterDatabaseNames(sheets);
  if (definedNames !== '') {
    parts.push(`<definedNames>${definedNames}</definedNames>`);
  }
  parts.push('</workbook>');
  return parts.join('');
}

/**
 * Sheet relationship ids come from the caller; styles and shared strings take the two ids after the highest sheet id,
 * so the facade must reserve `rId1..rIdN` for the sheets and leave `rId(N+1)` (styles) and `rId(N+2)` (sst) free.
 */
export function workbookRelsXml(sheets: readonly SheetPartInfo[], hasSharedStrings: boolean): string {
  let highestRelNumber = 0;
  const parts: string[] = [XML_DECLARATION, `<Relationships xmlns="${PACKAGE_RELS_NS}">`];
  for (const sheet of sheets) {
    highestRelNumber = Math.max(highestRelNumber, relIdNumber(sheet.relId));
    parts.push(relationship(sheet.relId, `${OFFICE_REL_NS}/worksheet`, sheet.path));
  }
  parts.push(relationship(`rId${highestRelNumber + 1}`, `${OFFICE_REL_NS}/styles`, 'styles.xml'));
  if (hasSharedStrings) {
    parts.push(relationship(`rId${highestRelNumber + 2}`, `${OFFICE_REL_NS}/sharedStrings`, 'sharedStrings.xml'));
  }
  parts.push('</Relationships>');
  return parts.join('');
}

/** `docProps/core.xml`; `now` is the created/modified timestamp (fixed when deterministic). */
export function coreXml(properties: WorkbookProperties, now: Date): string {
  const parts: string[] = [
    XML_DECLARATION,
    `<cp:coreProperties xmlns:cp="${CORE_PROPERTIES_NS}" xmlns:dc="http://purl.org/dc/elements/1.1/"` +
      ' xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/"' +
      ' xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">',
  ];
  if (properties.title !== undefined) {
    parts.push(`<dc:title>${escapeText(properties.title)}</dc:title>`);
  }
  parts.push(`<dc:creator>${escapeText(properties.creator ?? APPLICATION_NAME)}</dc:creator>`);
  parts.push(`<dcterms:created xsi:type="dcterms:W3CDTF">${w3cdtf(properties.created ?? now)}</dcterms:created>`);
  parts.push(`<dcterms:modified xsi:type="dcterms:W3CDTF">${w3cdtf(now)}</dcterms:modified>`);
  parts.push('</cp:coreProperties>');
  return parts.join('');
}

export function appXml(sheets: readonly SheetPartInfo[]): string {
  const parts: string[] = [
    XML_DECLARATION,
    `<Properties xmlns="${EXTENDED_PROPERTIES_NS}" xmlns:vt="${DOC_PROPS_VTYPES_NS}">`,
    `<Application>${APPLICATION_NAME}</Application>`,
    '<HeadingPairs><vt:vector size="2" baseType="variant">' +
      `<vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>${sheets.length}</vt:i4></vt:variant>` +
      '</vt:vector></HeadingPairs>',
    `<TitlesOfParts><vt:vector size="${sheets.length}" baseType="lpstr">`,
  ];
  for (const sheet of sheets) {
    parts.push(`<vt:lpstr>${escapeText(sheet.name)}</vt:lpstr>`);
  }
  parts.push('</vt:vector></TitlesOfParts>', '</Properties>');
  return parts.join('');
}

function override(partName: string, contentType: string): string {
  return `<Override PartName="${escapeAttr(partName)}" ContentType="${contentType}"/>`;
}

function relationship(id: string, type: string, target: string): string {
  return `<Relationship Id="${escapeAttr(id)}" Type="${type}" Target="${escapeAttr(target)}"/>`;
}

function relIdNumber(relId: string): number {
  const parsed = Number.parseInt(relId.replace(/^rId/i, ''), 10);
  return Number.isFinite(parsed) ? parsed : 0;
}

/**
 * ISO 8601 to the second, the way every producer writes `dcterms:created` (fractions make some readers stumble).
 * Only years 1-9999 have that four-digit form; `toISOString` spells the rest `+010000-...` or throws, so they are
 * refused here rather than written as a timestamp openpyxl rejects (EC-DOCPROPS-CREATED-RANGE).
 */
function w3cdtf(date: Date): string {
  const year = date.getUTCFullYear();
  if (!(year >= 1 && year <= 9999)) {
    throw new XlsxError(
      'WRITER_STATE',
      `${String(date)} cannot be written as a document timestamp; use a date between the years 1 and 9999.`,
      {
        date,
      },
    );
  }
  return `${date.toISOString().slice(0, 19)}Z`;
}

/** `'Create Accounts'` - a defined name always quotes the sheet name, with embedded apostrophes doubled. */
function quoteSheetName(name: string): string {
  return `'${name.replaceAll("'", "''")}'`;
}

function absoluteRef(ref: string): string {
  const match = CELL_REF.exec(ref.trim());
  const column = match?.[1];
  const row = match?.[2];
  if (column === undefined || row === undefined) {
    throw new XlsxError('WRITER_STATE', `"${ref}" is not a cell reference like A1.`, { ref });
  }
  return `$${column.toUpperCase()}$${row}`;
}

function absoluteRange(range: string): string {
  const [start, end] = range.split(':');
  if (start === undefined || end === undefined) {
    throw new XlsxError('WRITER_STATE', `"${range}" is not a range like A1:C12.`, { range });
  }
  return `${absoluteRef(start)}:${absoluteRef(end)}`;
}

/** Excel records an autofilter as a hidden `_xlnm._FilterDatabase` name scoped to the sheet's position. */
function filterDatabaseNames(sheets: readonly SheetPartInfo[]): string {
  let definedNames = '';
  for (const [index, sheet] of sheets.entries()) {
    if (sheet.autoFilterRange === undefined) {
      continue;
    }
    const target = `${quoteSheetName(sheet.name)}!${absoluteRange(sheet.autoFilterRange)}`;
    definedNames += `<definedName name="_xlnm._FilterDatabase" localSheetId="${index}" hidden="1">${escapeText(target)}</definedName>`;
  }
  return definedNames;
}

// ---- readers -------------------------------------------------------------------------------------------------------

/**
 * The reader's default `limits.maxEntries`. Every `<sheet>`, `<Relationship>` and `<Override>` names a zip entry, so a
 * part holding more of them than the archive may hold entries is a flood rather than a workbook
 * (EC-PACKAGE-ELEMENT-FLOOD); it is refused before the list it builds can exhaust memory.
 */
export const DEFAULT_MAX_PACKAGE_ENTRIES: number = 10_000;

/** Throw once a package part lists more than `maxEntries` elements of one kind. */
function checkElementCount(count: number, maxEntries: number, element: string, partKind: string): void {
  if (count > maxEntries) {
    throw new XlsxError(
      'LIMIT_EXCEEDED',
      `This file's ${partKind} lists more than ${maxEntries} <${element}> elements, more than a workbook can hold, so it was not read.`,
      { element, maxEntries },
    );
  }
}

export interface Relationship {
  readonly id: string;
  /** Type URI; compare with `relTypeIs` so Strict and Transitional URIs both match. */
  readonly type: string;
  /** Resolved zip entry name (relative to the package root, no leading slash, slashes normalized). */
  readonly target: string;
  readonly external: boolean;
}

/** The directory of a part with the trailing slash a join needs: `'xl'` and `'xl/'` both mean `'xl/'`. */
function directoryOf(basePath: string): string {
  if (basePath === '' || basePath.endsWith('/')) {
    return basePath;
  }
  return `${basePath}/`;
}

/**
 * Resolve a relationship target to a zip entry name (primer 2.4): backslashes become slashes
 * (EC-BACKSLASH-REL-TARGETS), a leading slash means the target is a package-root part name
 * (EC-ABSOLUTE-REL-TARGETS), anything else is relative to the source part's folder, and `.`/`..` segments collapse
 * so `../comments1.xml` from `xl/worksheets/` lands on `xl/comments1.xml`.
 */
function resolveRelationshipTarget(target: string, basePath: string): string {
  // A relationship with no target names no part; resolving it would produce the source folder, which is not one.
  if (target === '') {
    return '';
  }
  const slashed = target.includes('\\') ? target.replaceAll('\\', '/') : target;
  const combined = slashed.startsWith('/') ? slashed : `${directoryOf(basePath)}${slashed}`;
  const segments: string[] = [];
  for (const segment of combined.split('/')) {
    // Empty segments come from a leading, trailing or doubled slash; zip entry names never have any of those.
    if (segment === '' || segment === '.') {
      continue;
    }
    if (segment === '..') {
      segments.pop();
      continue;
    }
    segments.push(segment);
  }
  return segments.join('/');
}

/**
 * Parse a `.rels` part; `basePath` is the directory of the source part (`'xl/'` for workbook rels, `''` for root).
 * More than `maxEntries` relationships is `LIMIT_EXCEEDED` (EC-PACKAGE-ELEMENT-FLOOD).
 */
export function parseRels(xml: string, basePath: string, maxEntries: number = DEFAULT_MAX_PACKAGE_ENTRIES): Relationship[] {
  const relationships: Relationship[] = [];
  const tokenizer = new XmlTokenizer({
    start(name: string): void {
      if (name !== 'Relationship') {
        return;
      }
      checkElementCount(relationships.length + 1, maxEntries, 'Relationship', 'relationship part');
      const target = tokenizer.attr('Target') ?? '';
      const external = tokenizer.attr('TargetMode') === 'External';
      relationships.push({
        id: tokenizer.attr('Id') ?? '',
        type: tokenizer.attr('Type') ?? '',
        // An external target is a URI (a hyperlink, a linked workbook), never a part: it is kept exactly as written.
        target: external ? target : resolveRelationshipTarget(target, basePath),
        external,
      });
    },
    text(): void {},
    end(): void {},
  });
  tokenizer.push(xml);
  tokenizer.end();
  return relationships;
}

/**
 * The namespaces the standard's relationship types live in: Transitional, Strict (EC-STRICT-NAMESPACES) and OPC's.
 * A type that merely ends the same way in any other namespace (`urn:x/relationships/officeDocument`) is a custom
 * relationship: Excel ignores it, so it must not choose the workbook, styles or shared-string part here either
 * (EC-REL-TYPE-FOREIGN-NAMESPACE).
 */
const RELATIONSHIP_TYPE_BASES: readonly string[] = [
  `${OFFICE_REL_NS}/`,
  'http://purl.oclc.org/ooxml/officeDocument/relationships/',
  // The package's own types (`metadata/core-properties`, `metadata/thumbnail`), the same in both families.
  `${PACKAGE_RELS_NS}/`,
];

/** True when a relationship type is `<suffix>` in one of the standard's relationship namespaces. */
export function relTypeIs(type: string, suffix: string): boolean {
  for (const base of RELATIONSHIP_TYPE_BASES) {
    if (type.length === base.length + suffix.length && type.startsWith(base) && type.endsWith(suffix)) {
      return true;
    }
  }
  return false;
}

export interface ContentTypes {
  readonly defaults: ReadonlyMap<string, string>;
  readonly overrides: ReadonlyMap<string, string>;
  /** Content type for a part name, via override (exact name, then without ASCII case) then default extension. */
  typeOf(partName: string): string | undefined;
}

/** Zip entry names have no leading slash, `[Content_Types].xml` part names do; both spellings must look the same. */
function normalizePartName(partName: string): string {
  return partName.startsWith('/') ? partName.slice(1) : partName;
}

/** The lower-cased extension of a part name without the dot, or `''` when it has none (`xl/metadata`). */
function extensionOf(partName: string): string {
  const lastDot = partName.lastIndexOf('.');
  if (lastDot < 0 || lastDot < partName.lastIndexOf('/')) {
    return '';
  }
  return partName.slice(lastDot + 1).toLowerCase();
}

/** More than `maxEntries` `<Default>` or `<Override>` elements is `LIMIT_EXCEEDED` (EC-PACKAGE-ELEMENT-FLOOD). */
export function parseContentTypes(xml: string, maxEntries: number = DEFAULT_MAX_PACKAGE_ENTRIES): ContentTypes {
  const defaults = new Map<string, string>();
  const overrides = new Map<string, string>();
  // Elements, not map sizes: a flood of one repeated name builds nothing, but it still costs a callback each.
  let defaultCount = 0;
  let overrideCount = 0;
  const tokenizer = new XmlTokenizer({
    start(name: string): void {
      if (name === 'Default') {
        checkElementCount(++defaultCount, maxEntries, 'Default', 'content-type part');
        const extension = tokenizer.attr('Extension');
        const contentType = tokenizer.attr('ContentType');
        if (extension !== undefined && extension !== '' && contentType !== undefined) {
          const withoutDot = extension.startsWith('.') ? extension.slice(1) : extension;
          defaults.set(withoutDot.toLowerCase(), contentType);
        }
        return;
      }
      if (name === 'Override') {
        checkElementCount(++overrideCount, maxEntries, 'Override', 'content-type part');
        const partName = tokenizer.attr('PartName');
        const contentType = tokenizer.attr('ContentType');
        if (partName !== undefined && contentType !== undefined) {
          overrides.set(normalizePartName(partName), contentType);
        }
      }
    },
    text(): void {},
    end(): void {},
  });
  tokenizer.push(xml);
  tokenizer.end();

  /** Part names compare without ASCII case (EC-PART-NAME-CASE); built on the first lookup the exact name misses. */
  let overridesByFoldedName: Map<string, string> | undefined;
  function foldedOverride(normalized: string): string | undefined {
    if (overridesByFoldedName === undefined) {
      overridesByFoldedName = new Map();
      for (const [partName, contentType] of overrides) {
        const folded = asciiLowerCase(partName);
        if (!overridesByFoldedName.has(folded)) {
          overridesByFoldedName.set(folded, contentType);
        }
      }
    }
    return overridesByFoldedName.get(asciiLowerCase(normalized));
  }

  return {
    defaults,
    overrides,
    typeOf(partName: string): string | undefined {
      const normalized = normalizePartName(partName);
      return overrides.get(normalized) ?? foldedOverride(normalized) ?? defaults.get(extensionOf(normalized));
    },
  };
}

export interface WorkbookSheetEntry {
  readonly name: string;
  readonly sheetId: number;
  readonly relId: string;
  readonly state: 'visible' | 'hidden' | 'veryHidden';
}

export interface ParsedWorkbook {
  readonly sheets: readonly WorkbookSheetEntry[];
  readonly date1904: boolean;
}

/** Apache POI spells xsd:booleans `true`/`false` where Excel writes `1`/`0` (EC-POI-BOOLEAN-ATTRIBUTE-SPELLING). */
function isTrueAttribute(value: string | undefined): boolean {
  return value === '1' || value?.toLowerCase() === 'true';
}

function parseSheetState(state: string | undefined): WorkbookSheetEntry['state'] {
  switch (state?.toLowerCase()) {
    case 'hidden':
      return 'hidden';
    case 'veryhidden':
      return 'veryHidden';
    default:
      return 'visible';
  }
}

/** The workbook part's root element; a package whose main part has another root is not a spreadsheet. */
const WORKBOOK_ROOT = 'workbook';
/** `<workbookPr>` and `<sheets>` are children of the root, `<sheet>` a child of `<sheets>`. */
const WORKBOOK_CHILD_DEPTH = 2;

/**
 * More than `maxEntries` sheets is `LIMIT_EXCEEDED` (EC-PACKAGE-ELEMENT-FLOOD): each one needs a part of its own.
 *
 * Only the workbook's own elements count: `<workbookPr>` and `<sheets>` directly under the root and `<sheet>` directly
 * under `<sheets>`, each in the root's namespace. The same local names inside an `<extLst>` payload, or in another
 * namespace that `mc:Ignorable` lets Excel skip, are not sheets (EC-FOREIGN-NAMESPACE-ELEMENTS): reading them would
 * show an importer sheets, or a date system, that Excel never shows. A main part whose root is not `<workbook>` (a
 * Word or PowerPoint document whose content type did not give it away) is `NOT_XLSX`.
 */
export function parseWorkbook(xml: string, maxEntries: number = DEFAULT_MAX_PACKAGE_ENTRIES): ParsedWorkbook {
  const sheets: WorkbookSheetEntry[] = [];
  let date1904 = false;
  const namespaces = new NamespaceScope();
  let rootNamespace = '';
  /** The child of the root the scan is inside, `''` when it is not one of the workbook's own. */
  let collection = '';
  const tokenizer = new XmlTokenizer({
    start(name: string): void {
      const namespace = namespaces.enter(tokenizer);
      const depth = tokenizer.depth;
      if (depth === 1) {
        if (name !== WORKBOOK_ROOT) {
          throw new XlsxError(
            'NOT_XLSX',
            `The main part of this file is a <${name}> document, not a workbook, so it is not an .xlsx workbook. Put your data in a workbook and save it as .xlsx.`,
            { format: 'zip', root: name },
          );
        }
        rootNamespace = namespace;
        return;
      }
      if (depth === WORKBOOK_CHILD_DEPTH) {
        collection = namespace === rootNamespace ? name : '';
        if (collection === 'workbookPr') {
          date1904 = isTrueAttribute(tokenizer.attr('date1904'));
        }
        return;
      }
      // `<sheet>` also appears under `customWorkbookViews` and vendor `extLst` blocks, where it is not a sheet entry.
      if (depth !== WORKBOOK_CHILD_DEPTH + 1 || name !== 'sheet' || collection !== 'sheets' || namespace !== rootNamespace) {
        return;
      }
      checkElementCount(sheets.length + 1, maxEntries, 'sheet', 'workbook part');
      const sheetId = Number.parseInt(tokenizer.attr('sheetId') ?? '', 10);
      sheets.push({
        name: tokenizer.attr('name') ?? '',
        // `sheetId` is an identity, not an index; when it is missing, position + 1 is what Excel would have written.
        sheetId: Number.isFinite(sheetId) ? sheetId : sheets.length + 1,
        // The tokenizer strips prefixes, so `r:id` arrives as `id`. Empty lets the caller fall back to sheet<N>.xml.
        relId: tokenizer.attr('id') ?? '',
        state: parseSheetState(tokenizer.attr('state')),
      });
    },
    text(): void {},
    end(): void {
      namespaces.leave();
    },
  });
  tokenizer.push(xml);
  tokenizer.end();
  return { sheets, date1904 };
}
