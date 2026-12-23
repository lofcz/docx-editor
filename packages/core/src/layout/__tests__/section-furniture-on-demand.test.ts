// The first pages of an opening show one section. The headers and footers of the later sections
// (`w:headerReference`, ECMA-376 Part 1, 17.10.5) are laid out when a pass comes to them.

import { expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import {
  readOoxmlPackage,
  relationshipTargetIn,
  resolveHeaderFooterPartsBySection,
  resolveHeaderFooterResolutionBySection,
  type HeadlessDocumentView,
} from '@docx-editor.dev/core/store';
import { createDocumentFurnitureSource } from '../document-furniture-source.ts';
import { layoutDocumentView } from '../document-layout-coordinator.ts';
import { createDocumentLinkProjectors } from '../document-link-projector.ts';
import { createFixedMeasurer } from '../fixed-measurer.ts';
import { createParagraphLayoutCache } from '../layout-cache.ts';
import { createLayoutSession } from '../layout-session.ts';
import { measuredParagraphTestRecorder } from '../paragraph-break-request.ts';
import type { PendingLine } from '../pending-line.ts';
import type { SemanticLayout } from '../semantic-records.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const SECTIONS = Array.from({ length: 12 }, (_, at) => at + 1);

function viewOf(headerText: (section: number) => string): HeadlessDocumentView {
  const p = (text: string, pPr = '') =>
    `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const sectPr = (section: number) =>
    `<w:sectPr><w:headerReference w:type="default" r:id="rId${section}"/></w:sectPr>`;
  const body = SECTIONS.map(
    (section) =>
      Array.from({ length: 9 }, (_, at) => p(`section ${section} line ${at}`)).join('') +
      (section === SECTIONS.length ? sectPr(section) : p('its end', sectPr(section)))
  ).join('');
  const list = (each: (section: number) => string) => SECTIONS.map(each).join('');
  const loaded = readOoxmlPackage(
    zipSync({
      '[Content_Types].xml': strToU8(
        `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
          `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/>` +
          list(
            (at) => `<Override PartName="/word/header${at}.xml" ContentType="${WML}.header+xml"/>`
          ) +
          '</Types>'
      ),
      '_rels/.rels': strToU8(
        `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
      ),
      'word/_rels/document.xml.rels': strToU8(
        `<Relationships xmlns="${REL}">` +
          list(
            (at) => `<Relationship Id="rId${at}" Type="${R}/header" Target="header${at}.xml"/>`
          ) +
          '</Relationships>'
      ),
      'word/document.xml': strToU8(
        `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`
      ),
      ...Object.fromEntries(
        SECTIONS.map((at) => [
          `word/header${at}.xml`,
          strToU8(`<w:hdr xmlns:w="${W}">${headerText(at)}</w:hdr>`),
        ])
      ),
    })
  );
  if (!loaded.ok) throw new Error(loaded.reason);
  const pkg = loaded.package;
  return {
    part: () => pkg.parts.get(pkg.mainDocumentPart)!,
    currentPackage: () => pkg,
    packageRevision: () => 0,
    stylesRoot: () => null,
    numberingRoot: () => null,
    settingsRoot: () => null,
    documentThemeFonts: () => ({ major: null, minor: null }),
    documentProperties: () => ({}),
    headerFooterPartsBySection: () => resolveHeaderFooterPartsBySection(pkg),
    headerFooterResolutionBySection: () => resolveHeaderFooterResolutionBySection(pkg),
    relationshipTarget: (id) => relationshipTargetIn(pkg, pkg.mainDocumentPart, id),
  };
}

/** Lays `view` out again and again in one session, as an opening does. */
function openingOf(view: HeadlessDocumentView) {
  const measurer = createFixedMeasurer(6, 14);
  const cache = createParagraphLayoutCache<readonly PendingLine[]>();
  const linkProjectors = createDocumentLinkProjectors(view);
  const shared = { view, measurer, producer: 'opening', cache, linkProjectors };
  const furniture = createDocumentFurnitureSource(shared);
  const session = createLayoutSession();
  return (bodyBlockLimit?: number): SemanticLayout =>
    layoutDocumentView({ ...shared, revision: 1, furniture, session, bodyBlockLimit } as Parameters<
      typeof layoutDocumentView
    >[0]);
}

const headerText = (section: number) =>
  Array.from(
    { length: section },
    (_, at) => `<w:p><w:r><w:t>header ${section} ${at}</w:t></w:r></w:p>`
  ).join('');
const headersOf = (layout: SemanticLayout) =>
  layout.pages.map(({ header, fragments, contentBox }) => ({
    header: JSON.stringify(header?.fragments),
    top: contentBox.y,
    first: JSON.stringify(fragments[0]),
  }));

test('a pass lays out the headers of the sections that it comes to', () => {
  const view = viewOf(headerText);
  const layout = openingOf(view);
  const recorder = measuredParagraphTestRecorder();
  const headersMeasured = (): number[] => {
    const parts = recorder.paragraphIds.map((id) => /header(\d+)\.xml/.exec(id)?.[1]);
    return [...new Set(parts.filter((part) => part !== undefined).map(Number))].sort(
      (a, b) => a - b
    );
  };
  try {
    const first = layout(5);
    expect(first.pages[0]!.header).toBeDefined();
    expect(headersMeasured().length).toBeLessThanOrEqual(2);
    const whole = layout();
    expect(headersMeasured()).toEqual(SECTIONS);
    expect(headersOf(whole)).toEqual(headersOf(openingOf(view)()));
  } finally {
    recorder.dispose();
  }
});
