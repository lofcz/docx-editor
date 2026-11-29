import type { OoxmlElement, OoxmlPart } from '@docx-editor.dev/core/store';
import { contentControlContextToken } from './content-control-boundary-layout.ts';
import { documentProjectionInputs } from './document-property-context.ts';
import { tocCodeRanges } from './field-code-toc.ts';
import { withDrawingSourceOrder } from './inline-drawing-source.ts';
import { withResolvedListItems, withResolvedListItemsForSession } from './list-resolve.ts';
import { enumerateDocumentSectionsFromBlocks } from './section-properties.ts';
import type { SemanticLayoutOptions } from './semantic-layout-options.ts';
import { resolveBodyRefFields } from './style-separator-ref.ts';
import {
  emptyTocPlaceholderParagraphIds,
  emptyTocSuppressedResultParagraphIds,
  tocFieldChromeParagraphIds,
} from './toc-layout.ts';
import { tocLinkRanges } from './toc-link-formatting.ts';

type DocumentSection = ReturnType<typeof enumerateDocumentSectionsFromBlocks>['sections'][number];

/** Build the per-pass body options shared across sections, lists, drawings, and REF fields. */
export function buildBodyLayoutOptions(
  part: OoxmlPart,
  blocks: readonly OoxmlElement[],
  allBlocks: readonly OoxmlElement[],
  sections: readonly DocumentSection[],
  displayMode: NonNullable<SemanticLayoutOptions['displayMode']>,
  options: SemanticLayoutOptions
) {
  const controlToken = contentControlContextToken(part);
  const linkStyleRanges = tocLinkRanges(part, options.styleCascade);
  const optionsWithControlContext: SemanticLayoutOptions = {
    ...options,
    fieldCodeRanges: options.showFieldCodes ? tocCodeRanges(part) : undefined,
    tocLinkStyleRanges: linkStyleRanges,
    displayMode,
    ...documentProjectionInputs(options, allBlocks, controlToken, linkStyleRanges),
    tocFieldChromeParagraphIds:
      options.tocFieldChromeParagraphIds ?? tocFieldChromeParagraphIds(part),
    emptyTocPlaceholderParagraphIds:
      options.emptyTocPlaceholderParagraphIds ?? emptyTocPlaceholderParagraphIds(part),
    emptyTocSuppressedResultParagraphIds:
      options.emptyTocSuppressedResultParagraphIds ?? emptyTocSuppressedResultParagraphIds(part),
  };
  const drawingOptions = withDrawingSourceOrder(optionsWithControlContext, part);
  const optionsWithLists = options.session
    ? withResolvedListItemsForSession(drawingOptions, allBlocks, options.session)
    : withResolvedListItems(drawingOptions, allBlocks);
  const refFields = resolveBodyRefFields(
    part,
    allBlocks,
    blocks === allBlocks ? sections : enumerateDocumentSectionsFromBlocks(part, allBlocks).sections,
    optionsWithLists
  );
  const optionsForBody = refFields === null ? optionsWithLists : { ...optionsWithLists, refFields };
  return { controlToken, optionsWithLists, refFields, optionsForBody };
}
