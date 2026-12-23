// Table append controls share native table plans and layout geometry with resize furniture.
import type { EditorCommand } from '../contracts/editor.ts';
import { layoutFrame } from '../layout/layout-frame.ts';
import { directParagraphsInCells, tableContextAt } from '../layout/semantic-cell-selection.ts';
import type { BlockFragmentRecord, TableFragmentRecord } from '../layout/semantic-records.ts';
import { readEditableTableTopology } from '../store/store/tree-op-table-topology.ts';
import { planTableCommand, type TableCommandPlan } from './table-command-plan.ts';
import { findTableOnPage, partOfTableIn } from './surface-table-story.ts';
import { sameStoryPart } from './surface-scope.ts';
import { paragraphMaybeInTableCell } from './caret-table-candidate.ts';
import type {
  SurfaceTableInteractionHost,
  SurfaceTableInteractionInput,
} from './surface-table-interaction.ts';

type AppendKind = 'row' | 'column' | 'both';
export interface TableHoverPoint {
  readonly x: number;
  readonly y: number;
  readonly pageIndex: number;
}
interface Target {
  readonly table: TableFragmentRecord;
  readonly pageIndex: number;
  readonly origin: { readonly x: number; readonly y: number };
}

/**
 * Resolve which single outer append control corresponds to the hovered edge of a table.
 * Returns null away from the bottom and right outer edges so the controls stay hidden until hovered.
 */
function activeAppendEdge(
  target: Target,
  host: SurfaceTableInteractionHost,
  point: TableHoverPoint | null | undefined,
  allowBottom: boolean
): AppendKind | null {
  if (!point || point.pageIndex !== target.pageIndex) return null;
  const table = target.table;
  const localX = point.x - target.origin.x - host.pageOffsetX(target.pageIndex) - table.box.x;
  const localY = point.y - target.origin.y - table.box.y;
  const marginPt = 20 / Math.max(0.25, host.scale());
  if (
    localX < 0 ||
    localY < 0 ||
    localX > table.box.width + marginPt ||
    localY > table.box.height + marginPt
  ) {
    return null;
  }
  let lastRowTop = table.box.height;
  for (let i = table.rows.length - 1; i >= 0; i--) {
    const row = table.rows[i]!;
    if (!row.isHeaderRepeat) {
      lastRowTop = row.box.y - table.box.y;
      break;
    }
  }
  const lastColLeft =
    table.columnEdges.length >= 2 ? table.columnEdges[table.columnEdges.length - 2]! : 0;
  const inLastRow = allowBottom && localY >= lastRowTop;
  const inLastCol = localX >= lastColLeft;
  if (!inLastRow && !inLastCol) return null;
  if (inLastRow && !inLastCol) return 'row';
  if (!inLastRow && inLastCol) return 'column';
  const lastColWidth = Math.max(1, table.box.width - lastColLeft);
  const lastRowHeight = Math.max(1, table.box.height - lastRowTop);
  const cornerW = Math.min(18, lastColWidth * 0.35);
  const cornerH = Math.min(18, lastRowHeight * 0.45);
  if (localX >= table.box.width - cornerW && localY >= table.box.height - cornerH) {
    return 'both';
  }
  if (localY > table.box.height) return 'row';
  if (localX > table.box.width) return 'column';
  const bottomRatio = (table.box.height - localY) / lastRowHeight;
  const rightRatio = (table.box.width - localX) / lastColWidth;
  return bottomRatio <= rightRatio ? 'row' : 'column';
}

/**
 * True when a sibling block on the same page begins immediately below the table inside the
 * row-append bar's vertical band. Keeping the row button compact until hovered prevents it
 * from intercepting pointer clicks on tight zero-margin paragraphs directly below a table.
 */
function hasTightFollowingBlock(
  input: SurfaceTableInteractionInput,
  target: Target,
  requiredPt: number
): boolean {
  const page = input.layout.pages[target.pageIndex];
  if (!page) return false;
  const tableBottom = target.table.box.y + target.table.box.height;
  const visit = (blocks: readonly BlockFragmentRecord[]): boolean => {
    for (let i = 0; i < blocks.length; i++) {
      const block = blocks[i]!;
      if (block === target.table) {
        const next = blocks[i + 1];
        if (!next) return false;
        const nextTop =
          next.kind === 'paragraph' && next.lines[0] ? next.lines[0].box.y : next.box.y;
        return nextTop - tableBottom < requiredPt;
      }
      if (block.kind === 'table') {
        for (const row of block.rows) {
          for (const cell of row.cells) {
            if (visit(cell.blocks)) return true;
          }
        }
      }
    }
    return false;
  };
  if (visit(page.fragments)) return true;
  for (const story of [page.header, page.footer]) {
    if (story && visit(story.fragments)) return true;
  }
  return false;
}

/** The last painted fragment owns append controls; repeated headers never become targets. */
function targetOf(input: SurfaceTableInteractionInput, tableId: string): Target | null {
  for (let pageIndex = input.layout.pages.length - 1; pageIndex >= 0; pageIndex--) {
    const found = findTableOnPage(input.layout, tableId, pageIndex);
    if (found && found.table.rows.some((row) => !row.isHeaderRepeat))
      return { ...found, pageIndex };
  }
  return null;
}

export function createTableAppendControls(host: SurfaceTableInteractionHost) {
  const layer = host.furnitureLayer.ownerDocument.createElement('div');
  layer.className = 'docx-table-append-controls';
  layer.setAttribute('contenteditable', 'false');
  layer.setAttribute('data-docx-marker', '');
  Object.assign(layer.style, { position: 'absolute', left: '0', top: '0', pointerEvents: 'none' });
  host.furnitureLayer.after(layer);
  let target: Target | null = null;
  let lastPageIndex = -1;
  let sourceRevision = -1;
  let painted: { frame: object; key: string } | null = null;
  const buttons = new Map<AppendKind, HTMLButtonElement>();
  let hoveredButton: AppendKind | null = null;
  let permissionVersion = 0;
  let destroyed = false;

  function applyEdgeHover(edge: AppendKind | null) {
    for (const [kind, control] of buttons) {
      control.dataset.edgeHover = edge === kind ? 'true' : 'false';
    }
  }

  const label = (kind: AppendKind) =>
    kind === 'row'
      ? host.label('table.insertRowBelow')
      : kind === 'column'
        ? host.label('table.insertColumnRight')
        : `${host.label('table.insertRowBelow')} + ${host.label('table.insertColumnRight')}`;

  function plan(
    kind: AppendKind,
    input: SurfaceTableInteractionInput,
    cache?: Map<EditorCommand['type'], TableCommandPlan>
  ): TableCommandPlan {
    const refusal = (reason: string): TableCommandPlan => ({
      ok: false,
      code: 'unsupported',
      reason,
    });
    if (!target || sourceRevision !== input.storeRevision)
      return refusal('the table target is no longer valid');
    const tableId = target.table.tableId;
    const owned = host.controlRefusal?.(tableId);
    if (owned) return refusal(owned);
    const part = partOfTableIn(host.session(), tableId);
    const topology = readEditableTableTopology(part.root, tableId);
    if (!topology.ok) return refusal('the table target is no longer valid');
    const row = topology.topology.rows.at(-1)?.row;
    if (!row) return refusal('the table has no rows');
    // An RTL table's visual right edge names its first logical grid column.
    const rtl = target.table.rows.some((item) =>
      item.cells.some(
        (cell) => cell.logicalGridColumn !== undefined && cell.logicalGridColumn !== cell.gridColumn
      )
    );
    const gridColumn = rtl
      ? topology.topology.gridColumns[0]
      : topology.topology.gridColumns.at(-1);
    const commands: EditorCommand[] = [];
    let selection = input.selection;
    let cellSelection = input.cellSelection;
    if (kind !== 'column')
      commands.push({
        type: 'insertRow',
        where: 'below',
        target: { sourceRevision, tableId, rowId: row.id, isHeaderRepeat: false },
      });
    if (kind !== 'row') {
      if (gridColumn) {
        commands.push({
          type: 'insertColumn',
          where: 'right',
          target: { sourceRevision, tableId, gridColumnId: gridColumn.id, isHeaderRepeat: false },
        });
      } else {
        // Word permits tables without tblGrid. Use the native planner's cell-reference path.
        // This planning position never changes the editor's actual caret or cell selection.
        const cells = topology.topology.rows[0]?.cells;
        const cell = rtl ? cells?.[0] : cells?.at(-1);
        const paragraphId = cell && directParagraphsInCells(input.layout, [cell.id])[0];
        if (!paragraphId) return refusal('the table edge has no editable cell');
        const position = { paragraphId, offset: 0 };
        selection = { anchor: position, head: position };
        cellSelection = null;
        commands.push({ type: 'insertColumn', where: 'right' });
      }
    }
    const plans = commands.map((command) => {
      const cached = cache?.get(command.type);
      if (cached) return cached;
      const result = planTableCommand({
        command,
        part,
        layout: input.layout,
        storeRevision: input.storeRevision,
        selection,
        cellSelection,
        themeColors: input.themeColors,
        editable: host.session().editable && input.editingMode !== 'view',
        suggestingAuthor: input.suggestingAuthor,
        viewing: input.editingMode === 'view',
      });
      cache?.set(command.type, result);
      return result;
    });
    for (const next of plans) if (!next.ok) return next;
    // These canonical operations resolve their own row cells when the transaction applies.
    // The column operation therefore includes the row that the preceding operation inserts.
    const ops = plans.flatMap((next) => (next.ok ? next.ops : []));
    const reason = host.planRefusal?.(ops);
    if (reason) return refusal(reason);
    return {
      ok: true,
      ops,
      selection: { kind: 'preserveSelection' },
    };
  }

  function clear() {
    permissionVersion++;
    const focused = layer.contains(layer.ownerDocument.activeElement);
    layer.replaceChildren();
    buttons.clear();
    hoveredButton = null;
    target = null;
    lastPageIndex = -1;
    painted = null;
    if (focused) host.pagesLayer.focus({ preventScroll: true });
  }

  function button(kind: AppendKind): HTMLButtonElement {
    const old = buttons.get(kind);
    if (old) return old;
    const next = layer.ownerDocument.createElement('button');
    next.type = 'button';
    next.disabled = true;
    next.className = `docx-table-append-${kind}`;
    next.dataset.tableAppend = kind;
    next.dataset.edgeHover = 'false';
    const icon = layer.ownerDocument.createElement('span');
    icon.setAttribute('aria-hidden', 'true');
    icon.textContent = '+';
    next.append(icon);
    Object.assign(next.style, { position: 'absolute', pointerEvents: 'auto' });
    next.addEventListener('pointerenter', () => {
      hoveredButton = kind;
      applyEdgeHover(kind);
    });
    next.addEventListener('pointerleave', () => {
      if (hoveredButton === kind) {
        hoveredButton = null;
        applyEdgeHover(null);
      }
    });
    next.addEventListener('mousedown', (event) => event.preventDefault());
    next.addEventListener('click', (event) => {
      event.preventDefault();
      event.stopPropagation();
      const keyboard = layer.ownerDocument.activeElement === next;
      const result = host.applyTableCommandPlan(plan(kind, host.read()));
      if (!result.ok) {
        next.title = result.reason;
        return;
      }
      if (!keyboard) host.pagesLayer.focus({ preventScroll: true });
    });
    next.addEventListener('keydown', (event) => {
      if (event.key === 'Escape') {
        event.preventDefault();
        event.stopPropagation();
        host.pagesLayer.focus({ preventScroll: true });
      }
    });
    buttons.set(kind, next);
    layer.append(next);
    return next;
  }

  function update(
    input: SurfaceTableInteractionInput,
    hoveredTableId?: string,
    hoveredPage?: number,
    hoveredPoint?: TableHoverPoint | null
  ) {
    const tableId =
      hoveredTableId ??
      input.cellSelection?.tableId ??
      // The part's node index answers for body text without the layout's table index.
      (paragraphMaybeInTableCell(host.session().part(), input.selection.head.paragraphId)
        ? tableContextAt(input.layout, input.selection.head.paragraphId)?.tableId
        : undefined);
    if (
      !tableId ||
      input.editingMode === 'view' ||
      host.controlRefusal?.(tableId) != null ||
      !sameStoryPart(host.session(), tableId, input.selection.head.paragraphId)
    ) {
      clear();
      return;
    }
    // Typing in a cell moves no edge of the table and changes no command on its rows and columns.
    const frame = layoutFrame(input.layout);
    const structure = host.session().structureRevision();
    const key = `${tableId}:${hoveredPage ?? ''}:${structure}:${input.editingMode}:${input.suggestingAuthor ?? ''}:${host.scale()}`;
    if (painted?.frame === frame && painted.key === key) {
      sourceRevision = input.storeRevision;
      if (hoveredPoint !== undefined) {
        const edge =
          hoveredButton ??
          (target
            ? activeAppendEdge(target, host, hoveredPoint, target.pageIndex === lastPageIndex)
            : null);
        applyEdgeHover(edge);
      }
      return;
    }
    painted = { frame, key };
    const last = targetOf(input, tableId);
    if (!last) {
      clear();
      return;
    }
    const hovered =
      hoveredPage === undefined ? null : findTableOnPage(input.layout, tableId, hoveredPage);
    target = hovered && hoveredPage !== undefined ? { ...hovered, pageIndex: hoveredPage } : last;
    lastPageIndex = last.pageIndex;
    sourceRevision = input.storeRevision;
    const scale = host.scale();
    const left =
      (target.origin.x + target.table.box.x + host.pageOffsetX(target.pageIndex)) * scale;
    const top = (target.origin.y + target.table.box.y) * scale;
    const width = target.table.box.width * scale;
    const height = target.table.box.height * scale;
    const nextWidth = host.pagesLayer.style.width;
    const nextHeight = host.pagesLayer.style.height;
    if (layer.style.width !== nextWidth) layer.style.width = nextWidth;
    if (layer.style.height !== nextHeight) layer.style.height = nextHeight;
    const gap = 2;
    const thickness = 16;
    // Only collapse to a compact centered pill when a zero-margin sibling paragraph begins
    // directly under the table border (< 6 pt); normal spaced paragraphs leave room for the
    // full-width Plate-style hover bar.
    const compactRow = hasTightFollowingBlock(input, target, 6);
    const compactRowWidth = Math.min(Math.max(thickness, width), 24);
    const rowLeft = compactRow ? left + Math.max(0, (width - compactRowWidth) / 2) : left;
    const rowWidth = compactRow ? compactRowWidth : Math.max(thickness, width);
    for (const kind of ['row', 'column', 'both'] as const) {
      const control = button(kind);
      control.hidden = kind !== 'column' && target.pageIndex !== last.pageIndex;
      control.setAttribute('aria-label', label(kind));
      control.title = label(kind);
      Object.assign(control.style, {
        left: `${kind === 'row' ? rowLeft : left + width + gap}px`,
        top: `${kind === 'column' ? top : top + height + gap}px`,
        width: `${kind === 'row' ? rowWidth : thickness}px`,
        height: `${kind === 'column' ? Math.max(thickness, height) : thickness}px`,
      });
    }
    applyEdgeHover(
      hoveredButton ??
        activeAppendEdge(target, host, hoveredPoint, target.pageIndex === last.pageIndex)
    );
    // Chrome probes run after the document transaction, once per completed layout update.
    // New controls stay disabled until their native plan is valid; existing focus is retained.
    const version = ++permissionVersion;
    queueMicrotask(() => {
      if (destroyed || version !== permissionVersion) return;
      const current = host.read();
      const plans = new Map<EditorCommand['type'], TableCommandPlan>();
      for (const [kind, control] of buttons) {
        const verdict = plan(kind, current, plans);
        control.disabled = !verdict.ok;
        control.title = verdict.ok ? label(kind) : verdict.reason;
      }
    });
  }
  return {
    update,
    clearHover: () => {
      hoveredButton = null;
      applyEdgeHover(null);
    },
    refreshLabels: () => {
      for (const [kind, control] of buttons) {
        control.setAttribute('aria-label', label(kind));
        if (!control.disabled) control.title = label(kind);
      }
    },
    contains: (node: Node | null) => node !== null && layer.contains(node),
    destroy: () => {
      destroyed = true;
      layer.remove();
    },
  };
}
