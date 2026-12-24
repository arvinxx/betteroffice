import { peerlessProposalFrameSource } from './peerlessFrameSource';
import { AsyncProposalSlideStrip } from '../components/ProposalSlideStrip';
import { Fragment, memo, useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react';
import type { CSSProperties } from 'react';
import type { DeckSection, DeckSectionDraft } from '@betteroffice/pptx';
import { menuSections, useContextMenu } from '../../../../shared/react-toolbar/ContextMenu';
import { pptxContextMenuEntries } from '../contextMenu/menus';
import type { PptxCommandStore } from '../commands/types';
import { pptxCommandController } from '../commands/createPptxCommandStore';
import { inPluginChrome, pluginEventStore } from '../commands/pluginEvents';
import type { SlideFit } from '../fitSlideScale';
import { useTranslation } from '../i18n';
import { useMenuTranslation } from '../i18n/useMenuTranslation';
import { slideActionStyles } from '../components/editorChromeStyles';
import { moveSection, removeSection, renameSection, slideRows, splitSection, type SlideRow } from '../slideSections';
import type { PeerlessConfirmedFrame } from './peerlessViewStore';
import { peerlessDeleteSlide, peerlessInsertSlide, peerlessMoveSlide, peerlessSetSections } from './peerlessSlideCommands';
import { activatePeerlessSlide, jumpPeerlessSlide, peerlessSlideKeyJump } from './peerlessNavigation';
import { slideTitle } from './slideMirror';
import { takeClipboardGesture } from '../../../../shared/keyboard/nativeGesture';
import { createSlidePreviewPainter } from './slidePreviewPainter';
import type { PeerlessPresentation } from './usePeerlessPresentation';

const SLIDE_PREVIEW_SETTLE_MS = 400;

type StripOrientation = 'vertical' | 'horizontal';

function afterNextPaint(callback: () => void): () => void {
  let timer: number | undefined;
  const frame = window.requestAnimationFrame(() => { timer = window.setTimeout(callback, 0); });
  return () => { window.cancelAnimationFrame(frame); if (timer !== undefined) window.clearTimeout(timer); };
}

function useSettledPreview(frame: PeerlessConfirmedFrame | null | undefined, active: boolean, run: PeerlessPresentation) {
  const [preview, setPreview] = useState({ run, active, source: frame, frame, activating: false });
  const latest = useRef({ run, frame });
  const slideId = frame?.frame.slideId;
  useEffect(() => {
    if (!active) return;
    const update = () => {
      const next = run.store.getSnapshot().confirmed;
      if (next?.frame.slideId === slideId) latest.current = { run, frame: next };
    };
    update();
    return run.store.subscribePresentation(update);
  }, [run, active, slideId]);
  let settled = preview;
  if (preview.run !== run || preview.active !== active || preview.source !== frame) {
    const departing = latest.current.run === run && preview.active && !active ? latest.current.frame : null;
    const next = departing && (!frame || departing.frame.slideRevision > frame.frame.slideRevision) ? departing : frame;
    const activating = preview.run === run && active && !preview.active;
    settled = { run, active, source: frame, activating,
      frame: activating ? preview.frame : preview.run !== run || preview.active !== active || !active || !preview.frame ? next : preview.frame };
    setPreview(settled);
  }
  useEffect(() => {
    if (!settled.activating) return;
    return afterNextPaint(() => {
      setPreview((value) => value.run === run && value.active && value.source === frame && value.activating
        ? { ...value, frame, activating: false } : value);
    });
  }, [settled.activating, frame, run]);
  useEffect(() => {
    if (!active || settled.activating || settled.frame === frame || !run.current || run.failure) return;
    let alive = true;
    const timer = window.setTimeout(() => {
      if (!alive || !run.current || run.failure || run.store.getSnapshot().confirmed !== frame) return;
      setPreview((value) => value.run === run && value.active && value.source === frame ? { ...value, frame } : value);
    }, SLIDE_PREVIEW_SETTLE_MS);
    return () => { alive = false; window.clearTimeout(timer); };
  }, [frame, active, run, settled.frame]);
  return settled.frame;
}

const PREVIEW_WIDTH = 128;
/** Slides under the first of their section are indented, which leaves them less room. */
const CHILD_PREVIEW_WIDTH = 108;

const Preview = memo(function Preview({ frame, run, fit, width, previewFit, current }: {
  width: number; frame: PeerlessConfirmedFrame; run: PeerlessPresentation; fit: SlideFit;
  previewFit(frame: PeerlessConfirmedFrame, run: PeerlessPresentation): SlideFit | null;
  current(token: SlideFit, run: PeerlessPresentation): boolean;
}) {
  const canvas = useRef<HTMLCanvasElement>(null);
  const latest = useRef({ previewFit, current });
  latest.current = { previewFit, current };
  const resume = useRef<((current: () => boolean) => Promise<void>) | null>(null);
  useEffect(() => {
    const valid = () => {
      const token = latest.current.previewFit(frame, run);
      return Boolean(token && token.scale * width / PREVIEW_WIDTH === fit.scale && token.dpr === fit.dpr && latest.current.current(token, run));
    };
    if (!canvas.current) return;
    const painter = createSlidePreviewPainter(canvas.current, frame, run, fit, valid);
    resume.current = (current) => painter.resume(current);
    return () => { resume.current = null; painter.dispose(); };
  }, [frame, run, fit.scale, fit.dpr, width]);
  useEffect(() => {
    let alive = true;
    void resume.current?.(() => alive).catch(() => {});
    return () => { alive = false; };
  }, [frame, run, fit.scale, fit.dpr, fit.generation]);
  return <canvas ref={canvas} style={{ width, display: 'block' }} aria-hidden="true" />;
});

/** Set when a collapsed section is dragged as a whole. */
const SECTION_DRAG = 'application/x-pptx-section';
const NO_SECTIONS: readonly DeckSection[] = [];

const SectionName = memo(function SectionName({ section, onDone }: {
  section: DeckSection; onDone(name: string | null): void;
}) {
  const { t } = useMenuTranslation();
  const done = useRef(false);
  const finish = (name: string | null) => { if (!done.current) { done.current = true; onDone(name); } };
  return <input data-slide-section-name="" autoFocus defaultValue={section.name} style={styles.sectionName}
    aria-label={t('contextMenu.renameSection')}
    onFocus={(event) => event.currentTarget.select()}
    onBlur={(event) => finish(event.currentTarget.value)}
    onKeyDown={(event) => {
      event.stopPropagation();
      if (event.nativeEvent.isComposing) return;
      if (event.key === 'Enter') finish(event.currentTarget.value);
      if (event.key === 'Escape') finish(null);
    }} />;
});

const Slide = memo(function Slide({ id, name, index, total, active, disabled, frame, run, previewFit, current, onNavigate, orientation, row, onToggleSection }: {
  row: SlideRow; onToggleSection(id: string): void;
  id: string; name: string | null; index: number; total: number; active: boolean; disabled: boolean;
  frame: PeerlessConfirmedFrame | null | undefined; run: PeerlessPresentation;
  orientation: StripOrientation;
  previewFit(frame: PeerlessConfirmedFrame, run: PeerlessPresentation): SlideFit | null;
  current(token: SlideFit, run: PeerlessPresentation): boolean;
  onNavigate(): void;
}) {
  const { t } = useMenuTranslation();
  const settled = useSettledPreview(frame, active, run);
  const { cover, collapsed, child } = row;
  const width = child && orientation === 'vertical' ? CHILD_PREVIEW_WIDTH : PREVIEW_WIDTH;
  const fit = useMemo(() => {
    const token = settled ? previewFit(settled, run) : null;
    return token && { ...token, scale: token.scale * width / PREVIEW_WIDTH };
  }, [settled, run, previewFit, width]);
  const counter = { current: index + 1, total };
  const title = frame ? slideTitle(frame.displayList) : name;
  const slide = <button type="button" disabled={disabled}
    data-slide-id={id} data-section-child={child ? '' : undefined}
    aria-label={title ? t('a11y.slideWithTitle', { ...counter, title }) : t('slides.canvasLabel', counter)}
    aria-current={active ? 'page' : undefined}
    style={{ ...(active ? styles.activeSlide : styles.slide), ...(width === CHILD_PREVIEW_WIDTH ? styles.sectionChild : {}) }}
    draggable={!run.store.getSnapshot().editState.readOnly}
    onDragStart={(event) => {
      event.dataTransfer.setData('text/plain', id);
      if (cover && collapsed) event.dataTransfer.setData(SECTION_DRAG, cover.id);
    }}
    onDragOver={(event) => event.preventDefault()}
    onDrop={(event) => {
      event.preventDefault();
      const source = event.dataTransfer.getData('text/plain');
      const { slides, sections = NO_SECTIONS } = run.client.state;
      if (!slides.some((slide) => slide.id === source)) return;
      const group = event.dataTransfer.getData(SECTION_DRAG);
      const target = sections.find((section) => section.slideIds.includes(id));
      void (group && target ? peerlessSetSections(run, moveSection(sections, group, target.id))
        : peerlessMoveSlide(run, source, index)).catch(() => {});
    }}
    onPointerDown={(event) => {
      if (event.isPrimary !== false && event.button === 0 && !active && !disabled) run.prerenderSlide?.(id);
    }}
    onPointerCancel={() => run.dropPrerender?.()}
    onPointerLeave={() => run.dropPrerender?.()}
    onKeyDown={(event) => {
      if (event.altKey) {
        if (!['ArrowUp', 'ArrowDown'].includes(event.key)) return;
        event.preventDefault();
        const next = index + (event.key === 'ArrowUp' ? -1 : 1);
        if (next >= 0 && next < run.client.state.slides.length) void peerlessMoveSlide(run, id, next).catch(() => {});
        return;
      }
      const jump = peerlessSlideKeyJump(event, orientation);
      if (!jump || event.defaultPrevented || event.currentTarget.ownerDocument.activeElement !== event.currentTarget) return;
      event.preventDefault();
      const buttons = [...event.currentTarget.closest('aside')?.querySelectorAll<HTMLButtonElement>('button[data-slide-id]') ?? []];
      const target = jumpPeerlessSlide(run, jump, id, buttons.map((button) => button.dataset.slideId!));
      if (target === null) return;
      buttons.find((button) => button.dataset.slideId === target)?.focus();
    }}
    onClick={() => {
      const presented = !active && run.presentPrerendered?.(id) === true;
      const activation = activatePeerlessSlide(run, id).catch(() => {});
      if (presented) void activation.then(() => run.settlePrerendered?.(id));
      onNavigate();
    }}>
    <span style={styles.number}>{index + 1}</span>
    <span data-slide-stack={collapsed ? '' : undefined} style={collapsed ? { ...styles.preview, ...styles.stack } : styles.preview}>
      {settled && fit ? <Preview frame={settled} run={run} fit={fit} width={width} previewFit={previewFit} current={current} /> : <span style={styles.title}>{name ?? t('slides.fallbackTitle', { number: index + 1 })}</span>}
    </span>
  </button>;
  if (!cover) return slide;
  return <div data-slide-section={cover.id} data-collapsed={collapsed ? '' : undefined} style={styles.section}>
    {slide}
    {cover.slideIds.length > 1 && <button type="button" data-section-toggle="" style={styles.sectionToggle}
      aria-expanded={!collapsed} aria-label={t('contextMenu.sectionLabel', { name: cover.name })} title={cover.name}
      onClick={() => onToggleSection(cover.id)}>
      <svg viewBox="0 0 12 12" width="12" height="12" aria-hidden="true" style={collapsed ? styles.closedChevron : undefined}>
        <path d="m3 4.5 3 3 3-3" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
      </svg>
    </button>}
    {collapsed && <span data-section-count="" style={styles.sectionCount}>
      {t('contextMenu.sectionCount', { name: cover.name, count: cover.slideIds.length })}</span>}
  </div>;
});

function SlideActions({ run, active, disabled }: { run: PeerlessPresentation; active?: string; disabled: boolean }) {
  const { t } = useTranslation();
  const subscribe = useCallback((listener: () => void) => run.store.subscribeEditState(listener), [run]);
  const snapshot = useCallback(() => run.store.getSnapshot().editState.readOnly, [run]);
  const readOnly = useSyncExternalStore(subscribe, snapshot, snapshot);
  return readOnly ? null : <div style={slideActionStyles.row}>
    <button type="button" disabled={disabled} style={actionButton(disabled)} onClick={() => { void peerlessInsertSlide(run).catch(() => {}); }}>{t('toolbar.addSlide')}</button>
    <button type="button" disabled={disabled || !active} style={actionButton(disabled || !active)} onClick={() => { if (active) void peerlessDeleteSlide(run, active).catch(() => {}); }}>{t('toolbar.deleteSlide')}</button>
  </div>;
}

export const PeerlessSlideStrip = memo(function PeerlessSlideStrip({ run, commands, onPicturePaste, previewFit, current, onNavigate, proposalId, previewSlideId, onPreviewSlide, orientation = 'vertical', collapsedSections, onCollapsedSectionsChange }: {
  run: PeerlessPresentation; commands: PptxCommandStore; onPicturePaste?: (event: ClipboardEvent) => boolean; previewFit(frame: PeerlessConfirmedFrame, run: PeerlessPresentation): SlideFit | null;
  current(token: SlideFit, run: PeerlessPresentation): boolean;
  onNavigate(): void;
  proposalId?: string | null;
  previewSlideId?: string | null;
  onPreviewSlide?(slideId: string): void;
  orientation?: StripOrientation;
  collapsedSections?: readonly string[];
  onCollapsedSectionsChange?(ids: string[]): void;
}) {
  const { store, client } = run;
  const { t } = useMenuTranslation();
  const [ownCollapsed, setOwnCollapsed] = useState<readonly string[]>([]);
  const collapsedIds = collapsedSections ?? ownCollapsed;
  const [renaming, setRenaming] = useState<string | null>(null);
  const latestCollapsed = useRef({ ids: collapsedIds, notify: onCollapsedSectionsChange });
  latestCollapsed.current = { ids: collapsedIds, notify: onCollapsedSectionsChange };
  const toggleSection = useCallback((id: string) => {
    const { ids, notify } = latestCollapsed.current;
    const next = ids.includes(id) ? ids.filter((value) => value !== id) : [...ids, id];
    setOwnCollapsed(next);
    notify?.(next);
  }, []);
  const setSections = useCallback((sections: DeckSectionDraft[]) => {
    void peerlessSetSections(run, sections).catch(() => {});
  }, [run]);
  const strip = useRef<HTMLElement>(null);
  const subscribeMenu = useCallback((listener: () => void) => {
    const releases = [commands.subscribe(listener), store.subscribePresentation(listener)];
    return () => { for (const release of releases) release(); };
  }, [commands, store]);
  const contextMenu = useContextMenu({
    surface: strip,
    subscribe: subscribeMenu,
    keyboardPoint() {
      const button = strip.current?.ownerDocument.activeElement;
      const bounds = button instanceof HTMLElement && strip.current?.contains(button) ? button.getBoundingClientRect() : null;
      return bounds ? { x: bounds.left, y: bounds.bottom } : null;
    },
    resolve(request) {
      if (proposalId || !run.current || request.target instanceof Element && request.target.closest('[role="menu"]')) return null;
      const button = request.target instanceof Element ? request.target.closest<HTMLButtonElement>('button[data-slide-id]') : null;
      const slideId = button?.dataset.slideId;
      if (!button || button.disabled || !slideId) return null;
      pptxCommandController(commands)?.refresh();
      button.focus({ preventScroll: true });
      if (run.store.getSnapshot().confirmed?.frame.slideId !== slideId)
        void activatePeerlessSlide(run, slideId).catch(() => {});
      return { label: t('contextMenu.slide'), entries: () => {
        const { sections = NO_SECTIONS, slides } = run.client.state;
        const section = sections.find((value) => value.slideIds.includes(slideId));
        const entries = [...pptxContextMenuEntries('slide', commands, t), ...(store.getSnapshot().editState.readOnly ? []
          : menuSections([[], [
            { kind: 'item' as const, id: 'newSection', label: t('contextMenu.newSection'),
              disabled: section?.slideIds[0] === slideId,
              onSelect: () => setSections(splitSection(sections, slides.map((slide) => slide.id), slideId,
                t('contextMenu.untitledSection'), t('contextMenu.defaultSection'))) },
            ...(section ? [
              { kind: 'item' as const, id: 'renameSection', label: t('contextMenu.renameSection'), onSelect: () => setRenaming(section.id) },
              { kind: 'item' as const, id: 'removeSection', label: t('contextMenu.removeSection'),
                onSelect: () => setSections(removeSection(sections, section.id)) },
            ] : []),
          ]]))];
        return run.store.getSnapshot().confirmed?.frame.slideId === slideId ? entries
          : entries.map((entry) => entry.kind === 'item' ? { ...entry, disabled: true } : entry);
      } };
    },
  });
  useEffect(() => contextMenu.close(), [run, proposalId, contextMenu.close]);
  const subscribe = useCallback((listener: () => void) => {
    const offStructure = store.subscribeStructure(listener);
    const offPresentation = store.subscribePresentation(listener);
    return () => { offStructure(); offPresentation(); };
  }, [store]);
  const snapshot = useMemo(() => {
    let previous: { active: string | undefined; disabled: boolean; sections: readonly DeckSection[]; slides: { id: string; name: string | null;
      frame: PeerlessConfirmedFrame | null | undefined }[] } | undefined;
    return () => {
      const view = store.getSnapshot();
      const active = view.confirmed?.frame.slideId;
      const disabled = !run.current || Boolean(run.failure);
      const sections = client.state.sections ?? NO_SECTIONS;
      const slides = client.state.slides.map((slide) => ({ id: slide.id, name: slide.name,
        frame: slide.id === active ? view.confirmed : view.thumbnails.get(slide.id) }));
      if (previous && previous.active === active && previous.disabled === disabled && previous.sections === sections && previous.slides.length === slides.length &&
        slides.every((slide, index) => slide.id === previous!.slides[index]!.id &&
          slide.name === previous!.slides[index]!.name && slide.frame === previous!.slides[index]!.frame)) return previous;
      previous = { active, disabled, sections, slides };
      return previous;
    };
  }, [store, client, run]);
  const view = useSyncExternalStore(subscribe, snapshot, snapshot);
  const horizontal = orientation === 'horizontal';
  const revealSlide = useCallback((button: HTMLButtonElement | null) => {
    const scroller = button?.closest('aside');
    if (!button || !scroller) return;
    const thumbnail = button.getBoundingClientRect();
    const viewport = scroller.getBoundingClientRect();
    const start = horizontal ? thumbnail.left - viewport.left : thumbnail.top - viewport.top;
    const end = horizontal ? thumbnail.right - viewport.left - scroller.clientWidth
      : thumbnail.bottom - viewport.top - scroller.clientHeight;
    const delta = start < 0 ? start : Math.max(0, end);
    if (!delta) return;
    if (horizontal) scroller.scrollLeft += delta;
    else scroller.scrollTop += delta;
  }, [horizontal]);
  const activeIndex = view.slides.findIndex((slide) => slide.id === view.active);
  useLayoutEffect(() => {
    revealSlide(strip.current?.querySelector<HTMLButtonElement>('button[aria-current="page"]') ?? null);
  }, [activeIndex, view.active, proposalId, revealSlide, run]);
  const rows = useMemo(() => slideRows(view.slides.map((slide) => slide.id), view.sections, new Set(collapsedIds)),
    [view, collapsedIds]);
  const slidesById = new Map(view.slides.map((slide, index) => [slide.id, { slide, index }]));
  const readStrip = useCallback((id: string) => client.access!('proposalSlideStrip', id), [client, view]);
  const loadProposalSlide = useCallback((slideId: string) => peerlessProposalFrameSource(run, proposalId!, slideId), [run, proposalId, view]);
  return <div data-pptx-slide-strip="" style={horizontal ? { ...styles.strip, ...styles.horizontalStrip } : styles.strip}>
    <aside ref={strip} style={horizontal ? styles.horizontalThumbnails : styles.verticalThumbnails} aria-label={t('slides.panelLabel')}
      onPaste={(event) => {
        const target = event.target instanceof Element ? event.target : null;
        const focused = (event.currentTarget.getRootNode() as Document | ShadowRoot).activeElement;
        if (event.defaultPrevented || !target || !event.currentTarget.contains(target) ||
          !focused?.matches('button[data-slide-id]') || !event.currentTarget.contains(focused) || pluginEventStore(event.nativeEvent) ||
          [target, focused].some((element) => inPluginChrome(element) || element.closest('textarea, input, select, [contenteditable]')) ||
          takeClipboardGesture(focused) !== null) return;
        onPicturePaste?.(event.nativeEvent);
      }}>
      {proposalId && onPreviewSlide ? <AsyncProposalSlideStrip id={proposalId} read={readStrip}
        load={loadProposalSlide} fontCoverage={run.fontCoverage?.thumbnails}
        selectedSlideId={previewSlideId ?? view.active} onSelect={onPreviewSlide} horizontal={horizontal} activeButtonRef={revealSlide} />
        : rows.map((row) => {
          const { slide, index } = slidesById.get(row.id)!;
          const active = row.collapsed ? row.cover!.slideIds.includes(view.active ?? '') : slide.id === view.active;
          return <Fragment key={slide.id}>
            {row.cover && row.cover.id === renaming && <SectionName section={row.cover} onDone={(name) => {
              setRenaming(null);
              if (name?.trim() && name.trim() !== row.cover!.name) setSections(renameSection(view.sections, row.cover!.id, name.trim()));
            }} />}
            <Slide {...slide} index={index} total={view.slides.length} active={active} row={row} onToggleSection={toggleSection}
              disabled={view.disabled} run={run} previewFit={previewFit} current={current} onNavigate={onNavigate} orientation={orientation} />
          </Fragment>;
        })}
    </aside><SlideActions run={run} active={view.active} disabled={view.disabled} />{contextMenu.element}</div>;
});

function actionButton(disabled: boolean): CSSProperties {
  return disabled ? { ...slideActionStyles.button, opacity: 0.5, cursor: 'default' } : slideActionStyles.button;
}

const styles: Record<string, CSSProperties> = {
  strip: { width: 184, display: 'flex', flexDirection: 'column', padding: '14px 10px', background: '#eef1f5',
    borderRight: '1px solid #d8dee9', boxSizing: 'border-box' },
  horizontalStrip: { gridRow: 2, width: 'auto', padding: '8px 10px', borderRight: 0, borderTop: '1px solid #d8dee9' },
  verticalThumbnails: { overflowY: 'auto', flex: 1 },
  horizontalThumbnails: { display: 'grid', gridAutoFlow: 'column', gridAutoColumns: '164px', alignItems: 'start',
    gap: 8, overflowX: 'auto', overflowY: 'hidden', flex: 1 },
  slide: { display: 'flex', alignItems: 'flex-start', gap: 6, width: '100%', marginBottom: 12, padding: 4,
    border: '2px solid transparent', borderRadius: 5, background: 'transparent', cursor: 'pointer' },
  activeSlide: { display: 'flex', alignItems: 'flex-start', gap: 6, width: '100%', marginBottom: 12, padding: 4,
    border: '2px solid #325ee6', borderRadius: 5, background: 'transparent', cursor: 'pointer' },
  section: { position: 'relative', minWidth: 0 },
  sectionChild: { padding: '4px 4px 4px 22px' },
  sectionToggle: { position: 'absolute', top: 24, left: 8, display: 'flex', alignItems: 'center', justifyContent: 'center',
    width: 18, height: 18, padding: 0, border: 0, borderRadius: 4, background: 'transparent', color: '#647087', cursor: 'pointer' },
  closedChevron: { transform: 'rotate(-90deg)' },
  sectionCount: { display: 'block', margin: '-6px 0 12px 28px', overflow: 'hidden', textOverflow: 'ellipsis',
    whiteSpace: 'nowrap', fontSize: 11, color: '#647087', pointerEvents: 'none' },
  sectionName: { width: '100%', marginBottom: 4, padding: '3px 6px', border: '1px solid #325ee6', borderRadius: 5,
    boxSizing: 'border-box', fontFamily: 'inherit', fontSize: 12 },
  stack: { marginBottom: 6, boxShadow: '0 0 0 1px #d8dee9, 0 4px 0 -1px #ffffff, 0 4px 0 0 #d8dee9, 0 7px 0 -2px #ffffff, 0 7px 0 -1px #d8dee9' },
  number: { width: 18, flex: '0 0 auto', paddingTop: 3, fontSize: 11, color: '#647087', textAlign: 'right' },
  preview: { display: 'flex', alignItems: 'center', justifyContent: 'center', minWidth: 0, background: '#ffffff',
    boxShadow: '0 1px 4px rgba(20, 31, 50, 0.16)' },
  title: { padding: 8, fontSize: 9, lineHeight: 1.25, color: '#39445a', textAlign: 'center' },
};
